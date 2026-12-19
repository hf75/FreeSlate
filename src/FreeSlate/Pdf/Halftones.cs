namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    internal void CheckHalftones(CancellationToken token)
    {
        var seen = new HashSet<Dict>();
        var resourceMaps = new HashSet<Dict>();
        var testedSpots = new HashSet<Dict>();
        int budget = 1_000_000;
        string clause = Version == "2.0" ? "10.6.5" : "10.5.5";
        foreach (var (id, location) in index)
        {
            token.ThrowIfCancellationRequested();
            if (location.Offset < 0 || cache.GetValueOrDefault(id) is not Dict item) continue;
            diagnostics!.ObjectNumber = id;
            try
            {
                if (item.ContainsKey("HalftoneType") || Name(item.Get("Type")) == "Halftone") Check(item);
                if (Name(item.Get("Type")) == "ExtGState") State(item);
                if (Dictionary(Dictionary(item.Get("Resources"))?.Get("ExtGState")) is { } states && resourceMaps.Add(states))
                    foreach (var value in states.Values)
                    {
                        Charge();
                        if (Dictionary(value) is { } d) State(d);
                    }
            }
            catch (Exception ex) when (PdfDiagnostics.CanReport(ex)) { diagnostics.Failure(ex); }
            finally { diagnostics.ObjectNumber = null; }
            if (budget < 0) break;
        }

        void Charge()
        {
            token.ThrowIfCancellationRequested();
            if (--budget < 0) throw new InvalidDataException("PDF halftone validation limit.");
        }
        void State(Dict state)
        {
            if (Dictionary(state.Get("HT")) is { } ht) Check(ht);
        }
        void Check(Dict d)
        {
            if (!seen.Add(d)) return;
            Charge();
            void Error(string key, string reason) => ContentViolation(clause, "halftone." + key, reason, d.Number);
            object? Get(string name) => Resolve(d.Get(name));
            if (Get("Type") is not (null or "Halftone") || Get("HalftoneName") is not (null or byte[]))
                Error("dictionary", "Expected optional Type Halftone and optional byte string HalftoneName.");
            bool named = Get("HalftoneName") is byte[] && (Version=="2.0" || string.CompareOrdinal(Version,"1.3") >= 0);
            if (named && Get("HalftoneType") == null) return;
            if (Get("HalftoneType") is not double type || type is not (1 or 5 or 6 or 10 or 16) ||
                !IsInteger(Get("HalftoneType")))
            {
                Error("type", "Expected HalftoneType 1, 5, 6, 10 or 16.");
                return;
            }
            if (type is 1 or 5 ? d.Stream != null : d.Stream == null)
                Error("storage", "Spot and composite halftones require dictionaries, threshold arrays require streams.");
            if (type == 5)
            {
                bool spot = false;
                var fallback = Dictionary(d.Get("Default"));
                if (fallback == null && (!named || Get("Default") != null))
                    Error("default", "A composite halftone requires a Default halftone.");
                foreach (var (key, value) in d)
                {
                    if (key is "Type" or "HalftoneType" or "HalftoneName") continue;
                    Charge();
                    if (Resolve(value) == null) continue;
                    if (Dictionary(value) is not { } part || Num(part.Get("HalftoneType")) == 5)
                    {
                        Error("component", "A component halftone must be a non-composite halftone.");
                        continue;
                    }
                    if (key is not ("Default" or "Gray" or "Red" or "Green" or "Blue" or "Cyan" or "Magenta" or "Yellow" or "Black"))
                    {
                        spot = true;
                        // EC3 #310 explicitly includes the Type 6 component.
                        if (Resolve(part.Get("TransferFunction")) == null)
                            Error("spot.transfer", "A nonprimary component requires a transfer function.");
                    }
                    Check(part);
                }
                if (spot && fallback != null && Resolve(fallback.Get("TransferFunction")) == null)
                    Error("default.transfer", "The default halftone needs a transfer function for nonprimary colorants.");
                return;
            }
            if (Get("TransferFunction") is { } transfer && transfer is not "Identity" &&
                (transfer is not Dict curve || !DeviceTransfer(curve,d.Number,token)))
                Error("transfer", "Expected Identity or a transfer function with one input and output.");
            if (type == 1)
            {
                var frequency = Get("Frequency");
                var angle = Get("Angle");
                if ((frequency != null || !named) && frequency is not > 0.0 ||
                    (angle != null || !named) && angle is not double || Get("AccurateScreens") is not (null or bool))
                    Error("screen", "Expected a positive frequency, numeric angle and optional boolean AccurateScreens.");
                var spot = Get("SpotFunction");
                bool privateName = spot is string single && !PdfScreen.Known(single);
                bool valid = spot switch
                {
                    null => named,
                    string => Version=="2.0" || !privateName,
                    object?[] names when Version=="2.0" => ValidNames(names),
                    _ => spot is Dict f && FunctionMatches(f,2,1)
                };
                if (!valid) Error("spot", "Expected a spot function, an allowed name or a PDF 2.0 array of names.");

                if (valid && privateName)
                    diagnostics?.Advise("SpotFunctionName",
                        "Use a predefined spot function name for portable screen selection. Other names may be skipped.",
                        d.Number,clause + ".2");
                if (valid && spot is Dict custom && testedSpots.Add(custom))
                {
                    if (testedSpots.Count > 16384) throw new InvalidDataException("Spot function validation limit.");
                    // A declared Range clips the result. Probe a wider or
                    // absent range, then check every actual device evaluation.
                    if (Numbers(custom.Get("Range")) is not [>= -1, <= 1])
                    {
                        var apply = validationFunctions!.Prepare(custom);
                        for (int i = 0; i < 17*17; i++)
                        {
                            Charge();
                            if (apply([i%17/8d-1, i/17/8d-1]) is [var value] && PdfScreen.ValidSpot(value)) continue;
                            Error("spot.output", "A spot function result falls outside -1 to 1.");
                            break;
                        }
                    }
                }

                bool ValidNames(object?[] names)
                {
                    foreach (var name in names)
                    {
                        Charge();
                        if (Resolve(name) is not string requested) return false;
                        privateName |= !PdfScreen.Known(requested);
                    }
                    return true;
                }
            }
            else
            {
                var layout = PdfScreen.Layout(this, d, (int)type);
                if (named && PdfScreen.IncompleteDimensions(this,d,(int)type))
                {
                    bool Valid(string key) => Get(key) is not { } raw || IntegerValue(raw,1);
                    bool primary = type == 10 ? Valid("Xsquare") && Valid("Ysquare") : Valid("Width") && Valid("Height");
                    if (primary && (type != 16 || Valid("Width2") && Valid("Height2") &&
                        (Get("Width2") == null) == (Get("Height2") == null))) return;
                }
                if (layout == null) Error("dimensions", "Expected positive integer dimensions and paired Width2/Height2.");
                else if (d.Stream != null && DataAvailable(d) && Decode(d).LongLength != layout.Value.Bytes)
                    Error("length", "The decoded threshold array length does not match the declared rectangles.");
            }
        }
    }
}

static class PdfScreen
{
    public readonly record struct Rectangles(int W, int H, int U, int V, bool Wide)
    {
        public long Bytes => ((long)W*H + (long)U*V) * (Wide ? 2 : 1);
    }

    public static Rectangles? Layout(PdfFile file, Dict d, int type)
    {
        int Size(string key) => file.Resolve(d.Get(key)) is { } raw && file.IntegerValue(raw, 1) &&
            (double)raw <= 1_000_000_000 ? (int)(double)raw : 0;
        if (type == 10)
        {
            int x = Size("Xsquare"), y = Size("Ysquare");
            return x > 0 && y > 0 ? new(x, x, y, y, false) : null;
        }
        int w = Size("Width"), h = Size("Height");
        if (w == 0 || h == 0) return null;
        if (type == 6 || file.Resolve(d.Get("Width2")) == null && file.Resolve(d.Get("Height2")) == null)
            return new(w, h, 0, 0, type == 16);
        int u = Size("Width2"), v = Size("Height2");
        return u > 0 && v > 0 ? new(w, h, u, v, true) : null;
    }

    internal static bool IncompleteDimensions(PdfFile file,Dict ht,int type)
    {
        bool Missing(string key) => file.Resolve(ht.Get(key)) == null;
        return type==10 ? Missing("Xsquare") || Missing("Ysquare") : Missing("Width") || Missing("Height");
    }

    // ISO 32000-1 Table 128. Only the ordering matters within each level interval.
    public static bool Known(string name) => double.IsFinite(Spot(name, 0, 0));

    internal static bool ValidSpot(double v) => double.IsFinite(v) && v is >= -1.000000000001 and <= 1.000000000001;

    static double Spot(string name, double x, double y)
    {
        double a = Math.Abs(x), b = Math.Abs(y), radius = x*x + y*y;
        double corner = (1-a)*(1-a) + (1-b)*(1-b) - 1;
        double w = 3*a + 4*b - 3;
        return name switch
        {
            "SimpleDot" => 1 - radius,
            "InvertedSimpleDot" => radius - 1,
            "DoubleDot" => (Math.Sin(Math.Tau*x) + Math.Sin(Math.Tau*y))/2,
            "InvertedDoubleDot" => -(Math.Sin(Math.Tau*x) + Math.Sin(Math.Tau*y))/2,
            "CosineDot" => (Math.Cos(Math.PI*x) + Math.Cos(Math.PI*y))/2,
            "Double" => (Math.Sin(Math.PI*x) + Math.Sin(Math.Tau*y))/2,
            "InvertedDouble" => -(Math.Sin(Math.PI*x) + Math.Sin(Math.Tau*y))/2,
            "Line" => -b, "LineX" => x, "LineY" => y,
            "Round" => a+b <= 1 ? 1-radius : corner,
            "Ellipse" => w < 0 ? 1-(x*x + y*y/.5625)/4 :
                w > 1 ? ((1-a)*(1-a) + (1-b)*(1-b)/.5625)/4-1 : .5-w,
            "EllipseA" => 1-(x*x + .9*y*y),
            "InvertedEllipseA" => x*x + .9*y*y - 1,
            "EllipseB" => 1-Math.Sqrt(x*x + .625*y*y),
            "EllipseC" => 1-(.9*x*x + y*y),
            "InvertedEllipseC" => .9*x*x + y*y - 1,
            "Square" => -Math.Max(a,b),
            "Cross" => -Math.Min(a,b),
            "Rhomboid" => (.9*a + b)/2,
            "Diamond" => a+b <= .75 ? 1-radius : a+b <= 1.23 ? 1-(.85*a+b) : corner,
            _ => double.NaN
        };
    }

    // The aligned rectangles are stacked at x=0. Equivalent samples are
    // displaced by (W,-V) and (U,H). Reduce the two vectors to a horizontal
    // period and a row shift using the same integer operations on both axes.
    readonly struct Lattice
    {
        readonly int rows, shift;
        public readonly int Columns;
        public Lattice(int w, int h, int u, int v)
        {
            long a = w, b = u;
            int y = -v, z = h;
            while (z != 0)
            {
                int q = y/z;
                (y, z) = (z, y%z);
                (a, b) = (b, a-q*b);
            }
            rows = Math.Abs(y);
            Columns = (w*h + u*v)/rows;
            shift = (int)(Math.Sign(y)*a % Columns);
        }
        public int Index(int x, int y)
        {
            // Mathematical floor division is essential to the left of,
            // or above, a translated halftone origin.
            int row = y % rows;
            if (row < 0) row += rows;
            int column = (int)((x - ((long)y - row)/rows * shift) % Columns);
            return row*Columns + (column < 0 ? column + Columns : column);
        }
    }

    static Func<int, int, ushort> Thresholds(PdfFile file, Dict d, int type, CancellationToken token)
    {
        if (Layout(file, d, type) is not { } layout || layout.Bytes > 16_777_216 ||
            d.Stream == null || !file.DataAvailable(d) || file.Decode(d) is not { } data || data.Length != layout.Bytes)
            throw new InvalidDataException("Invalid or oversized threshold array.");
        var lattice = new Lattice(layout.W, layout.H, layout.U, layout.V);
        var thresholds = new ushort[layout.W*layout.H + layout.U*layout.V];
        int i = 0;
        void Copy(int w, int h, int top)
        {
            for (int y = top; y < top + h; y++)
            for (int x = 0; x < w; x++)
            {
                if ((i & 65535) == 0) token.ThrowIfCancellationRequested();
                int value = data[i++];
                if (layout.Wide) value = value*256 + data[i++];
                thresholds[lattice.Index(x,y)] = (ushort)(Math.Max(1, value) * (layout.Wide ? 1 : 257));
            }
        }
        Copy(layout.W, layout.H, 0);
        Copy(layout.U, layout.V, layout.H);
        return (x,y) => thresholds[lattice.Index(x,y)];
    }

    static Func<int,int,ushort>? Spots(PdfFile file, Dict d, PdfFunctions funcs, int dpi, CancellationToken token)
    {
        var spot = file.Resolve(d.Get("SpotFunction"));
        if (file.Version=="2.0")
        {
            // Table 128. Name lists are preferences, in document order.
            // A device that knows none of them must apply its default screen.
            if (spot is object?[] names)
            {
                spot = null;
                for (int i=0; i<names.Length; i++)
                {
                    if ((i & 1023)==0) token.ThrowIfCancellationRequested();
                    if (file.Resolve(names[i]) is not string candidate)
                        throw new InvalidDataException("Expected spot function names.");
                    if (Known(candidate)) { spot = candidate; break; }
                }
                if (spot == null) return null;
            }
            else if (spot is string requested && !Known(requested)) return null;
        }
        var fn = spot is Dict ? funcs.Prepare(spot) : null;
        double frequency = file.Num(d.Get("Frequency"));
        double degrees = file.Num(d.Get("Angle"), double.NaN) % 360;
        double angle = degrees * Math.PI / 180;
        if (!(frequency > 0 && double.IsFinite(frequency) && double.IsFinite(angle)) ||
            fn == null && (spot is not string name || !Known(name))) throw new InvalidDataException("Invalid screen.");
        bool accurate = file.Resolve(d.Get("AccurateScreens")) is true;
        // Positive Type 1 angles turn towards positive device y, down
        // on this raster. Project pixel centres back into the unrotated cell.
        double c = Math.Abs(degrees) is 90 or 270 ? 0 : Math.Cos(angle);
        double s = degrees % 180 == 0 ? 0 : -Math.Sin(angle);
        double length = dpi/frequency;
        if (!(length > 0) || !double.IsFinite(length) || !double.IsFinite(3e9/length))
            throw new InvalidDataException("Halftone cell limit.");
        // Large cells also use a bounded rank map to avoid a device-sized
        // allocation. Ordinary cells snap their axes to the pixel grid.
        if (!accurate && length > 1024)
        {
            double axisX = Math.Round(c*length), axisY = Math.Round(s*length);
            length = double.Hypot(axisX,axisY);
            c = axisX/length;
            s = axisY/length;
        }
        bool projected = accurate || length > 1024;
        int dx = projected ? 256 : (int)Math.Round(c*length);
        int dy = projected ? 0 : (int)Math.Round(s*length);
        // A period shorter than a pixel still needs a nonempty tile.
        if (dx == 0 && dy == 0)
        {
            if (Math.Abs(c) >= Math.Abs(s)) dx = Math.Sign(c);
            else dy = Math.Sign(s);
        }
        int count = dx*dx + dy*dy;
        var lattice = new Lattice(dx, dx, dy, dy);
        var order = new (double Value, int Index)[count];
        // A tiny negative residual at a right angle can round to exactly
        // one after subtracting floor. Wrap it to the next cell's origin.
        static double Fraction(double t)
        {
            double f = t - Math.Floor(t);
            return f < 1 ? f : 0;
        }
        for (int i = 0; i < count; i++)
        {
            if ((i & 1023) == 0) token.ThrowIfCancellationRequested();
            double x = i%lattice.Columns + .5, y = i/lattice.Columns + .5;
            double a = 2*Fraction((x*dx-y*dy)/count)-1;
            double b = 2*Fraction((x*dy+y*dx)/count)-1;
            double v = fn == null ? Spot((string)spot!, a, b) :
                fn([a,b]) is [var value] ? value : throw new InvalidDataException("Invalid spot function output.");
            if (!ValidSpot(v))
                throw new InvalidDataException("Spot function output outside -1 to 1.");
            order[i] = (v, i);
        }
        Array.Sort(order);
        var table = new ushort[count];
        for (int i = 0; i < count; i++)
            table[order[i].Index] = (ushort)Math.Ceiling((i+.5)*65535/count);
        if (!projected) return (x,y) => table[lattice.Index(x,y)];
        // Evaluate positions continuously at the requested angle and frequency
        // using a 256 x 256 rank map instead of quantising the cell vectors.
        return (x,y) => table[(int)(256*Fraction(((x+.5)*c-(y+.5)*s)/length)) +
                              256*(int)(256*Fraction(((x+.5)*s+(y+.5)*c)/length))];
    }

    internal static Dict? Component(PdfFile file, Dict ht, string colorant)
    {
        if (file.Num(ht.Get("HalftoneType")) != 5) return ht;
        var chosen = (colorant is "Type" or "HalftoneType" or "HalftoneName" ? null : file.Dictionary(ht.Get(colorant))) ??
            file.Dictionary(ht.Get("Default"));
        if (chosen == null && file.Resolve(ht.Get("HalftoneName")) is not byte[])
            throw new InvalidDataException("Missing component halftone.");
        return chosen;
    }

    internal static Func<int,int,ushort>? Compile(PdfFile file, Dict ht, int dpi, CancellationToken token)
    {
        double type = file.Num(ht.Get("HalftoneType"));
        // There is no proprietary names database on this output device.
        // Prefer a complete explicit definition, otherwise its default.
        if (file.Resolve(ht.Get("HalftoneName")) is byte[] &&
            (file.Resolve(ht.Get("HalftoneType")) == null ||
             type==1 && (file.Resolve(ht.Get("Frequency"))==null || file.Resolve(ht.Get("Angle"))==null ||
                         file.Resolve(ht.Get("SpotFunction"))==null) ||
             type is 6 or 10 or 16 && IncompleteDimensions(file,ht,(int)type))) return null;
        return type switch
        {
            1 => Spots(file, ht, new PdfFunctions(file), dpi, token),
            6 or 10 or 16 => Thresholds(file, ht, (int)type, token),
            _ => throw new InvalidDataException("Unknown or nested composite halftone.")
        };
    }

    // Transfer operates on additive values even when output is subtractive.
    // The component halftone has priority over the graphics-state function.
    internal static Dict? Transfer(PdfFile file, Dict? ht, Dict? component, object? transfer, string colorant)
    {
        int position = colorant switch
        {
            "Red" or "Cyan" => 0, "Green" or "Magenta" => 1,
            "Blue" or "Yellow" => 2, "Gray" or "Black" => 3,
            // 32000-1 10.5.5.6. EC3 #311 removes the implicit gray
            // transfer for a spot ink when there is no composite screen.
            _ when file.Version != "2.0" && file.Num(ht?.Get("HalftoneType")) != 5 => 3,
            _ => -1
        };
        var chosen = file.Resolve(component?.Get("TransferFunction"));
        if (chosen == null && position >= 0)
        {
            chosen = file.Resolve(transfer);
            if (chosen is object?[] list)
            {
                if (list.Length != 4) throw new InvalidDataException("A transfer array requires four entries.");
                chosen = file.Resolve(list[position]);
            }
        }
        return chosen switch
        {
            null or "Identity" or "Default" => null,
            Dict fn => fn,
            _ => throw new InvalidDataException("Invalid device transfer function.")
        };
    }

    internal static int Origin(double points, int dpi)
    {
        double value = Math.Floor(points*dpi/72 + .5);
        if (!double.IsFinite(value) || Math.Abs(value) > 1e9) throw new InvalidDataException("Halftone origin limit.");
        return (int)value;
    }

    // Thresholds subdivide every interval between adjacent device codes.
    // Work in exact fractions of 65535, including equality and both endpoints.
    internal static int Shade(int light, int threshold, int levels)
    {
        long scaled = (long)light * (levels - 1);
        return (int)(scaled / 65535) + (scaled % 65535 >= Math.Max(1, threshold) ? 1 : 0);
    }

    internal static void Apply(PdfFile file, Dict? ht, string colorant, int dpi, int width, ReadOnlySpan<ushort> samples,
        int levels, Span<byte> bilevel, Span<ushort> codes, CancellationToken token, object? graphicsTransfer, int originX, int originY)
    {
        var component = ht == null ? null : Component(file, ht, colorant);
        var screen = component == null ? null : Compile(file, component, dpi, token);
        var transfer = Transfer(file, ht, component, graphicsTransfer, colorant) is { } function
            ? new PdfFunctions(file).Prepare(function) : null;
        var mapped = transfer != null ? new int[65536] : null;
        for (int i = 0; i < samples.Length; i++)
        {
            if ((i & 65535) == 0) token.ThrowIfCancellationRequested();
            int gray = samples[i];
            if (mapped != null)
            {
                if (mapped[gray] == 0)
                {
                    if (transfer!([gray/65535d]) is not [var g])
                        throw new InvalidDataException("Invalid halftone transfer output.");
                    mapped[gray] = 1 + (int)Math.Round(65535*Math.Clamp(g, 0, 1));
                }
                gray = mapped[gray]-1;
            }
            int threshold = screen?.Invoke(i%width - originX, i/width - originY) ?? 32768;
            int code = Shade(gray, threshold, levels);
            if (codes.IsEmpty) bilevel[i] = (byte)(255*code);
            else codes[i] = (ushort)code;
        }
    }
}
