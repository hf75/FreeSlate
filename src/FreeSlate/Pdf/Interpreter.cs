using System.Globalization;
using System.Text;
using FreeSlate.Html;
using FreeSlate.Rendering;

namespace FreeSlate.Pdf;

sealed record PdfPage(Dict Page, Dict Resources, double Width, double Height, Matrix Transform,
    double[] MediaBox, double[] CropBox, int Rotation, XfaSheet? Xfa = null, bool HasCrop = false)
{
    internal (double Left,double Top,double Right,double Bottom)? PresentationClip { get; init; }
    internal PdfPrintPlacement? PrintCell { get; init; }
    internal PdfPageRectangle PrintBounds { get; init; } = new(0,0,0,0);
}

/// <summary>ISO 32000, 7.8, 8 and 9. Execute into page coordinates. Each Form invocation has its
/// own stack, current path, text object and resources. Clip groups end with the saved state.</summary>
sealed partial class Interpreter(PdfFile file, Dictionary<Dict, PdfFont> fonts, LayerVisibility hidden,
    PdfPage page, Func<Dict, PdfViewTarget?> destination)
{
    internal ReferenceView? ReferenceView { get; init; }
    public PaintSelection? Selection { get; init; }
    public Dict? Artwork { get; init; }

    sealed record State(Matrix Ctm, List<VectorMark> Output)
    {
        public double Width = 1, Miter = 10, Offset, FillAlpha = 1, StrokeAlpha = 1;
        public double Flatness;
        public double? Smoothness;
        public bool AdjustStroke, SuppressTransfer;
        public int Cap, Join, ClipDepth;
        public double[] Dash = [];
        public uint Fill = 0xff000000, Stroke = 0xff000000;
        public Ink? FillInk, StrokeInk;
        public bool FillOverprint, StrokeOverprint, NonzeroOverprint, InTransparencyGroup;
        public object? FillSpace = "DeviceGray", StrokeSpace = "DeviceGray";
        public Dict? Pattern, StrokePattern;
        public PaintSelection.Frame? Brush, StrokeBrush;
        // The operators that chose the patterns, the colors and the font, and the clip paths.
        public (ContentTrace.Run Run, int At)? FillSetter, StrokeSetter, FontSetter;
        public ContentTrace.Paint? FillPaint, StrokePaint;
        public ContentTrace.Cut? Cuts;
        public (double X, double Y, double R, double T) ClipBox;
        // Whether the clip path is this box, and what the groups around do to everything in them.
        public bool ClipExact = true, Veiled;
        public double Fade = 1;
        public bool SelectedMask;
        public Matrix PatternBase;
        public State? PatternParent;
        public string Blend = "normal";
        public string Intent = "RelativeColorimetric";
        public BlackPointMode BlackPoint;
        public (double[] Values, Dict? Resources)? FillSource, StrokeSource;
        public List<VectorMark>? Mask;
        public byte[]? MaskTransfer;
        public VectorTransfer? Transfer;
        public Dict? Halftone, BlackGeneration, UndercolorRemoval;
        public object? NativeTransfer;
        public (double X, double Y) ScreenOrigin;
        public bool Luminosity, AlphaIsShape, Knockout, TextKnockout = true;
        public Prefix? Backdrop;
        public PdfFont? Font;
        public Matrix Text = Matrix.Identity, Line = Matrix.Identity;
        public double Size, Leading, WordSpace, CharSpace, Scale = 1, Rise;
        public int Mode;
        public bool Stencil, GlyphStencil;
    }

    readonly Dictionary<int, string> marked = [];
    readonly Dictionary<(Dict Stream, int Id), string> formText = [];
    int captured;
    int lastLetterEnd = -1;
    readonly List<PdfGlyph> glyphs = [];
    readonly List<PdfAnnotation> annotations = [];
    readonly HashSet<Dict> active = [];
    int operations, tokens, marks;

    bool ModernBlends => file.Version == "2.0";

    public PdfPageResult Render(int number, bool forHtml = false)
    {
        var scene = new PageScene { Number = number, Paper = $"pdf{number}", Width = page.Width, Height = page.Height };
        var root = new VectorCanvas(page.Width, page.Height, number, []) { PdfOrigin = file.ExportIdentity };
        scene.Items.Add(root);
        colorResources = file.Dictionary(page.Resources.Get("ColorSpace"));
        if (file.Validating) CheckGroup(page.Page, page.Resources, true);
        var attributes = file.Dictionary(page.Page.Get("Group"));
        if (file.Name(attributes?.Get("S")) != "Transparency") attributes = null;
        var rawSpace = file.Resolve(attributes?.Get("CS"));
        if ((rawSpace != null || GroupTrace != null || SelectedOutputIntent != null) &&
            (!Printing || Device!.EnterGroup()))
            blending = GroupSpace(SelectGroupSpace(page.Page,page.Resources,rawSpace,true,"Page"), forHtml);
        else if (Device is { ComponentReplay: true, NativePage: true }) blending = new(Device.Process ? NativeCmyk : NativeSpot);
        // The SVG projection pass must retain every image's decoded samples
        // before any blends are executed, including those in the backdrop.
        if (forHtml) blending ??= new(NativeRgb);
        if (blending?.Native != null) groupDepth++;
        double[] zero = [0];
        uint black = Color("DeviceGray", zero);
        var state = new State(page.Transform, root.Marks)
        {
            Fill = black, Stroke = black, FillSource = (zero, colorResources), StrokeSource = (zero, colorResources)
        };
        state.InTransparencyGroup = attributes!=null;
        state.Knockout = file.Resolve(attributes?.Get("K")) is true;
        if (page.Xfa != null) DrawXfa(state, page.Xfa, number);
        if (RemovalOverlays is { } marks) PaintRemovalOverlays(state,marks);
        else if (ArtworkFrame is { } frame) ActiveFrame(state,frame.Active,frame.Width,frame.Height,frame.Token);
        else if (Artwork != null)
        {
            if (file.Name(Artwork.Get("Subtype")) == "Form")
            {
                if (!PlaceAppearance(state,Artwork,0,0,page.Width,page.Height,page.Resources))
                    throw new InvalidDataException("Invalid media form bounds.");
            }
            else if (Visible(Artwork.Get("OC")))
                Image(state with { Ctm = state.Ctm.Then(Matrix.Scale(page.Width,page.Height)) },Artwork,page.Resources);
        }
        else
        {
            var (program, spans) = PageProgram();
            if (program != null) Execute(program, PrintArea(state), page.Resources, spans: spans);
        }
        var annots = SuppressAnnotations ? [] : file.Array(page.Page.Get("Annots"));
        for (int i = 0; i < annots.Length; i++)
            if (file.Dictionary(annots[i]) is { } d)
            {
                if (file.StructureItems is { } items) structureScope = items.Visit(default,page.Page,d);
                if (Selection != null) Selection.Annotation = i;
                bool physical=page.PrintCell!=null && file.Name(d.Get("Subtype"))=="Watermark" &&
                    file.Dictionary(d.Get("FixedPrint"))!=null;
                Annotation(d,physical ? state : PrintArea(state),number,i);
                structureScope = default;
            }
        if (openNotes.Count > 0) DisplayNotes(state);
        if (Device == null && blending?.Native == null) PreviewOverprint(root, state.Knockout);
        if (Device is { ComponentReplay:false }) Device.Capture(root, state.Knockout);
        CompletePageGroup(root, state.Knockout);
        if (blending?.Native != null) groupDepth--;
        if (page.PresentationClip is { } clip)
        {
            // The chosen area defines page size and coordinates. Clipping is
            // independent and includes appearances as well as page content.
            var bounds = new VectorGeometry(Rect(clip.Left,clip.Top,clip.Right-clip.Left,clip.Bottom-clip.Top),Matrix.Identity);
            var contents = new List<VectorMark>(root.Marks);
            root.Marks.Clear();
            if (clip.Right > clip.Left && clip.Bottom > clip.Top)
                root.Marks.Add(new VectorGroup(contents,[bounds]) { ClipOnly = true });
        }
        ValidateScene(root);
        return new(scene, text.ToString(), glyphs, annotations)
        {
            MarkedContent = marked, FormContent = formText, AlternateSpans = alternateSpans,
            SemanticText = semantic?.ToString(), ExpandedText = expanded?.ToString(),
            SemanticLanguages = (semantic ?? text).LanguageRanges(),
            ExpandedLanguages = expanded?.LanguageRanges()
        };
    }

    internal (byte[]? Program, List<(int Start, int? Number)>? Spans) PageProgram(bool locate = false)
    {
        var contents = file.Resolve(page.Page.Get("Contents"));
        if (contents is object?[] streams)
        {
            if (file.Validating && streams.Length == 0)
                file.Violation("7.7.3.3", "content.array.empty", "The page Contents array must not be empty.");
            // Contents is one program. Preserve the state and operand list even
            // across streams. Splits must be at lexical token boundaries.
            using var joined = new MemoryStream();
            List<(int Start, int? Number)>? spans = file.Validating || locate ? [] : null;
            foreach (var item in streams)
                if (file.Dictionary(item) is { Stream: not null } d)
                {
                    var bytes = file.Decode(d);
                    if (joined.Length + bytes.Length + 1 > PdfFile.Limit) throw new InvalidDataException("Page stream limit.");
                    spans?.Add(((int)joined.Length, d.Number));
                    joined.Write(bytes);
                    joined.WriteByte(10);
                }
                else if (file.Validating)
                    file.Violation("7.7.3.3", "content.array.stream", "Each page Contents array element must resolve to a stream.");
            return (joined.ToArray(), spans);
        }
        else if (contents is Dict { Stream: not null } single)
            return (file.Decode(single), file.Validating || locate ? [(0, single.Number)] : null);
        else if (file.Validating && contents != null)
            file.Violation("7.7.3.3", "content.type", "Page Contents must be a stream or array of streams.");
        return (null, null);
    }

    static string N(double value)
    {
        if (!double.IsFinite(value) || Math.Abs(value) > 1e15) throw new InvalidDataException("PDF coordinate out of range.");
        return value.ToString("0.########", CultureInfo.InvariantCulture);
    }
    static string Rect(double x, double y, double w, double h) => $"M{N(x)} {N(y)}h{N(w)}v{N(h)}h{N(-w)}Z";
    internal static Matrix MatrixOf(double[] a) => a.Length != 6 ? Matrix.Identity : new(a[0], a[1], a[2], a[3], a[4], a[5]);
    static uint Alpha(uint color, double alpha) => color & 0x00ffffff | (uint)Math.Round(Math.Clamp(alpha, 0, 1) * (color >> 24)) << 24;
    static VectorPen Pen(State s, double scale = 1) => new(Alpha(s.Stroke, s.StrokeAlpha), s.Width * scale,
        s.Cap, s.Join, s.Miter, scale == 1 ? s.Dash : s.Dash.Select(v => v * scale).ToArray(), s.Offset * scale)
        { AdjustStroke = s.AdjustStroke };

    void Emit(State s, VectorMark mark, bool container = false)
    {
        if (Selection != null && !container && !Selection.Paint && !s.SelectedMask) return;
        if (++marks > 1_000_000) throw new InvalidDataException("PDF mark limit.");
        // 11.7.4.4 applies to a single combined operator, including text
        // modes 2 and 6. Separate fills and strokes keep their own opacity.
        if (mark is VectorPath { Fill: { } fill, Stroke: { } stroke } path)
        {
            if (CombinedOverprint(s))
            {
                if (s.FillAlpha != 1 || s.Mask != null || s.Blend != "normal")
                {
                    var opaque = path with
                    {
                        Fill = fill | 0xff000000,
                        Stroke = stroke with { Color = stroke.Color | 0xff000000 }
                    };
                    bool depends = processPaints.TryGetValue(path.Shape,out var native) &&
                        (native.Fill.Keep != 0 || native.Stroke.Keep != 0);
                    mark = new VectorGroup([opaque],Opacity:s.FillAlpha,Blend:s.Blend,Mask:s.Mask,Luminosity:s.Luminosity)
                    {
                        MaskTransfer = s.MaskTransfer,
                        Backdrop = depends ? Capture(Before(s)) : null
                    };
                    s = s with { Blend = "normal", Mask = null, Transfer = null };
                }
            }
            else if (!s.AlphaIsShape && (stroke.Color >> 24 != 255 || s.StrokeOverprint))
                mark = CombinedKnockout(path,true,false);
        }
        // 11.7.5.2. Transparent elementary paints and their ancestors
        // select the page's default transfer. Soft-mask TR is independent.
        var transfer = s.Transfer;
        if (transfer != null && (s.SuppressTransfer || s.Blend != "normal" || s.Mask != null ||
            (mark is VectorPath p ? p.Fill != null && s.FillAlpha != 1 || p.Stroke != null && s.StrokeAlpha != 1
                : s.FillAlpha != 1))) transfer = null;
        if (s.Blend != "normal" || s.Mask != null || transfer != null)
            mark = new VectorGroup([mark], Blend: s.Blend, Mask: s.Mask, Luminosity: s.Luminosity)
                { MaskTransfer = s.MaskTransfer, Transfer = transfer };
        if (s.Knockout && s.AlphaIsShape && s.Blend != "normal")
            mark = new VectorGroup([mark], Isolate: true) { Backdrop = Capture(Before(s)) };
        if (s.AlphaIsShape) mark = mark with { AlphaIsShape = true };
        s.Output.Add(mark);
    }

    static State Clip(State s, List<VectorGeometry> shapes)
    {
        if (s.ClipDepth >= 128) throw new InvalidDataException("Clipping depth limit.");
        var group = new VectorGroup([], shapes) { ClipOnly = true };
        var backdrop = Before(s);
        s.Output.Add(group);
        return s with { Output = group.Children, ClipDepth = s.ClipDepth + 1, Backdrop = backdrop };
    }

    static void Dash(State s, double[] a, double offset)
    {
        s.Dash = a.Length > 0 && a.All(x => x >= 0) && a.Any(x => x > 0) ? a.Length % 2 == 0 ? a : [.. a, .. a] : [];
        // Reduce in double precision before narrowing to the drawing backend's float phase.
        // An odd array repeats twice before the on/off sequence returns to its start.
        double period = s.Dash.Sum();
        s.Offset = period > 0 && double.IsFinite(period) ? offset % period : 0;
        if (s.Offset < 0) s.Offset += period;
    }

    internal bool Progressive { get; init; }

    PdfFont Font(Dict d, bool appearanceDefault = false)
    {
        if (!fonts.TryGetValue(d, out var font)) fonts[d] = font = new PdfFont(file, d, progressive:Progressive, appearanceDefault:appearanceDefault);
        return font;
    }

    object? Resource(Dict resources, string kind, string name) => file.Resolve(file.Dictionary(resources.Get(kind))?.Get(name));

    public string LayerUsage { get; init; } = "View";

    // 8.11. A group whose intent does not participate is omitted from membership
    // tests, including negations. With no participating groups, content is visible.
    readonly Dictionary<Dict, bool> visibility = [];
    internal bool Visible(object? value)
    {
        if (value == null) return true;
        var root = file.Dictionary(value);
        if (root != null && ReferenceView != null && ReferenceView.Layers.TryGetValue(root,out bool captured)) return captured;
        if (hidden.MissingProperties || hidden.IgnoreAll) return true;
        if (root != null && visibility.TryGetValue(root, out bool cached)) return cached;
        if (root == null) return true;
        bool result = file.Name(root.Get("Type")) switch
        {
            "OCG" when IsGroup(root) => GroupState(root) ?? true,
            "OCMD" => MembershipState(root) ?? true,
            _ => true
        };
        visibility[root] = result;
        return result;
    }

    void PaintShape(State s, VectorGeometry shape, Dict resources, bool fill, bool stroke, double penScale = 1,
        string? label = null, double em = 0)
    {
        if (fill && s.Pattern != null)
        {
            Pattern(s with { StrokePattern = null, Stroke = s.Fill }, s.Pattern, shape, resources, s.PatternBase);
            fill = false;
        }
        bool patternedStroke = stroke && s.StrokePattern != null;
        if (fill || stroke && !patternedStroke)
            EmitPaint(s, new VectorPath(shape, fill ? Alpha(s.Fill, s.FillAlpha) : null,
                stroke && !patternedStroke ? Pen(s, penScale) : null, Text: label)
                { UnitsPerEm = em, ForceBold = label!=null && s.Font?.Characteristics.ForceBold==true });
        if (!patternedStroke) return;
        // A stroke has width, caps, joins and possibly dashes. Use their exact covered area
        // in either backend, retaining the original soft mask on the enclosing group.
        var target = new List<VectorMark>();
        var state = s with { Output = target, Fill = s.Stroke, FillInk = s.StrokeInk, FillAlpha = s.StrokeAlpha,
            Mask = null, MaskTransfer = null, Transfer = null, Blend = "normal", StrokePattern = null };
        Pattern(state with { Brush = s.StrokeBrush }, s.StrokePattern!, new(Rect(0, 0, page.Width, page.Height), Matrix.Identity), resources, s.PatternBase);
        var mask = new VectorPath(shape, null, Pen(s, penScale) with { Color = 0xffffffff });
        Emit(s, new VectorGroup(target, Mask: [mask]) { MaskIsShape = true }, container: true);
    }

    void Execute(byte[] data, State initial, Dict resources, Dict? owner = null, List<(int Start, int? Number)>? spans = null,
        double[]? glyphBox = null, string kind = "Page", PaintSelection.Frame? brush = null)
    {
        var caller = Selection?.Current;
        Selection?.Enter(owner, kind, brush);
        var traced = Trace?.Enter(data, resources, owner, kind);
        if (traced.HasValue && kind == "Form" && file.Dictionary(owner?.Get("OC")) is { } layer) Trace!.Layer = new(layer, Trace.Layer);
        var previous = (intent, colorResources, blackPoint, structureScope, spanLanguage, structuralRun);
        try
        {
            colorResources = file.Dictionary(resources.Get("ColorSpace"));
            var check = file.Diagnostics?.Programs.Begin(kind,owner,file.Diagnostics.Page,data.Length,
                validatingHidden != 0 && !checkingAlternatives, checkingAlternatives,false,spans);
            ExecuteStream(data, initial, resources, owner, spans, glyphBox);
            if (check != null) file.Diagnostics!.Programs.Finish(check,owner,kind);
        }
        finally
        {
            (intent, colorResources, blackPoint, structureScope, spanLanguage, structuralRun) = previous;
            if (caller.HasValue) Selection!.Current = caller.Value;
            if (traced.HasValue) Trace!.Leave(traced.Value);
        }
    }

    void ExecuteStream(byte[] data, State initial, Dict resources, Dict? owner, List<(int Start, int? Number)>? spans, double[]? glyphBox)
    {
        var s = initial with { };
        // A d1 glyph may be filled with a coloured tiling pattern. The glyph
        // cannot set colour, but the pattern cell supplies its own colours.
        bool tile = owner != null && file.Num(owner.Get("PatternType")) == 1;
        if (tile)
        {
            s.Stencil = file.Num(owner!.Get("PaintType")) == 2;
            s.GlyphStencil = false;
        }
        // A stencil supplies shape only. An inherited pattern must remain
        // anchored across successive glyphs despite the glyph CTM changing.
        if (!s.Stencil)
        {
            s.PatternBase = initial.Ctm;
            s.PatternParent = initial;
        }
        var validation = file.Validating ? new ContentValidation(file, resources, owner?.Number, spans,
            glyphBox != null, glyphBox: glyphBox, crop: owner==null ? page.CropBox : null, tiling: tile) : null;
        var stack = new Stack<State>();
        var scopes = new Stack<MarkedScope>();
        bool reverse = false;
        bool show = validatingHidden == 0;
        var path = new StringBuilder();
        bool? clip = null;
        var textClip = new List<VectorGeometry>();
        int textBegin = 0;
        List<VectorMark>? textOutput = null;
        int textStart = 0;
        var args = new List<object?>();
        var lex = file.Lex(data);
        if (validation != null && spans is { Count:>1 })
        {
            lex.StringRead = (begin,end,_) => validation.Token(begin,end);
            lex.InlineRead = validation.Token;
        }
        int compatibility = 0;
        object? A(int i) => i >= 0 && i < args.Count ? args[i] : null;
        double D(int i) => A(i) as double? ?? 0;
        string Key(int i) => A(i) as string ?? "";
        Dict? Find(string kind, int i = 0) => Resource(resources, kind, Key(i)) as Dict;
        void Move(double x, double y) => s.Text = s.Line = s.Line.Then(Matrix.Translate(x, y));
        // 8.5.2-3. A move alone is invisible. A closed point or coincident
        // segments have distinct fill and cap semantics in PDF and SVG.
        int subpath = -1;
        bool closed = false, segment = false, hasLength = false;
        List<(double X, double Y)>? points = null;
        double px = 0, py = 0, startX = 0, startY = 0;
        void NextTextLine()
        {
            if (!checkingAlternatives && glyphDepth==0 && maskDepth==0 && patternDepth==0 && s.Leading!=0)
                structureScope.Lines?.Advance();
            Move(0,-s.Leading);
        }
        void FinishSubpath()
        {
            if (subpath < 0 || hasLength) return;
            path.Length = subpath;
            if (!segment && !closed) return;
            points ??= [];
            if (points.Count >= 65_536) throw new InvalidDataException("Too many single-point PDF subpaths.");
            points.Add((startX, startY));
        }
        void Begin(double x, double y)
        {
            FinishSubpath();
            subpath = path.Length;
            px = startX = x;
            py = startY = y;
            closed = segment = hasLength = false;
            path.Append('M').Append(N(x)).Append(' ').Append(N(y));
            Trace?.Reach(x, y);
        }
        void Close()
        {
            if (closed || subpath < 0) return;
            px = startX; py = startY;
            closed = true;
            path.Append('Z');
        }
        void Continue()
        {
            if (closed) Begin(px, py);
            segment = true;
        }
        void Point(string op, int i)
        {
            Continue();
            px = D(i); py = D(i + 1);
            hasLength |= px != startX || py != startY;
            path.Append(op).Append(N(px)).Append(' ').Append(N(py));
            Trace?.Reach(px, py);
        }
        void Paint(bool fill, bool stroke, bool evenOdd)
        {
            FinishSubpath();
            bool draw = show && (path.Length != 0 || points != null) && (fill || stroke);
            if (!show && validation != null && (path.Length != 0 || points != null))
                CheckSuppressedPatterns(s,resources,fill,stroke);
            if (Trace != null) TracePath(s, resources, fill, stroke, evenOdd, clip, path);
            else if (draw || clip != null)
            {
                var geometry = new VectorGeometry(path.ToString(), s.Ctm, evenOdd)
                    { Flatness = s.Flatness, PixelPoints = points?.ToArray(), GlyphStencil = s.GlyphStencil };
                if (draw && points == null) PaintShape(s, geometry, resources, fill, stroke);
                else if (draw)
                {
                    if (fill) PaintShape(s, geometry, resources, true, false);
                    if (stroke)
                    {
                        if (s.Cap == 1)
                            foreach (var (x, y) in points!)
                            {
                                string p = N(x) + " " + N(y);
                                path.Append('M').Append(p).Append('L').Append(p);
                            }
                        if (path.Length > 0) PaintShape(s, geometry with { Data = path.ToString(), PixelPoints = null, RoundPoints = s.Cap == 1 },
                            resources, false, true);
                    }
                }
                // 8.11.3.2. Hidden marked content still changes the graphics state.
                if (clip is bool rule) s = Clip(s, [geometry with { EvenOdd = rule }]);
            }
            path.Clear();
            subpath = -1;
            closed = false;
            points = null;
            clip = null;
        }

        while (true)
        {
            lex.Skip();
            if (lex.Peek < 0) break;
            if ((tokens & 4095) == 0) file.Diagnostics?.Cancellation.ThrowIfCancellationRequested();
            if (++tokens > 32_000_000 || args.Count > 65536 || path.Length > 16_000_000)
                throw lex.Error("Page operation limit");
            int offset = lex.Position;
            var operand = lex.Read(false);
            if (operand is not Keyword keyword)
            {
                // A keyword terminates an operand list. PDF strings and names cannot be operators.
                args.Add(operand);
                continue;
            }
            if (++operations > 8_000_000) throw lex.Error("Operator limit");
            var op = keyword.Value;
            Selection?.Seek(offset);
            if (Trace != null) Trace.At = offset;
            validation?.Operator(op, args, s, offset, compatibility,lex.HasLiteralPair,
                structureScope.IllustrationOwner==(owner ?? page.Page) ? structureScope : default);
            if (!checkingAlternatives && show && structureScope.Bounds!=null &&
                op is "S" or "s" or "f" or "F" or "f*" or "B" or "B*" or "b" or "b*" or "Do" or "BI" or "sh")
                structureScope.Bounds.Paint(file);
            (intent, blackPoint) = (s.Intent, s.BlackPoint);
            if (s.Stencil && op is "CS" or "cs" or "G" or "g" or "RG" or "rg" or "K" or "k"
                or "SC" or "SCN" or "sc" or "scn" or "sh" or "ri")
            {
                args.Clear();
                continue;
            }
            switch (op)
            {
                case "q":
                    if (stack.Count > 1024) throw lex.Error("Graphics stack limit");
                    stack.Push(s with { });
                    break;
                case "Q":
                    if (stack.TryPop(out var previous)) s = previous;
                    else file.Warnings.Add("Unbalanced Q");
                    break;
                case "cm": s = s with { Ctm = s.Ctm.Then(new Matrix(D(0), D(1), D(2), D(3), D(4), D(5))) }; break;
                case "w": s.Width = Math.Max(0, D(0)); break;
                case "J": s.Cap = Math.Clamp((int)D(0), 0, 2); break;
                case "j": s.Join = Math.Clamp((int)D(0), 0, 2); break;
                case "M": s.Miter = Math.Max(1, D(0)); break;
                case "d": Dash(s, file.Numbers(A(0)), D(1)); break;
                case "gs":
                    if (Find("ExtGState") is { } gs)
                        Extended(s, s.Stencil ? StencilParameters(gs,s.GlyphStencil) : gs, resources, inText: textOutput != null);
                    break;
                case "m": Begin(D(0), D(1)); break;
                case "l": Point("L", 0); break;
                case "c": Point("C", 0); Point(" ", 2); Point(" ", 4); break;
                case "v":
                    Continue();
                    path.Append('C').Append(N(px)).Append(' ').Append(N(py));
                    Point(" ", 0);
                    Point(" ", 2);
                    break;
                case "y": Point("C", 0); Point(" ", 2); Point(" ", 2); break;
                case "h": Close(); break;
                case "re":
                    Begin(D(0), D(1));
                    path.Append('h').Append(N(D(2))).Append('v').Append(N(D(3))).Append('h').Append(N(-D(2)));
                    Trace?.Reach(D(0) + D(2), D(1) + D(3));
                    hasLength = D(2) != 0 || D(3) != 0;
                    Close();
                    break;
                case "W" or "W*": clip = op == "W*"; break;
                case "n": Paint(false, false, false); break;
                case "s": Close(); goto case "S";
                case "S": Paint(false, true, false); break;
                case "f" or "F" or "f*": Paint(true, false, op == "f*"); break;
                case "b" or "b*": Close(); goto case "B";
                case "B": case "B*": Paint(true, true, op.EndsWith('*')); break;
                case "CS" or "cs":
                    // 8.6.8. The four built-in names bypass resource lookup.
                    // Until a pattern is selected, Pattern paints nothing.
                    var key = Key(0);
                    var space = BuiltInSpace(key) ? key : Resource(resources, "ColorSpace", key) ?? key;
                    SetColor(s, op == "CS", space, InitialSamples(space), SpaceName(space) == "Pattern" ? new Dict() : null);
                    if (Trace?.Current is { } chooser)
                    {
                        if (op == "CS") (s.StrokePaint, s.StrokeSetter) = (new(s.Stroke, null, s.PatternBase, (chooser, offset), null), null);
                        else (s.FillPaint, s.FillSetter) = (new(s.Fill, null, s.PatternBase, (chooser, offset), null), null);
                    }
                    break;
                case "G" or "g" or "RG" or "rg" or "K" or "k" or "SC" or "SCN" or "sc" or "scn":
                    bool stroke = char.IsUpper(op[0]);
                    object? cs = op switch { "G" or "g" => "DeviceGray", "RG" or "rg" => "DeviceRGB",
                        "K" or "k" => "DeviceCMYK", _ => stroke ? s.StrokeSpace : s.FillSpace };
                    if (Selection != null)
                    {
                        if (stroke) s.StrokeBrush = Selection.Current;
                        else s.Brush = Selection.Current;
                    }
                    if (Trace?.Current is { } program)
                    {
                        if (stroke) s.StrokeSetter = (program, offset);
                        else s.FillSetter = (program, offset);
                    }
                    SetColor(s, stroke, cs, args.OfType<double>().ToArray(),
                        op is "SCN" or "scn" && args.LastOrDefault() is string ? Find("Pattern", args.Count - 1) : null);
                    if (Trace?.Current is { } owning)
                    {
                        var known = op is "SC" or "SCN" or "sc" or "scn" ? (stroke ? s.StrokePaint : s.FillPaint)?.Space : null;
                        if (stroke) s.StrokePaint = new(s.Stroke, s.StrokePattern, s.PatternBase, known, (owning, offset));
                        else s.FillPaint = new(s.Fill, s.Pattern, s.PatternBase, known, (owning, offset));
                    }
                    break;
                case "sh": if (show && Find("Shading") is { } shading) Shade(s, shading); break;
                case "Do":
                    if (!show && validation == null) break;
                    // Annex G.5. Leave delayed XObjects out of intermediate
                    // drawings. The final pass replays in original paint order.
                    if (Progressive && !file.InLinearCache(file.Dictionary(resources.Get("XObject"))?.Get(Key(0)))) break;
                    if (Find("XObject") is not { } x) { file.Warnings.Add("Missing XObject"); break; }
                    var before = structureScope;
                    try
                    {
                        if (!checkingAlternatives && file.StructureItems is { } objects) structureScope = objects.Visit(before,page.Page,x);
                        // 8.8.2. Neither a visible nor a hidden Do dispatches
                        // these bytes as PDF. The separate resource audit
                        // checks the program, including the PDF 2.0 exclusion.
                        if (file.PostScriptObject(x))
                        {
                            Trace?.Add(new ContentTrace.UnreadMark(offset, s.Ctm) { Cut = s.Cuts });
                            break;
                        }
                        if (show && Trace == null && x.Get("Alternates") != null && file.Name(x.Get("Subtype")) == "Image")
                        {
                            var selected = AlternateImage(x);
                            if (selected != null && (!s.Stencil || file.Resolve(selected.Get("ImageMask")) is true))
                                Image(s, selected, resources);
                            else if (validation != null) CheckHiddenXObject(s, x, resources);
                            break;
                        }
                        if (!show || !Visible(x.Get("OC")))
                        {
                            if (validation != null) CheckHiddenXObject(s, x, resources);
                            break;
                        }
                        if (file.Name(x.Get("Subtype")) == "Form") Form(s, x, resources);
                        else if (file.Name(x.Get("Subtype")) == "Image")
                        {
                            if (!s.Stencil || file.Resolve(x.Get("ImageMask")) is true) Image(s, x, resources);
                        }
                        else
                        {
                            Trace?.Add(new ContentTrace.UnreadMark(offset, s.Ctm) { Cut = s.Cuts });
                            if (file.UnknownFeature!=null && file.Name(x.Get("Subtype"))!="")
                                file.UnknownFeature?.Invoke("XObject");
                            file.Warnings.Add("Unsupported XObject");
                        }
                        break;
                    }
                    finally { structureScope = before; }
                case "BI":
                    var image = Inline(lex, resources, out bool missingSeparator);
                    validation?.InlineImage(image, s, missingSeparator);
                    if (show && (!s.Stencil || image.Get("ImageMask") is true)) Image(s, image, resources);
                    else if (!show && validation != null) Image(s with { Output=[],Backdrop=null },image,resources);
                    break;
                case "BT":
                    if (Trace != null) Trace.Objects++;
                    s.Text = s.Line = Matrix.Identity;
                    textClip.Clear();
                    textBegin = offset;
                    textOutput = s.Output;
                    textStart = s.Output.Count;
                    break;
                case "ET":
                    // 9.3.8. TK treats glyphs as members of a non-isolated knockout group.
                    if (s.TextKnockout && textOutput == s.Output && s.Output.Count > textStart + 1)
                    {
                        int count = s.Output.Count - textStart;
                        var run = s.Output.GetRange(textStart, count);
                        var result = KnockOut(run);
                        s.Output.RemoveRange(textStart, count);
                        s.Output.AddRange(result);
                    }
                    textOutput = null;
                    if (textClip.Count > 0) { s = Clip(s, textClip); textClip = []; }
                    if (Trace?.Current != null) TraceLetters(s, textBegin);
                    break;
                case "Tf":
                    s.Font = Find("Font") is { } font ? Font(font) : null;
                    s.FontSetter = Trace?.Current is { } naming ? (naming, offset) : null;
                    s.Size = D(1);
                    if (s.Font == null) file.Warnings.Add("Missing font resource");
                    break;
                case "Tm": s.Text = s.Line = new(D(0), D(1), D(2), D(3), D(4), D(5)); break;
                case "Td": Move(D(0), D(1)); break;
                case "TD": s.Leading = -D(1); Move(D(0), D(1)); break;
                case "T*": NextTextLine(); break;
                case "Tc": s.CharSpace = D(0); break;
                case "Tw": s.WordSpace = D(0); break;
                case "Tz": s.Scale = D(0) / 100; break;
                case "TL": s.Leading = D(0); break;
                case "Tr": if (D(0) is >= 0 and <= 7) s.Mode = (int)D(0); break;
                case "Ts": s.Rise = D(0); break;
                case "\"": s.WordSpace = D(0); s.CharSpace = D(1); goto case "'";
                case "'": NextTextLine(); goto case "Tj";
                case "Tj": case "TJ":
                    object? operandText = args.LastOrDefault();
                    int textPart = 0;
                    foreach (var token in operandText as object?[] ?? [operandText])
                    {
                        if (Selection != null) Selection.TextPart = textPart;
                        if (Trace != null) Trace.Item = textPart;
                        textPart++;
                        if (token is double advance)
                        {
                            double delta = -advance * s.Size / 1000;
                            s.Text = s.Text.Then(s.Font?.Vertical == true ? Matrix.Translate(0, delta) : Matrix.Translate(delta * s.Scale, 0));
                        }
                        if (token is not byte[] literal) continue;
                        if (s.Font != null) Show(s, literal, resources, textClip, show, reverse);
                        else if (Trace != null) TraceLost(s, literal);
                    }
                    break;
                case "BDC": case "BMC":
                    if (scopes.Count >= 256) throw lex.Error("Marked content depth");
                    var properties = op == "BMC" ? null : A(1) as Dict ?? Find("Properties", 1);
                    scopes.Push(BeginSpan(show,reverse,Key(0),properties));
                    Trace?.Open(Key(0), properties, file.Resolve(properties?.Get("MCID")) is double mcid ? (int)mcid : null, Key(0) == "OC" && A(1) is string);
                    // A nested structural run inherits from the structure
                    // tree even if a surrounding unstructured span has Lang.
                    if (file.Resolve(properties?.Get("MCID")) != null) { spanLanguage = null; structuralRun=true; }
                    else if (Key(0) == "Span" && file.Resolve(properties?.Get("Lang")) is { } lang)
                        spanLanguage = lang is byte[] bytes ? PdfLanguage.Known(file.DecodeTextString(bytes)) : "";
                    if (!checkingAlternatives && file.StructureItems is { } items)
                        structureScope = items.Span(structureScope,page.Page,owner ?? page.Page,Key(0),properties,textOutput != null);
                    if (glyphDepth == 0 && maskDepth == 0 && patternDepth == 0) lastLetterEnd = -1;
                    reverse |= Key(0) == "ReversedChars";
                    if (Key(0) == "OC" && A(1) is string && !Visible(properties)) show = false;
                    break;
                case "EMC":
                    if (!scopes.TryPop(out var scope)) break;
                    Trace?.Close();
                    if (show && glyphDepth == 0 && maskDepth == 0 && patternDepth == 0)
                        EndSpan(scope,owner);
                    (show,reverse,structureScope,spanLanguage,structuralRun) = (scope.Visible,scope.Reverse,scope.Structure,scope.Language,scope.Structured);
                    break;
                case "BX": compatibility++; break;
                case "EX":
                    if (compatibility > 0) compatibility--;
                    else file.Warnings.Add("Unbalanced EX");
                    break;
                case "ri": SetRendering(s, Key(0), null); break;
                case "i": s.Flatness = Math.Clamp(D(0), 0, 100); break;
                case "DP" or "MP" or "d0" or "d1": break;
                default:
                    if (compatibility == 0)
                    {
                        file.UnknownFeature?.Invoke("Operator");
                        if (file.Warnings.Count < 256) file.Warnings.Add($"Unknown PDF operator {op}");
                    }
                    break;
            }
            args.Clear();
        }
        validation?.Finish(args, lex.Position);
    }

    void Show(State s, byte[] bytes, Dict resources, List<VectorGeometry> clip, bool show, bool reverse)
    {
        var font = s.Font!;
        if (file.Validating && font.Type3 != null) file.NoteType3Font(font.Type3,page.Resources);
        if (!checkingAlternatives && bytes.Length>0 && glyphDepth==0 && maskDepth==0 && patternDepth==0)
        {
            structureScope.Lines?.Observe(file,s.Ctm.Then(s.Text),s.Size,font.Vertical);
            if (show && s.Mode is not (3 or 7) && s.Size!=0) structureScope.Bounds?.Paint(file);
        }
        if (file.Validating && file.Version=="2.0" && bytes.Length>0 && s.Mode!=3 && !font.HasProgram)
            file.Diagnostics?.Advise("FontEmbedding","Embed the font used for text outside invisible rendering mode.",
                font.Definition.Number,"9.9.1");
        List<string>? reversed = reverse && show && glyphDepth == 0 && maskDepth == 0 && patternDepth == 0 ? [] : null;
        int length = 0;
        bool word = false, space = false, badSpace = false;
        var traced = Trace == null ? null : TraceText(s, bytes);
        for (int i = 0; i < bytes.Length;)
        {
            if (++operations > 8_000_000 || glyphs.Count >= 1_000_000) throw new InvalidDataException("PDF glyph limit.");
            if (Selection != null) Selection.GlyphOffset = i;
            int start = i;
            var g = font.Next(bytes, ref i);
            if (!checkingAlternatives) file.StructureItems?.Letter(structureScope,page.Page,g.Source,g.Text);
            int before = text.Length;
            if (reverse && file.Validating && !badSpace)
                foreach (char ch in g.Text)
                {
                    if (file.Version == "2.0" ? char.IsWhiteSpace(ch) : ch == ' ') space = word;
                    else if (space)
                    {
                        badSpace = true;
                        file.ContentViolation(file.Version == "2.0" ? "14.8.2.5.3" : "14.8.2.3.3",
                            "content.reversedSpace","Unexpected interior whitespace in a reversed show string.",null);
                        break;
                    }
                    else word = true;
                }
            // Text clipping, like path clipping, persists beyond a hidden marked-content span.
            if (traced != null)
            {
                TraceLetter(s, traced, g, start, i - start);
                if (TextAreas != null && !Trace!.Hidden && glyphDepth == 0 && maskDepth == 0 && patternDepth == 0)
                {
                    TextAreas.Source = (traced, traced.Letters.Count - 1);
                    RecordLetter(s, g, traced.Letters[^1].Place, null);
                }
            }
            else if (show || s.Mode >= 4 && font.Type3 == null) DrawLetter(s, g, resources, clip, visible: show);
            if (file.Validating)
            {
                if (font.Type3 is { } type3 && (!show || s.Mode == 3 ||
                    (s.Mode == 7 || s.Size == 0) && file.Version=="2.0"))
                    CheckSuppressedGlyph(s,type3,g);
                else if (!show && font.Type3 == null && (s.Pattern != null || s.StrokePattern != null))
                    CheckSuppressedPatterns(s,resources,(s.Mode & 3) is 0 or 2,(s.Mode & 3) is 1 or 2);
            }
            if (reversed != null && text.Length > before && g.Text.Length != 0)
            {
                reversed.Add(g.Text);
                length += g.Text.Length;
            }
            var spacing = s.CharSpace + (g.Space ? s.WordSpace : 0);
            s.Text = s.Text.Then(font.Vertical ? Matrix.Translate(0, g.AdvanceY * s.Size + spacing) :
                Matrix.Translate((g.Width * s.Size + spacing) * s.Scale, 0));
        }
        if (reversed is { Count: > 1 }) ReverseCodes(reversed,length);
    }

    void DrawLetter(State s, PdfFont.Letter g, Dict resources, List<VectorGeometry>? clip, bool? lineStart = null,
        bool visible = true)
    {
        var font = s.Font!;
        var local = s.Text.Then(Matrix.Translate(0, s.Rise)).Then(Matrix.Scale(s.Size * s.Scale, s.Size));
        if (font.Vertical) local = local.Then(Matrix.Translate(-g.OriginX, -g.OriginY));
        var position = s.Ctm.Then(local);
        if (visible && glyphDepth == 0 && maskDepth == 0 && patternDepth == 0) RecordLetter(s, g, position, lineStart);
        // Table 103. An empty clip would erase following page content.
        // Size zero affects neither the painted shape nor the clipping path.
        // String decoding, extraction and spacing still proceed normally.
        if (s.Mode == 3 || s.Size == 0 && file.Version == "2.0") return;
        if (font.Type3 is { } type3)
        {
            // 9.3.6. PDF 1.7 suppresses mode 3 only. PDF 2.0 also
            // suppresses mode 7. Neither edition adds a Type 3 text clip.
            if (s.Mode == 7 && file.Version == "2.0") return;
            if (type3.Lookup(g.Procedure) is { } program) DrawProgram(s, type3, program, position);
            return;
        }
        if (g.Path.Length == 0)
        {
            // A clipping string containing only spaces covers no area.
            if (s.Mode >= 4 && clip is { Count: 0 }) clip.Add(new("M0 0Z", Matrix.Identity));
            return;
        }
        var outline = local.Then(g.InkTransform(1));
        var shape = new VectorGeometry(g.Path, s.Ctm.Then(outline));
        int mode = visible ? s.Mode & 3 : 3;
        if (mode == 0) PaintShape(s, shape, resources, true, false, label: g.Text, em: g.Em);
        else if (mode != 3) StrokeLetter(s, g, resources, mode == 2, shape, outline);
        if (s.Mode >= 4) clip?.Add(shape);
    }
}
