using FreeSlate.Html;
using FreeSlate.Rendering;

namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    public Func<string, string?>? XfaLookup { get; init; }
    public double ViewZoom { get; init; } = 1;
    public IReadOnlyDictionary<Dict, Dict>? WidgetOverrides { get; init; }
    readonly Dictionary<Dict, byte[]> maskTransfers = [];
    readonly Dictionary<(object? Transfer, Dict? Screen), VectorTransfer?> deviceTransfers = [];
    static readonly byte[] LinearTransfer = Enumerable.Range(0, 256).Select(i => (byte)i).ToArray();

    byte[] TransferSamples(Dict function)
    {
        if (maskTransfers.TryGetValue(function, out var cached)) return cached;
        var transform = PrepareFunction(function);
        var samples = new byte[256];
        for (int i = 0; i < samples.Length; i++)
        {
            double sample = transform([i / 255.0]).FirstOrDefault();
            samples[i] = (byte)Math.Round(Math.Clamp(sample, 0, 1) * 255);
        }
        return maskTransfers[function] = samples;
    }

    // Transfer to the three components of the display device. A fourth, gray,
    // function belongs to a grayscale output device, not the alpha channel.
    VectorTransfer? DisplayTransfer(object? value, Dict? ht)
    {
        if (ht == null && value is null or "Identity" or "Default") return null;
        if (deviceTransfers.TryGetValue((value, ht), out var cached)) return cached;
        if (deviceTransfers.Count >= 65_536) throw new InvalidDataException("Display transfer limit.");
        byte[] Table(string colorant)
        {
            var component = ht == null ? null : PdfScreen.Component(file, ht, colorant);
            var function = PdfScreen.Transfer(file, ht, component, value, colorant);
            return function == null ? LinearTransfer : TransferSamples(function);
        }
        byte[] red = Table("Red"), green = Table("Green"), blue = Table("Blue");
        return deviceTransfers[(value, ht)] = red == LinearTransfer && green == LinearTransfer && blue == LinearTransfer
            ? null : new VectorTransfer(red, green, blue);
    }

    void Extended(State s, Dict gs, Dict resources, bool inText = false)
    {
        SetRendering(s, file.Name(gs.Get("RI"), s.Intent), file.Resolve(gs.Get("UseBlackPtComp")));
        bool honorTransfer = !file.Suppresses(Pdf20ReadingPolicy.IgnoreLegacyTransferFunctions);
        if (honorTransfer && (file.Resolve(gs.Get("TR2")) ?? file.Resolve(gs.Get("TR"))) is { } device)
            s.NativeTransfer = device;
        if (file.Resolve(gs.Get("HT")) is { } ht) s.Halftone = ht as Dict;
        // The printer applies these curves once on the selected plate
        // after compositing. A luminosity mask has its own independent TR.
        if (Device == null && maskDepth == 0 &&
            (gs.ContainsKey("HT") || honorTransfer && (gs.ContainsKey("TR") || gs.ContainsKey("TR2"))))
            s.Transfer = DisplayTransfer(s.NativeTransfer, s.Halftone);
        if (file.Version == "2.0" && file.Numbers(gs.Get("HTO")) is [var x, var y])
            s.ScreenOrigin = (s.Ctm.A*x + s.Ctm.C*y + s.Ctm.E, s.Ctm.B*x + s.Ctm.D*y + s.Ctm.F);
        if ((file.Resolve(gs.Get("BG2")) ?? file.Resolve(gs.Get("BG"))) is { } bg) s.BlackGeneration = bg as Dict;
        if ((file.Resolve(gs.Get("UCR2")) ?? file.Resolve(gs.Get("UCR"))) is { } ucr) s.UndercolorRemoval = ucr as Dict;
        s.Width = Math.Max(0, file.Num(gs.Get("LW"), s.Width));
        s.Cap = Math.Clamp((int)file.Num(gs.Get("LC"), s.Cap), 0, 2);
        s.Join = Math.Clamp((int)file.Num(gs.Get("LJ"), s.Join), 0, 2);
        s.Miter = Math.Max(1, file.Num(gs.Get("ML"), s.Miter));
        if (file.Resolve(gs.Get("FL")) is double flatness) s.Flatness = Math.Clamp(flatness, 0, 100);
        if (file.Resolve(gs.Get("SM")) is double smoothness) s.Smoothness = Math.Clamp(smoothness, 0, 1);
        if (file.Resolve(gs.Get("SA")) is bool adjust) s.AdjustStroke = adjust;
        if (file.Array(gs.Get("D")) is [var dash, var offset]) Dash(s, file.Numbers(dash), file.Num(offset));
        if (file.Array(gs.Get("Font")) is [var font, var size] && file.Dictionary(font) is { } d)
        {
            s.Font = Font(d);
            s.FontSetter = null;
            s.Size = file.Num(size);
        }
        s.FillAlpha = Math.Clamp(file.Num(gs.Get("ca"), s.FillAlpha), 0, 1);
        s.StrokeAlpha = Math.Clamp(file.Num(gs.Get("CA"), s.StrokeAlpha), 0, 1);
        if (file.Resolve(gs.Get("AIS")) is bool shape) s.AlphaIsShape = shape;
        // 9.3.8. TK applies to whole text objects. PDF 2.0 explicitly ignores
        // this entry between BT and ET. Other parameters still take effect.
        if (!inText && file.Resolve(gs.Get("TK")) is bool knockout) s.TextKnockout = knockout;
        if (!alphaOnly && file.Resolve(gs.Get("BM")) is { } blend)
        {
            // 11.6.3 still requires recognition in order for a deprecated array.
            var name = blend is object?[] list
                ? list.Select(v => file.Name(v)).FirstOrDefault(n => n == "Compatible" || StandardBlend(n))
                : file.Name(blend);
            s.Blend = name switch
            {
                "ColorDodge" => "color-dodge", "ColorBurn" => "color-burn", "HardLight" => "hard-light", "SoftLight" => "soft-light",
                "Multiply" or "Screen" or "Overlay" or "Darken" or "Lighten" or "Difference" or "Exclusion" or
                "Hue" or "Saturation" or "Color" or "Luminosity" => name.ToLowerInvariant(),
                _ => "normal"
            };
            s.Blend = PlateBlend(s.Blend);
        }
        if (file.Resolve(gs.Get("SMask")) is { } mask) SetSoftMask(s, mask, resources);
        // OP sets both parameters unless a separate non-stroking op is supplied.
        if (file.Resolve(gs.Get("OP")) is bool stroke) s.StrokeOverprint = s.FillOverprint = stroke;
        if (file.Resolve(gs.Get("op")) is bool fill) s.FillOverprint = fill;
        if (file.Resolve(gs.Get("OPM")) is double mode) s.NonzeroOverprint = mode == 1;
        SelectOverprintDevice(s);
    }

    void Form(State s, Dict d, Dict resources, bool appearanceGroup = false, bool maskSource = false,
        string kind = "Form", PaintSelection.Frame? brush = null)
    {
        if (ReferenceView != null && ReferenceView.Forms.TryGetValue(d,out var proxy)) d = proxy;
        if (file.PostScriptObject(d))
        {
            file.Warnings.Add("PostScript XObject omitted");
            return;
        }
        if (glyphDepth != 0 && active.Contains(d))
        {
            if (file.Validating)
                file.ContentViolation(file.Version == "2.0" ? "9.6.4" : "9.6.5", "content.glyph.recursion",
                    "A Type 3 glyph invoked an active form.", d.Number);
            else file.Warnings.Add("Recursive Type 3 form invocation omitted");
            return;
        }
        if (file.Validating && active.Contains(d))
        {
            file.ContentViolation(kind=="Pattern" ? "8.7.3.1" : "8.10.2", "content.form.recursion",
                "A graphics program cannot invoke an active form or tiling pattern.",d.Number);
            return;
        }
        if (active.Count >= 32 || !active.Add(d)) throw new InvalidDataException("Recursive PDF form or nesting limit.");
        var parent = blending;
        var scope = (ancestors,currentGroup);
        int previousDepth = groupDepth;
        try
        {
            var child = s with { Ctm = s.Ctm.Then(MatrixOf(file.Numbers(d.Get("Matrix")))) };
            var group = file.Dictionary(d.Get("Group"));
            var local = file.ProgramResources(d,page.Resources);
            if (file.Validating && !maskSource) CheckGroup(d, local, false);
            List<VectorMark>? members = null;
            bool isolated = false;
            // 12.5.5. Even an ordinary annotation stream is implicitly a
            // non-isolated, non-knockout transparency group. Its BM belongs
            // to the final composite, not to the individual painting operators.
            if (appearanceGroup || group != null && file.Name(group.Get("S")) == "Transparency")
            {
                isolated = file.Resolve(group?.Get("I")) is true;
                var cs = file.Resolve(group?.Get("CS"));
                if (!maskSource && (isolated && cs != null || GroupTrace != null) &&
                    (!Printing || Device!.EnterGroup()))
                {
                    var effective = SelectGroupSpace(d,local,cs,isolated,appearanceGroup ? "Appearance" : kind);
                    blending = alphaOnly ? null : GroupSpace(effective);
                    if (blending?.Native != null) groupDepth++;
                    InheritGroupColors(child, parent);
                }
                child = child with
                {
                    Output = members = [], InTransparencyGroup = true, FillAlpha = 1, StrokeAlpha = 1, Blend = "normal",
                    Mask = null, MaskTransfer = null, Knockout = file.Resolve(group?.Get("K")) is true,
                    SuppressTransfer = s.SuppressTransfer || s.FillAlpha != 1 || s.Mask != null || s.Blend != "normal",
                    Backdrop = isolated ? null : Before(s),
                    Veiled = s.Veiled || s.FillAlpha != 1 || s.Mask != null || s.Blend != "normal" || file.Resolve(group?.Get("K")) is true,
                    Fade = s.Fade * s.FillAlpha
                };
            }
            if (file.Rectangle(d.Get("BBox")) is [var x, var y, var r, var t])
            {
                var clip = new VectorGeometry(Rect(x, y, r - x, t - y), child.Ctm);
                if ((x == r || y == t) && file.Num(d.Get("PatternType")) == 1)
                    clip = clip with { PatternBoundary = (x,y,r-x,t-y) };
                child = Clip(child, [clip]);
                if (Trace != null)
                {
                    var bounds = ContentTrace.Mapped(child.Ctm, (x, y, r, t));
                    child.ClipBox = ContentTrace.Common(child.ClipBox, bounds);
                    child.ClipExact &= ContentTrace.Upright(child.Ctm);
                    child.Cuts = new(Trace.Current!, -1, bounds, ContentTrace.Upright(child.Ctm), child.Cuts);
                }
            }
            Execute(file.Decode(d), child, local, d, kind: maskSource ? "SoftMask" : kind, brush: brush);
            if (members != null && Trace == null)
            {
                if (child.Knockout) members = KnockOut(members);
                members = ConvertMembers(members,blending,parent,child.Ctm,file.Rectangle(d.Get("BBox")),s);
                var layer = new VectorGroup(members, Opacity: s.FillAlpha, Blend: s.Blend, Mask: s.Mask,
                    Luminosity: s.Luminosity, Isolate: isolated)
                {
                    MaskTransfer = s.MaskTransfer, DeviceKnockout = child.Knockout,
                    Backdrop = !isolated && (s.Knockout || s.FillAlpha != 1 || s.Mask != null || s.Blend != "normal")
                        && NeedsBackdrop(members) ? Capture(Before(s)) : null
                };
                Emit(s with { Blend = "normal", Mask = null, Transfer = null }, layer, container: true);
            }
        }
        finally
        {
            (ancestors,currentGroup) = scope;
            blending = parent; groupDepth = previousDepth; active.Remove(d);
        }
    }

    object? Inherited(Dict d, string key) => file.FieldAttribute(d,key);

    string FieldName(Dict d) => file.QualifiedFieldName(d);

    internal static bool StandardBlend(string name) => name is "Normal" or "ColorDodge" or "ColorBurn" or
        "HardLight" or "SoftLight" or "Multiply" or "Screen" or "Overlay" or "Darken" or "Lighten" or
        "Difference" or "Exclusion" or "Hue" or "Saturation" or "Color" or "Luminosity";

    internal static bool KnownAnnotation(string type) => type is "Text" or "Link" or "FreeText" or "Line" or "Square" or
        "Circle" or "Polygon" or "PolyLine" or "Highlight" or "Underline" or "Squiggly" or "StrikeOut" or
        "Stamp" or "Caret" or "Ink" or "Popup" or "FileAttachment" or "Sound" or "Movie" or "Widget" or
        "Screen" or "PrinterMark" or "TrapNet" or "Watermark" or "3D" or "Redact" or "RichMedia" or "Projection";

    Dict? SelectAppearance(Dict? entry, string state, bool button)
    {
        if (entry == null || entry.Stream != null) return entry;
        if (file.Dictionary(entry.Get(state)) is { Stream: not null } selected) return selected;
        if (state.Length == 0 && !button && entry.Count == 1) return file.Dictionary(entry.Values.First());
        return null;
    }

    // Alternate captions and icons are only consulted when no stored
    // appearance could be used. Keep the form dictionary unchanged.
    Dict ButtonState(Dict d, PdfAppearanceMode mode)
    {
        if (mode == PdfAppearanceMode.Normal || file.Dictionary(d.Get("MK")) is not { } characteristics)
            return d;
        var mk = new Dict();
        foreach (var item in characteristics) mk[item.Key] = item.Value;
        if (file.Resolve(characteristics.Get(mode == PdfAppearanceMode.Rollover ? "RC" : "AC")) is { } caption) mk["CA"] = caption;
        if (file.Resolve(characteristics.Get(mode == PdfAppearanceMode.Rollover ? "RI" : "IX")) is { } icon) mk["I"] = icon;
        var local = new Dict();
        foreach (var item in d) local[item.Key] = item.Value;
        local["MK"] = mk;
        return local;
    }

    // ISO 32000-1, 12.5. Appearance streams map the bounding rectangle of the transformed
    // form onto Rect. For widgets, use the stored state, never execute a field action.
    void Annotation(Dict d, State s, int pageNumber, int annotationIndex)
    {
        var type = file.Name(d.Get("Subtype"));
        var comments = PdfFile.IsMarkup(type) && d.Get("IRT") != null ? file.Threads(page.Page) : null;
        if (comments != null) d = comments.GroupAttributes(annotationIndex,d);
        if (type == "Redact") file.Warnings.Add("Pending redaction annotation; underlying content remains present");
        var action = file.Dictionary(d.Get("A"));
        bool hasDestination = file.Resolve(d.Get("Dest")) != null;
        string? target = !hasDestination ? PdfDocument.ActionUri(file, action) : null;
        var view = target == null ? destination(d) : null;
        if (view != null) target = $"#page-{view.Page}";
        if (!hasDestination)
        {
            string kindOfAction = file.Name(action?.Get("S"));
            if (kindOfAction == "SetOCGState") target = $"#pdf-ocg-{pageNumber}-{annotationIndex}";
            else if (kindOfAction is "Hide" or "ResetForm" or "Thread" ||
                kindOfAction is "GoTo" or "GoToDp" or "Named" && action?.Get("Next") != null)
                target = $"#pdf-action-{pageNumber}-{annotationIndex}";
        }

        if (Printing && type == "TrapNet" && Device!.OmitStoredTraps) return;
        bool widget = type == "Widget";
        bool edited = false;
        if (widget && WidgetOverrides != null && WidgetOverrides.TryGetValue(d, out var updated))
        {
            d = updated;
            edited = true;
        }
        var kind = widget ? file.Name(Inherited(d, "FT")) : "";
        var flags = widget ? (int)file.Num(Inherited(d, "Ff")) : 0;
        var field = widget ? FieldName(d) : null;
        bool password = kind == "Tx" && (flags & 8192) != 0;
        var raw = widget ? Inherited(d, "V") : null;
        // Count characters for masking, but never expand a document stream
        // or a compound object supplied as a password.
        if (password && raw is not byte[] && d.WidgetEdit == null) raw = null;
        if (kind == "Tx" && raw is Dict { Stream: not null } stringStream)
            raw = file.Decode(stringStream);
        if (raw == null && !password && kind is "Tx" or "Ch") raw = XfaLookup?.Invoke(field!);
        var value = raw is object?[] values ? string.Join("\n", values.Select(file.Text)) : file.Text(raw);
        annotations.Add(new(type, file.Text(d.Get("Contents")), target, field, widget && !password ? value : null));
        if (comments?.Reply(annotationIndex) == true) return;
        int display = file.DisplayFlags(d, pageNumber, annotationIndex);
        var mode = LayerUsage == "View" ? file.AppearanceModes.GetValueOrDefault((pageNumber, annotationIndex)) : PdfAppearanceMode.Normal;
        var id = new PdfAnnotationRef(pageNumber,annotationIndex);
        bool over = LayerUsage == "View" && file.Hover == id;
        bool pressed = over && file.Pressed == id;
        bool focus = LayerUsage == "View" && file.Focus == id && file.KeyboardFocus;
        var highlight = widget || type == "Link" ? file.Name(d.Get("H"),"I") : "P";
        if (over) mode = pressed && highlight is "P" or "T" ? PdfAppearanceMode.Down : PdfAppearanceMode.Rollover;
        if (!KnownAnnotation(type) || type is "PrinterMark" or "TrapNet" or "Watermark")
            mode = PdfAppearanceMode.Normal;
        // Invisible only suppresses unknown annotation types. Hidden always
        // wins, including during printing. ToggleNoView affects pointer events.
        bool noView = (display & 32) != 0;
        if ((display & 256) != 0 && (mode != PdfAppearanceMode.Normal || focus)) noView = !noView;
        bool suppress = (display & 2) != 0 || (display & 1) != 0 && !KnownAnnotation(type) ||
            (LayerUsage == "Print" ? (display & 4) == 0 : noView);
        // A live view does not select artwork or its children for ordinary print output.
        if (LayerUsage=="Print" && !file.StaticArtworkOutput &&
            (type=="Projection" || file.Name(file.Dictionary(d.Get("ExData"))?.Get("Subtype"))=="Markup3D")) return;
        if (!Visible(d.Get("OC")) || suppress || type == "Popup" ||
            file.Rectangle(d.Get("Rect")) is not [var x, var y, var x2, var y2]) return;
        double w = x2 - x, h = y2 - y;
        if (w == 0 || h == 0) return;
        if (comments?.Group(annotationIndex) != true) CheckNote(d, type, pageNumber, annotationIndex);
        if (!file.Validating && LayerUsage is "View" or "Print" &&
            file.ActiveArtwork.TryGetValue((pageNumber,annotationIndex),out var active) &&
            (LayerUsage=="Print" ? active.StaticOutput : active.Artwork.Presentation.Style=="Embedded"))
        {
            double q=Math.Min(2048/Math.Max(w,h),Math.Max(1,ViewZoom*2));
            ActiveFrame(s,active,Math.Max(1,(int)Math.Ceiling(w*q)),Math.Max(1,(int)Math.Ceiling(h*q)),default);
            return;
        }
        if (type == "Watermark" && file.Dictionary(d.Get("FixedPrint")) is { } fixedPrint)
        {
            s = FixedWatermark(s, fixedPrint, ref x, ref y, ref w, ref h);
            if (!(w > 0 && h > 0 && double.IsFinite(w+h+x+y))) return;
        }
        else s = s with { Ctm = AnnotationTransform(s.Ctm, display, type, x, y+h, LayerUsage == "View" ? ViewZoom : 1) };
        if (!file.Validating && LayerUsage=="View" && type=="RichMedia" &&
            file.RichBackdrop?.Take(pageNumber,annotationIndex,s.Ctm,x,y,x2,y2)==true) return;

        var acro = widget ? file.Dictionary(file.Catalog.Get("AcroForm")) : null;
        var ap = file.Dictionary(d.Get("AP"));
        var normal = file.Dictionary(ap?.Get("N"));
        bool regenerate = !file.IgnoreLegacyFormsAndMedia && file.Resolve(acro?.Get("NeedAppearances")) is true;
        // For check boxes AS takes precedence over a contradictory V even
        // when NeedAppearances is set (12.7.5.2.3, PDF 2.0 errata).
        string key = type == "TrapNet" && Printing && Device!.SelectedTrap != null
            ? Device.SelectedTrap : file.Name(d.Get("AS"));
        if (kind == "Btn" && file.Resolve(d.Get("AS")) is not string)
            key = raw == null && (flags & (1 << 16)) == 0 ? "Off" : value;
        var alternate = mode == PdfAppearanceMode.Normal ? null :
            file.Dictionary(ap?.Get(mode == PdfAppearanceMode.Down ? "D" : "R"));
        var selected = SelectAppearance(alternate, key, kind == "Btn");
        var appearance = selected ?? SelectAppearance(normal, key, kind == "Btn") ?? file.Dictionary(normal?.Get("Off"));
        // Table 167. In PDF 2.0 the Print flag alone cannot cause a
        // synthetic border or icon to be printed without an appearance.
        if (LayerUsage == "Print" && file.Version == "2.0" && !edited && appearance?.Stream == null) return;
        if (Selection != null)
        {
            string suffix = selected == null ? "N" : mode == PdfAppearanceMode.Down ? "D" : "R";
            var states = selected == null ? normal : alternate;
            if (states is { Stream: null } && appearance != null)
            {
                var name = file.Dictionary(states.Get(key)) == appearance ? key :
                    file.Dictionary(states.Get("Off")) == appearance ? "Off" : states.Keys.FirstOrDefault();
                suffix += "/" + name;
            }
            Selection.Appearance = suffix;
        }
        var activeBox = s;
        bool pushButton = kind == "Btn" && (flags & (1 << 16)) != 0;
        var mk = pushButton ? file.Dictionary(d.Get("MK")) : null;
        if (pressed && (widget || type == "Link") && highlight is "P" or "T" &&
            selected?.Stream == null && (appearance?.Stream != null || mk?.Get("AC") == null && mk?.Get("IX") == null))
        {
            double offset = Math.Min(1.5 / ViewZoom, Math.Min(w,h) / 5);
            s = Clip(s, [new(Rect(x,y,w,h), s.Ctm)]) with { Ctm = s.Ctm.Then(Matrix.Translate(offset,-offset)) };
        }
        bool redraw = password || (regenerate || edited) && kind is "Tx" or "Ch";
        var resources = file.Dictionary(acro?.Get("DR")) ?? page.Resources;
        var appearanceState = s;
        // 12.5.5, approved correction #850. A stored appearance already
        // carries its own opacity. CA and ca are for regeneration only.
        if (appearance?.Stream != null && !redraw && d.Get("BM") is { } annotationBlend)
        {
            appearanceState = s with { };
            Extended(appearanceState, new() { ["BM"] = annotationBlend }, resources);
        }
        if (redraw || !PlaceAppearance(appearanceState, appearance, x, y, w, h, resources, annotation: true))
        {
            if (widget)
            {
                if (password) value = new string('*', value.EnumerateRunes().Count());
                else if (d.WidgetEdit?.Formatted is string appearanceText && kind == "Tx") value = appearanceText;
                if (Selection != null)
                {
                    var icon = mode == PdfAppearanceMode.Down ? "IX" : "RI";
                    Selection.Appearance = mode != PdfAppearanceMode.Normal && mk?.Get(icon) != null ? icon : "I";
                }
                if (kind == "Btn" && (flags & (1 << 16)) != 0) d = ButtonState(d, mode);
                Widget(d, acro, s, kind, flags, value, x, y, w, h);
            }
            else if (type == "Movie")
            {
                // 13.4. A stored annotation appearance already took precedence.
                var movie=file.Dictionary(d.Get("Movie"));
                var poster=file.Resolve(movie?.Get("Poster"));
                var image=poster is true ? MoviePoster(movie,pageNumber,annotationIndex) : poster as Dict;
                if (image is { Stream:not null } && file.Name(image.Get("Subtype"))=="Image" &&
                    file.DataAvailable(image) && Visible(image.Get("OC")))
                    Image(s with { Ctm = s.Ctm.Then(Matrix.Translate(x, y)).Then(Matrix.Scale(w, h)) }, image, page.Resources);
                else if (poster is true) file.Warnings.Add("No supported local movie poster.");
            }
            else Markup(d, s, type, x, y, w, h);
        }
        s = activeBox;
        if (pressed && highlight is "I" or "O" || focus)
        {
            // Difference with white inverts the displayed channels without
            // changing the stored AP. Keep keyboard focus distinct from a press.
            var bounds = Rect(x,y,w,h);
            double edge = Math.Min(Math.Min(w,h), Math.Max(1 / ViewZoom, Border(d,0xffffffff)?.Width ?? 0));
            if (pressed && highlight is "I" or "O")
            {
                var invert = s with { Blend = "difference" };
                Emit(invert, highlight == "I" ? new VectorPath(new(bounds,s.Ctm),0xffffffff) :
                    new VectorPath(new(Rect(x+edge/2,y+edge/2,w-edge,h-edge),s.Ctm),null,new(0xffffffff,edge,0,0,10,[],0)));
            }
            if (focus)
            {
                double line = Math.Min(Math.Min(w,h)/2,1.3/ViewZoom);
                Emit(s, new VectorPath(new(Rect(x+line,y+line,w-2*line,h-2*line),s.Ctm),null,
                    new(0xff146ee6,line,0,0,10,[line*3,line*2],0)));
            }
        }
        if (widget ? (flags & 1) != 0 : (display & 64) != 0) target = null;
        if (view != null && target?.StartsWith("#page-",StringComparison.Ordinal) != true) view = null;
        // Keep links above their appearance so that painted paths do not intercept clicks.
        if (target != null)
        {
            if (type == "Link" && LinkQuads(d, x, y, x + w, y + h) is { } quads)
            {
                foreach (var quad in Quads(quads, ordered:true)) Emit(s, new VectorLink(new(quad.Path, s.Ctm), target) { View = view });
            }
            else Emit(s, new VectorLink(new(Rect(x, y, w, h), s.Ctm), target) { View = view });
        }
    }

    bool PlaceAppearance(State s, Dict? appearance, double x, double y, double w, double h, Dict resources, Dict? fit = null,
        bool annotation = false)
    {
        if (appearance == null || AppearanceMap(appearance,x,y,w,h,fit) is not { } map) return false;
        if (Visible(appearance.Get("OC")))
            Form(s with { Ctm = s.Ctm.Then(map) }, appearance, resources, appearanceGroup: annotation, kind: annotation ? "Appearance" : "Icon");
        return true;
    }

    Matrix? AppearanceMap(Dict appearance, double x, double y, double w, double h, Dict? fit = null)
    {
        if (appearance.Stream == null || file.Rectangle(appearance.Get("BBox")) is not [var l, var b, var r, var t]) return null;
        var m = MatrixOf(file.Numbers(appearance.Get("Matrix")));
        double[] xs = [l * m.A + b * m.C, l * m.A + t * m.C, r * m.A + b * m.C, r * m.A + t * m.C];
        double[] ys = [l * m.B + b * m.D, l * m.B + t * m.D, r * m.B + b * m.D, r * m.B + t * m.D];
        double dx = xs.Max() - xs.Min(), dy = ys.Max() - ys.Min();
        if (dx <= 0 || dy <= 0) return null;
        double sx = w / dx, sy = h / dy;
        if (fit != null)
        {
            // Pushbutton icon characteristics (IF) specify scaling and alignment in the button.
            var when = file.Name(fit.Get("SW"));
            bool proportional=file.Name(fit.Get("S"))!="A";
            if (when=="N" || when=="B" && dx<=w && dy<=h || when=="S" && (dx>w || dy>h)) sx=sy=1;
            if (proportional) sx=sy=Math.Min(sx,sy);
            var align=file.Array(fit.Get("A"));
            double Offset(int axis) => !proportional || align.Length!=2 ? .5 :
                Math.Clamp(file.Num(align[axis],.5),0,1);
            x+=(w-sx*dx)*Offset(0);
            y+=(h-sy*dy)*Offset(1);
        }
        return Matrix.Translate(x, y).Then(Matrix.Scale(sx, sy)).Then(Matrix.Translate(-xs.Min() - m.E, -ys.Min() - m.F));
    }
}
