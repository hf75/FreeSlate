namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    // 8.11.4.3 ListMode /VisiblePages. Walk references in the page program,
    // including content currently hidden. Resource dictionaries can be shared
    // by an entire page tree and are not by themselves a list of used groups.
    internal sealed class LayerScan
    {
        public readonly HashSet<Dict> Used = [];
        public PropertyScan? Properties;
        public HashSet<Dict>? CaptureImages;
        public List<MarkedProgram.Entry>? Marks;
        public int Remaining = 2_000_000;
        public long Bytes = PdfFile.Limit;
    }

    internal void FindPageLayers(LayerScan scan)
    {
        // A form can use different resource aliases in different callers.
        var scanProps = scan.Properties;
        var programs = new HashSet<(Dict Stream, Dict Resources, PdfFont? Font)>();
        var memberships = new HashSet<object>(ReferenceEqualityComparer.Instance);
        var images = new HashSet<Dict>();
        void Charge(int depth)
        {
            if (--scan.Remaining < 0 || depth > 64)
                throw new InvalidDataException("PDF layer reference limit.");
        }
        void Membership(object? entry, int depth)
        {
            if (entry == null || scanProps != null) return;
            Stack<object?> pending = new();
            pending.Push(entry);
            while (pending.TryPop(out var raw))
            {
                Charge(depth);
                var value = file.Resolve(raw);
                if (value is not (Dict or object?[]) || !memberships.Add(value)) continue;
                if (value is object?[] items)
                {
                    if (items.Length > scan.Remaining - pending.Count)
                        throw new InvalidDataException("PDF layer reference limit.");
                    foreach (var item in items) pending.Push(item);
                }
                else if (value is Dict d)
                {
                    // ListMode includes every operand, including a branch
                    // that makes no difference to the current visibility.
                    switch (file.Name(d.Get("Type")))
                    {
                        case "OCG": scan.Used.Add(d); break;
                        case "OCMD":
                            pending.Push(d.Get("VE"));
                            pending.Push(d.Get("OCGs"));
                            break;
                    }
                }
            }
        }
        void ImageLayers(Dict image, int depth)
        {
            Charge(depth);
            if (!images.Add(image)) return;
            scan.CaptureImages?.Add(image);
            Membership(image.Get("OC"), depth + 1);
            foreach (var raw in file.Array(image.Get("Alternates")))
            {
                Charge(depth);
                if (file.Dictionary(raw) is not { } alternate) continue;
                Membership(alternate.Get("OC"), depth + 1);
                if (file.Dictionary(alternate.Get("Image")) is { } variant) ImageLayers(variant, depth + 1);
            }
            foreach (string key in new[] { "Mask", "SMask" })
                if (file.Dictionary(image.Get(key)) is { } mask) ImageLayers(mask, depth + 1);
        }
        void FormLayers(Dict d, Dict resources, PdfFont? font, int depth, string kind,
            PdfProgramUse? parent = null, PdfContentPosition? caller = null, int? annotation = null,
            string? appearance = null, int? part = null, int? glyph = null, int mode = 0)
        {
            Charge(depth);
            Membership(d.Get("OC"), depth + 1);
            // PostScript is opaque. Never scan its bytes as a PDF program.
            if (file.PostScriptObject(d)) return;
            if (file.Resolve(d.Get("F")) != null) throw new InvalidDataException("Unavailable external layer program.");
            var local = kind == "Type3" ? file.ProgramResources(d,page.Resources,true,resources)
                : file.ProgramResources(d,page.Resources);
            if (d.Stream == null) return;
            var key = (d, local, font);
            if (!programs.Add(key))
            {
                if (scanProps != null) throw new InvalidDataException("Cyclic marked-content program.");
                return;
            }
            Walk(file.Decode(d), local, font, depth + 1, scanProps?.Program(kind, d.Number, parent,
                caller, annotation, appearance, part, glyph), mode:mode);
            // Layer membership is a set. Position queries need every invocation.
            if (scanProps != null) programs.Remove(key);
        }
        void MaskLayers(Dict? state, Dict resources, PdfFont? font, int depth,
            PdfProgramUse? origin, PdfContentPosition? caller, int mode)
        {
            if (file.Dictionary(state?.Get("SMask")) is { } mask && file.Dictionary(mask.Get("G")) is { } group)
                FormLayers(group, resources, font, depth+1, "SoftMask", origin, caller, mode:mode);
        }
        PdfFont? Type3(Dict? d) => d != null && file.Name(d.Get("Subtype")) == "Type3" ? Font(d) : null;

        void Walk(byte[] content, Dict resources, PdfFont? font, int depth, PdfProgramUse? origin,
            List<(int Start, int? Number)>? spans = null, int mode = 0)
        {
            Charge(depth);
            if ((scan.Bytes -= content.Length) < 0) throw new InvalidDataException("PDF layer program size limit.");
            var trace = scanProps != null && origin != null ? new PropertyScan.Sequence(scanProps, origin, spans) : null;
            var lex = file.Lex(content);
            int first = 0;
            var stack = new Stack<(PdfFont? Font,int Mode)>();
            var marks = scan.Marks==null ? null : new MarkedProgram();
            int compatibility = 0;
            var args = new List<object?>();
            Dict? Lookup(string key, int index = 0) => index >= 0 && index < args.Count && args[index] is string name
                ? Resource(resources, key, name) as Dict : null;
            void Glyphs(object? value, int part = 0)
            {
                if (value is not byte[] data || font?.Type3 is not { } type3) return;
                int at = 0;
                while (at < data.Length)
                {
                    Charge(depth);
                    int offset = at;
                    var glyph = font.Next(data, ref at);
                    if (type3.Lookup(glyph.Procedure) is { } procedure)
                        FormLayers(procedure.Stream, type3.Resources ?? page.Resources, font, depth + 1,
                            "Type3", origin, trace?.Current, part: part, glyph: offset, mode:mode);
                }
            }
            while (true)
            {
                lex.Skip();
                if (lex.Peek < 0) break;
                Charge(depth);
                int at = lex.Position;
                if (args.Count == 0) first = at;
                var token = lex.Read(false);
                if (token is not Keyword keyword)
                {
                    if (args.Count >= 65536) throw lex.Error("PDF layer operand limit.");
                    args.Add(token);
                    continue;
                }
                if (compatibility == 0 && ContentValidation.Signature(keyword.Value) == null)
                    throw lex.Error("Unknown layer operator.");
                if (trace != null)
                {
                    var props = keyword.Value is "BDC" or "DP" && args.Count == 2
                        ? args[1] as Dict ?? Lookup("Properties", 1) : null;
                    trace.Visit(keyword.Value, first, at, lex.Position, args, props);
                    marks?.Visit(keyword.Value,mode,scan.Marks,origin,trace.Current,args.FirstOrDefault() as string);
                }
                switch (keyword.Value)
                {
                    case "BX": compatibility++; break;
                    case "EX":
                        if (--compatibility < 0) throw lex.Error("Unmatched compatibility end.");
                        break;
                    case "BDC" or "DP" when scanProps == null && args.Count == 2 && args[0] is "OC" && args[1] is string:
                        Membership(Lookup("Properties", 1) ??
                            throw lex.Error("Missing layer definition."), depth + 1);
                        break;
                    case "Do":
                        var obj = Lookup("XObject") ?? throw lex.Error("Missing layer XObject.");
                        string type = file.Name(obj.Get("Subtype"));
                        if (type == "Image") ImageLayers(obj, depth + 1);
                        else if (type is "Form" or "PS") FormLayers(obj, resources, font, depth + 1, "Form", origin, trace?.Current, mode:mode);
                        else throw lex.Error("Unknown layer XObject.");
                        break;
                    case "scn" or "SCN" when Lookup("Pattern", args.Count - 1) is { } pattern:
                        FormLayers(pattern, resources, font, depth + 1, "Pattern", origin, trace?.Current, mode:mode);
                        MaskLayers(file.Dictionary(pattern.Get("ExtGState")), resources, font, depth + 1, origin, trace?.Current, mode);
                        break;
                    case "gs" when Lookup("ExtGState") is { } state:
                        if (file.Array(state.Get("Font")) is [var face, _]) font = Type3(file.Dictionary(face));
                        MaskLayers(state, resources, font, depth + 1, origin, trace?.Current, mode);
                        break;
                    case "q":
                        if (stack.Count > 1024) throw lex.Error("PDF layer stack limit.");
                        stack.Push((font,mode));
                        break;
                    case "Q": if (stack.TryPop(out var previous)) (font,mode) = previous; break;
                    case "Tr" when args is [double value] && value is >=0 and <=7: mode=(int)value; break;
                    case "Tf": font = Type3(Lookup("Font")); break;
                    case "Tj" or "'" or "\"": Glyphs(args.LastOrDefault()); break;
                    case "TJ" when args.FirstOrDefault() is object?[] pieces:
                        for (int p = 0; p < pieces.Length; p++) { Charge(depth); Glyphs(pieces[p], p); }
                        break;
                    case "BI":
                        // Use the ordinary image boundary parser. Binary data
                        // can contain convincing-looking operators and names.
                        Inline(lex, resources);
                        break;
                }
                args.Clear();
            }
            if (compatibility != 0) throw lex.Error("Unclosed compatibility section.");
        }

        if (file.Resolve(page.Page.Get("Contents")) is { } content)
        {
            void Check(object? stream)
            {
                Charge(0);
                if (file.Dictionary(stream) is not { Stream: not null } d || file.Resolve(d.Get("F")) != null)
                    throw new InvalidDataException("Unavailable layer content stream.");
            }
            if (content is object?[] items) { foreach (var item in items) Check(item); }
            else Check(content);
        }
        var (program, spans) = PageProgram(locate: scanProps != null);
        if (program != null) Walk(program, page.Resources, null, 0,
            scanProps?.Program("Page", page.Page.Number), spans);
        int annotationIndex = -1;
        foreach (var item in file.Array(page.Page.Get("Annots")))
        {
            annotationIndex++;
            Charge(0);
            if (file.Dictionary(item) is not { } annotation) continue;
            Membership(annotation.Get("OC"), 0);
            // List every referenced appearance, including future pointer
            // and widget states. A group can be useful while switched off.
            var resources = file.Dictionary(file.Dictionary(file.Catalog.Get("AcroForm"))?.Get("DR")) ?? page.Resources;
            if (file.Dictionary(annotation.Get("MK")) is { } mk)
                foreach (string key in new[] { "I", "RI", "IX" })
                    if (file.Dictionary(mk.Get(key)) is { } icon) FormLayers(icon,resources,null,0, "Icon", annotation: annotationIndex, appearance: key);
            if (file.Dictionary(annotation.Get("AP")) is not { } appearance) continue;
            foreach (string key in new[] { "N", "R", "D" })
            {
                if (file.Dictionary(appearance.Get(key)) is not { } state) continue;
                if (state.Stream != null) FormLayers(state, resources, null, 0, "Appearance", annotation: annotationIndex, appearance: key);
                else foreach (var (name, child) in state)
                {
                    Charge(0);
                    if (file.Dictionary(child) is { } form) FormLayers(form, resources, null, 0, "Appearance", annotation: annotationIndex, appearance: key + "/" + name);
                }
            }
        }
    }
}
