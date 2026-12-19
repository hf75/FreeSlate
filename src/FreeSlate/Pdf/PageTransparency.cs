using FreeSlate.Pdf;

namespace FreeSlate
{
    public sealed partial class PdfDocument
    {
        /// <summary>Inspect the stored page programs using the ISO 32000-2 Annex Q
        /// method, including all annotation appearances and Type 3 glyph procedures.
        /// This is independent of the current optional content configuration.</summary>
        public bool PageUsesTransparency(int number, CancellationToken cancellationToken = default)
        {
            cancellationToken.ThrowIfCancellationRequested();
            return new Interpreter(file, fonts, hidden, Page(number), _ => null).UsesTransparency(cancellationToken);
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class Interpreter
    {
        record struct TransparencyState
        {
            public bool FillAlpha, StrokeAlpha, Mask, Blend;
            public Dict? Font, FillPattern, StrokePattern;
            public readonly bool Transparent => FillAlpha || StrokeAlpha || Mask || Blend;
        }

        // Test a graphics state at the point where it is used. Scanning resource
        // dictionaries would incorrectly count unused and superseded settings.
        internal bool UsesTransparency(CancellationToken cancellation)
        {
            int remaining = 2_000_000;
            long bytes = PdfFile.Limit;
            var programs = new HashSet<(Dict Stream, Dict Resources, TransparencyState State)>();
            var type3 = new HashSet<(Dict Font, Dict Resources, TransparencyState State)>();
            void Charge(int depth)
            {
                cancellation.ThrowIfCancellationRequested();
                if (depth > 64 || --remaining < 0)
                    throw new InvalidDataException("PDF transparency inspection limit.");
            }
            TransparencyState Apply(TransparencyState state, Dict settings)
            {
                if (file.Resolve(settings.Get("ca")) is double fill) state.FillAlpha = fill < 1;
                if (file.Resolve(settings.Get("CA")) is double stroke) state.StrokeAlpha = stroke < 1;
                if (file.Resolve(settings.Get("SMask")) is { } mask) state.Mask = mask is Dict;
                if (file.Resolve(settings.Get("BM")) is { } mode) state.Blend = mode is not "Normal";
                if (file.Array(settings.Get("Font")) is [var face, _]) state.Font = file.Dictionary(face);
                return state;
            }
            bool Form(Dict obj, Dict resources, TransparencyState state, int depth, bool glyph = false)
            {
                Charge(depth);
                if (file.Name(file.Dictionary(obj.Get("Group"))?.Get("S")) == "Transparency") return true;
                var local = file.ProgramResources(obj,page.Resources,glyph,glyph ? resources : null);
                if (!programs.Add((obj, local, state)) || file.PostScriptObject(obj)) return false;
                if (obj.Stream == null) throw new InvalidDataException("Expected a PDF graphics stream.");
                return Walk(file.Decode(obj), local, state, depth + 1);
            }
            bool Pattern(Dict? pattern, Dict resources, TransparencyState state, int depth)
            {
                if (pattern == null) return false;
                if (file.Num(pattern.Get("PatternType")) == 2)
                    return file.Dictionary(pattern.Get("ExtGState")) is { } gs && Apply(state, gs).Transparent;
                state.FillPattern = state.StrokePattern = null;
                return Form(pattern, resources, state, depth + 1);
            }
            bool Text(TransparencyState state, Dict resources, int depth)
            {
                if (state.Font is not { } font || file.Name(font.Get("Subtype")) != "Type3") return false;
                var local = file.Dictionary(font.Get("Resources")) ?? page.Resources;
                if (!type3.Add((font, local, state))) return false;
                // Q.5 examines all procedures of a used Type 3 font, even those
                // for character codes absent from the current string.
                if (file.Dictionary(font.Get("CharProcs")) is not { } glyphs)
                    throw new InvalidDataException("Missing Type 3 CharProcs.");
                foreach (var raw in glyphs.Values)
                {
                    Charge(depth);
                    if (file.Dictionary(raw) is { } glyph && Form(glyph, local, state, depth + 1, glyph:true)) return true;
                }
                return false;
            }
            bool Image(Dict image) => file.Dictionary(image.Get("SMask"))?.Stream != null ||
                file.Num(image.Get("SMaskInData")) > 0;
            bool Walk(byte[] data, Dict resources, TransparencyState state, int depth)
            {
                Charge(depth);
                if ((bytes -= data.Length) < 0) throw new InvalidDataException("PDF transparency program size limit.");
                var stack = new Stack<TransparencyState>();
                var lex = file.Lex(data);
                var args = new List<object?>();
                Dict? Lookup(string category, object? operand) =>
                    operand is string name ? Resource(resources, category, name) as Dict : null;
                bool Paint() => state.Transparent || Pattern(state.FillPattern, resources, state, depth) ||
                    Pattern(state.StrokePattern, resources, state, depth);
                while (true)
                {
                    lex.Skip();
                    if (lex.Peek < 0) break;
                    Charge(depth);
                    var item = lex.Read(false);
                    if (item is not Keyword keyword)
                    {
                        if (args.Count >= 65536) throw lex.Error("PDF transparency operand limit.");
                        args.Add(item);
                        continue;
                    }
                    switch (keyword.Value)
                    {
                        case "q":
                            if (stack.Count >= 1024) throw lex.Error("PDF transparency stack limit.");
                            stack.Push(state);
                            break;
                        case "Q":
                            if (!stack.TryPop(out state)) throw lex.Error("Unmatched graphics restore.");
                            break;
                        case "gs":
                            state = Apply(state, Lookup("ExtGState", args.FirstOrDefault()) ??
                                throw lex.Error("Missing graphics state."));
                            break;
                        case "Tf": state.Font = Lookup("Font", args.FirstOrDefault()); break;
                        case "scn": state.FillPattern = Lookup("Pattern", args.LastOrDefault()); break;
                        case "SCN": state.StrokePattern = Lookup("Pattern", args.LastOrDefault()); break;
                        case "cs" or "sc" or "g" or "rg" or "k": state.FillPattern = null; break;
                        case "CS" or "SC" or "G" or "RG" or "K": state.StrokePattern = null; break;
                        case "Tj" or "TJ" or "'" or "\"":
                            if (Paint() || Text(state, resources, depth)) return true;
                            break;
                        case "Do":
                            if (Paint()) return true;
                            var obj = Lookup("XObject", args.FirstOrDefault()) ?? throw lex.Error("Missing XObject.");
                            if (file.Name(obj.Get("Subtype")) == "Image" ? Image(obj) : Form(obj, resources, state, depth + 1))
                                return true;
                            break;
                        case "BI":
                            if (Paint() || Image(Inline(lex, resources))) return true;
                            break;
                        case "S" or "s" or "f" or "F" or "f*" or "B" or "B*" or "b" or "b*" or "sh":
                            if (Paint()) return true;
                            break;
                    }
                    args.Clear();
                }
                return false;
            }

            if (PageProgram().Program is { } program && Walk(program, page.Resources, default, 0)) return true;
            foreach (var raw in file.Array(page.Page.Get("Annots")))
            {
                Charge(0);
                if (file.Dictionary(raw) is not { } annotation) continue;
                // PDF 2.0 EC3 #51. An annotation blend mode is outside the
                // appearance's graphics state and also applies without an AP.
                if (file.Version == "2.0" && file.Resolve(annotation.Get("BM")) is not (null or "Normal"))
                    return true;
                if (file.Dictionary(annotation.Get("AP")) is not { } appearance) continue;
                foreach (string key in new[] { "N", "R", "D" })
                {
                    if (file.Dictionary(appearance.Get(key)) is not { } entry) continue;
                    if (entry.Stream != null)
                    {
                        if (Form(entry, page.Resources, default, 0)) return true;
                    }
                    else foreach (var child in entry.Values)
                    {
                        Charge(0);
                        if (file.Dictionary(child) is { } form && Form(form, page.Resources, default, 0)) return true;
                    }
                }
            }
            return false;
        }
    }
}
