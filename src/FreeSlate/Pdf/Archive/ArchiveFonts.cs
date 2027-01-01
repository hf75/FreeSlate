using System.Globalization;
using System.Text;
using FreeSlate.Html;
using FreeSlate.Pdf;
using FreeSlate.Text;

namespace FreeSlate.Pdf
{
    sealed partial class PdfFont
    {
        /// <summary>The font that the last letter was taken from, and its number in a composite font.</summary>
        internal (FontData? Face,int Cid) Drawn { get; private set; }

        /// <summary>Whether its letters come from the program that the document has for it.</summary>
        internal bool Embedded => embedded;
        internal bool IsComposite => composite;
        internal bool IsTrueType => embedded && type1 == null && cff == null;
        internal bool IsType1 => type1 != null;
        internal byte[]? GlyphMap => gidMap;
        internal int GlyphCount => glyphCount;
        internal IReadOnlyList<(int Size,int First,int Last)> CodeSpaces => ranges;
        /// <summary>The collection of characters that the map from its codes is made for.</summary>
        internal string? Collection => predefined?.Ordering;
        /// <summary>What the document says its codes stand for.</summary>
        internal IReadOnlyDictionary<(int Length,int Code),string> Said => unicode;

        /// <summary>How wide a letter is in the program of the font, in thousandths of an em.</summary>
        internal double? ProgramWidth(uint glyph) => !embedded ? null : type1 != null ? type1.Draw(glyph).Width : face!.GlyphAdvance(glyph)*1000d/face.UnitsPerEm;

        /// <summary>The platforms and encodings of the tables that lead from characters to glyphs.</summary>
        internal IEnumerable<(int Platform,int Encoding)> Tables()
        {
            if (face?.Table("cmap") is not { Length:>=4 } maps) yield break;
            for (int i = 0, count = PdfSfnt.U16(maps,2); i < count && 12+8*i <= maps.Length; i++) yield return (PdfSfnt.U16(maps,4+8*i),PdfSfnt.U16(maps,6+8*i));
        }
    }
}

namespace FreeSlate
{
    public sealed partial class PdfDocument
    {
        /// <summary>6.2.11 of ISO 19005-2. Every font comes with a program that fits what the document says about it.</summary>
        /// <returns>What can be promised about the letters.</returns>
        internal PdfArchiveLevel BuildArchiveFonts(ObjectPlan plan,ArchiveNotes notes,CancellationToken token)
        {
            var uses = new FontUses(this,token).Run();
            var objects = new PdfFile.PlannedObjects(file,plan);
            var level = PdfArchiveLevel.A;
            foreach (var use in uses)
            {
                token.ThrowIfCancellationRequested();
                using var step = new ArchiveFont(this,objects,use,notes);
                var reached = step.Run();
                if (reached < level) level = reached;
            }
            return level;
        }

        /// <summary>What the programs of a document show with a font.</summary>
        /// <param name="Codes">The codes and how many bytes they have.</param>
        sealed record FontUse(Dict Font,int Page,HashSet<(uint Code,int Length)> Codes)
        {
            /// <summary>Whether anything of it can be seen. Text that was read off a picture stands behind it.</summary>
            internal bool Seen;
        }

        sealed class FontUses(PdfDocument document,CancellationToken token)
        {
            readonly PdfFile file = document.file;
            readonly Dictionary<Dict,FontUse> uses = new(ReferenceEqualityComparer.Instance);
            readonly HashSet<(Dict Program,Dict? Font,int Mode)> seen = [];
            readonly HashSet<(Dict Font,string Bytes)> texts = [];
            Interpreter reader = null!;
            int page;
            long remaining = 200_000_000;

            internal IReadOnlyCollection<FontUse> Run()
            {
                for (page = 1; page <= document.PageCount; page++)
                {
                    token.ThrowIfCancellationRequested();
                    using var part = file.Part();
                    var view = document.Page(page);
                    reader = new(file,document.fonts,document.hidden,view,_ => null) { TraceToken = token };
                    if (reader.PageProgram().Program is { } program) Follow(program,view.Resources,(null,0),0);
                    foreach (var note in file.Array(view.Page.Get("Annots")))
                    {
                        if (file.Dictionary(file.Dictionary(file.Dictionary(note)?.Get("AP"))?.Get("N")) is not { } looks) continue;
                        foreach (var look in looks.Stream != null ? [looks] : looks.Values.Select(file.Dictionary).ToArray()) Drawing(look,view.Resources,(null,0),0);
                    }
                }
                return uses.Values;
            }

            void Drawing(Dict? program,Dict resources,(Dict? Font,int Mode) state,int depth)
            {
                if (program?.Stream == null || depth > 28 || !seen.Add((program,state.Font,state.Mode))) return;
                Follow(file.Decode(program),file.Dictionary(program.Get("Resources")) ?? resources,state,depth);
            }

            void Follow(byte[] program,Dict resources,(Dict? Font,int Mode) state,int depth)
            {
                var states = new Stack<(Dict?,int)>();
                Dict? Named(string category,object? name) => name is string key ? file.Dictionary(file.Dictionary(resources.Get(category))?.Get(key)) : null;
                if ((remaining -= program.Length) < 0) throw new InvalidDataException("PDF content limit.");
                foreach (var op in reader.Operations(program,resources,out _,token))
                    switch (op.Name)
                    {
                        case "q" when states.Count < 100_000: states.Push(state); break;
                        case "Q" when states.Count != 0: state = states.Pop(); break;
                        case "Tf" when op.Operands.Length > 1: state.Font = Named("Font",op.Operands[^2]) ?? state.Font; break;
                        case "Tr" when op.Operands is [.., double mode]: state.Mode = (int)mode; break;
                        case "gs" when Named("ExtGState",op.Operands.LastOrDefault()) is { } settings:
                            if (file.Dictionary(file.Array(settings.Get("Font")).FirstOrDefault()) is { } font) state.Font = font;
                            Drawing(file.Dictionary(file.Dictionary(settings.Get("SMask"))?.Get("G")),resources,(null,0),depth+1);
                            break;
                        case "Do": if (Named("XObject",op.Operands.LastOrDefault()) is { } form && file.Name(form.Get("Subtype")) == "Form") Drawing(form,resources,state,depth+1); break;
                        case "scn" or "SCN" when op.Operands.LastOrDefault() is string: Drawing(Named("Pattern",op.Operands[^1]),resources,(null,0),depth+1); break;
                        case "Tj" or "'" or "\"" when op.Operands.LastOrDefault() is byte[] text: Show(text,state,depth); break;
                        case "TJ" when op.Operands.LastOrDefault() is object?[] items:
                            foreach (var item in items)
                                if (item is byte[] part) Show(part,state,depth);
                            break;
                    }
            }

            void Show(byte[] text,(Dict? Font,int Mode) state,int depth)
            {
                if (state.Font is not { } d || text.Length == 0) return;
                if (!uses.TryGetValue(d,out var use)) uses[d] = use = new(d,page,[]);
                bool visible = state.Mode != 3;
                // The same words need not be looked at again.
                if (texts.Count < 1_000_000 && !texts.Add((d,(visible ? "1" : "0")+Encoding.Latin1.GetString(text)))) return;
                use.Seen |= visible;
                if (!document.fonts.TryGetValue(d,out var font)) document.fonts[d] = font = new(file,d);
                for (int at = 0; at < text.Length;)
                {
                    var letter = font.Next(text,ref at);
                    use.Codes.Add((letter.Code,letter.CodeLength));
                    if (font.Type3 != null && letter.Procedure is { } name && file.Dictionary(file.Dictionary(d.Get("CharProcs"))?.Get(name)) is { } drawing)
                        Drawing(drawing,file.Dictionary(d.Get("Resources")) ?? new Dict(),state,depth+1);
                }
            }
        }
    }
}
