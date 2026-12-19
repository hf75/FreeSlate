namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // One CharProc stream may be shared by fonts with different resources,
    // character widths and bounding boxes. A paint from one font does not
    // verify the constraints of the other font.
    readonly List<(Dict Stream, Dict Font, Dict? Local, double[] Box)> glyphDefinitions = [];
    readonly Dictionary<Dict,Dictionary<Dict,int>> glyphContexts = [];
    readonly HashSet<(Dict Stream,Dict Font,Dict Resources)> checkedGlyphs = [];

    // Keep distinct bindings for each face. Page inheritance has already
    // resolved the actual resource dictionary before reaching this point.
    internal void NoteType3Font(PdfType3 face, Dict resources)
    {
        if (diagnostics?.Page is not int number) return;
        if (!glyphContexts.TryGetValue(face.Definition,out var pages))
            glyphContexts.Add(face.Definition,pages=[]);
        if (pages.TryAdd(resources,number) && ++glyphContextCount > 1_000_000)
            throw new InvalidDataException("PDF Type 3 resource binding limit.");
    }

    int glyphContextCount;
    internal void NoteType3Program(PdfType3 face, Dict stream, Dict resources)
    {
        if (checkedGlyphs.Add((stream,face.Definition,resources)) && checkedGlyphs.Count>1_000_000)
            throw new InvalidDataException("PDF Type 3 resource binding limit.");
    }

    sealed partial class FontChecks
    {
        string GlyphClause => file.Version == "2.0" ? "9.6.4" : "9.6.5";

        void Glyphs(Dict font, int first, object?[]? widths)
        {
            var decoder = new PdfType3(file, font);
            var box = decoder.FontBounds;
            if (Get(font, "Resources") is not (null or Dict { Stream: null }))
                Error(font, GlyphClause, "glyphResources", "Expected a Type 3 resource dictionary.");
            if (file.Resolve(file.Dictionary(file.Catalog.Get("MarkInfo"))?.Get("Marked")) is true &&
                Get(font, "FontDescriptor") is not Dict { Stream: null })
                Error(font, GlyphClause, "glyphDescriptor", "A tagged Type 3 font requires a descriptor.");

            var encoding = Get(font, "Encoding");
            var byName = new Dictionary<string, List<int>>(StringComparer.Ordinal);
            void Map(string name, int code)
            {
                if (!byName.TryGetValue(name, out var list)) byName[name] = list = [];
                list.Add(code);
            }
            if (encoding is Dict { Stream: null } map && Get(map, "Differences") is object?[] entries)
            {
                Charge(entries.Length);
                // Differences is complete for Type 3. Check optional keys
                // without letting a base encoding fill unmapped slots.
                if (Get(map,"Type") is not (null or "Encoding") ||
                    Get(map,"BaseEncoding") is not (null or "MacRomanEncoding" or "WinAnsiEncoding" or "MacExpertEncoding"))
                    Error(font,GlyphClause,"glyphEncoding","Invalid Type 3 encoding type or base name.");
                int code = -1;
                bool invalid = false, number = false;
                var assigned = new HashSet<int>();
                foreach (var item in entries)
                {
                    var value = file.Resolve(item);
                    if (file.IntegerValue(value) && value is <= 255.0)
                    {
                        if (number) invalid = true;
                        code = (int)(double)value;
                        number = true;
                    }
                    else if (value is string name && (uint)code <= 255 && assigned.Add(code))
                    {
                        Map(name,code++);
                        number = false;
                    }
                    else invalid = true;
                }
                if (invalid || number)
                    Error(font, GlyphClause, "glyphEncoding", "Expected byte codes and nonoverlapping runs of glyph names.");
            }
            else if (file.Version != "2.0" && encoding is "WinAnsiEncoding" or "MacRomanEncoding" or "MacExpertEncoding")
            {
                // Table 112 still lists the name alternative in 1.7. Table D.1
                // reserves StandardEncoding for the built-in mapping only.
                var names = PdfFontTables.Encoding((string)encoding);
                for (int i = 0; i < names.Length; i++)
                    if (names[i] != ".notdef") Map(names[i],i);
            }
            else Error(font, GlyphClause, "glyphEncoding", "A Type 3 font requires a complete encoding.");

            var streams = new HashSet<Dict>();
            foreach (var (name, value) in (Dict)Get(font,"CharProcs")!)
            {
                Charge();
                if (file.Resolve(value) is not Dict { Stream: not null } stream)
                {
                    Error(font, GlyphClause, "glyphProgram", "A Type 3 CharProcs entry must be a stream.");
                    continue;
                }
                if (streams.Add(stream))
                {
                    if (file.Version=="2.0" && Get(stream,"Resources") is not (null or Dict { Stream:null }))
                        Error(stream, "7.8.3", "glyphResources", "Expected a Type 3 procedure resource dictionary.");
                    file.glyphDefinitions.Add((stream,font,file.LocalProgramResources(stream,true,decoder.Resources),box));
                }
                if (widths == null || !byName.TryGetValue(name, out var codes)) continue;
                var program = decoder.Lookup(name);
                if (program is not { Declared: true }) continue;
                int firstMismatch = -1, count = 0;
                foreach (int code in codes)
                {
                    int index = code - first;
                    // Widths are expressed in glyph space, before applying
                    // FontMatrix. A missing entry cannot be cross-checked.
                    if ((uint)index >= widths.Length || file.Resolve(widths[index]) is not double width) continue;
                    if (Math.Abs(program.Width - width) > 1e-6 * Math.Max(1,Math.Abs(width)))
                    {
                        if (count++ == 0) firstMismatch = code;
                    }
                }
                // Exporters often alias every unused code to the same glyph.
                // Keep one finding per procedure/name instead of exhausting
                // the document's diagnostic budget on these repetitions.
                if (count > 0) Error(stream, GlyphClause, "glyphMetric",
                    $"Type 3 advance for code {firstMismatch} disagrees with Widths ({count} affected codes for this glyph).");
            }
        }
    }
}
