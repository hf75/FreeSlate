namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // A descendant can be valid in a Type 0 font and still be invalid
    // as a separate resource. Check the use independently of the cache
    // of validated font definitions.
    internal void CheckSelectableFont(Dict font)
    {
        if (Name(font.Get("Subtype")) is "CIDFontType0" or "CIDFontType2")
            ContentViolation("9.5","font.directCid",
                "A CIDFont is a Type 0 descendant and cannot be selected as a font.",font.Number);
    }

    internal bool ValidSimpleWidths(object? first, object? last, object? widths) =>
        IntegerValue(first) && IntegerValue(last) && (double)last! <= 255 && (double)first! <= (double)last! &&
        widths is object?[] items && items.Length == (int)(double)last! - (int)(double)first! + 1 &&
        items.All(x => Resolve(x) is double);

    // Check dictionary structure independently of local font substitution.
    // CID ranges are checked in their compact form, without expanding a range
    // or loading a font program just to validate the number of metrics.
    sealed partial class FontChecks(PdfFile file, CancellationToken token)
    {
        readonly HashSet<Dict> fonts = [], descriptors = [];
        int remaining = 2_000_000, type1Work = 64_000_000;
        readonly HashSet<Dict> checkedPrograms = [];

        void Charge(int count = 1)
        {
            token.ThrowIfCancellationRequested();
            if ((remaining -= count) < 0) throw new InvalidDataException("PDF font dictionary validation limit.");
        }

        object? Get(Dict d, string key) => file.Resolve(d.Get(key));
        void Error(Dict d, string clause, string key, string reason) =>
            file.ContentViolation(clause, "font." + key, reason, d.Number);

        bool Numbers(object? value, int count) =>
            value is object?[] items && items.Length == count && items.All(x => file.Resolve(x) is double);

        public void Check(Dict font)
        {
            if (!fonts.Add(font)) return;
            Charge();
            var subtype = Get(font, "Subtype");
            if (font.Stream != null || Get(font, "Type") is not "Font" ||
                subtype is not ("Type0" or "Type1" or "MMType1" or "TrueType" or "Type3" or "CIDFontType0" or "CIDFontType2"))
                Error(font, "9.5", "definition", "Expected a Font dictionary and a recognised Subtype.");
            if (Get(font,"Encoding") is Dict { Stream: not null } || Get(font,"ToUnicode") is Dict { Stream: not null })
                file.mappingsToCheck.Add(font);
            if (Get(font, "ToUnicode") is { } map && map is not Dict { Stream: not null })
                Error(font, "9.10.3", "unicode", "ToUnicode requires a CMap stream.");
            if (file.Version=="2.0" && Get(font,"ToUnicode") is Dict { Stream:not null } unicode)
                CheckUnicodeMaps(unicode);
            if (Get(font, "FontDescriptor") is { } raw)
            {
                if (raw is Dict { Stream: null } descriptor) Descriptor(descriptor,subtype is "Type3");
                else Error(font, "9.8.1", "descriptor", "FontDescriptor must be a dictionary.");
            }
            if (subtype is string kind) Entries(font,kind);
            if (subtype is "Type0")
            {
                if (Get(font, "DescendantFonts") is not object?[] children || children.Length != 1 ||
                    file.Resolve(children[0]) is not Dict { Stream: null } child ||
                    Get(child, "Subtype") is not ("CIDFontType0" or "CIDFontType2"))
                    Error(font, "9.7.6.1", "descendant", "A Type 0 font requires exactly one CIDFont descendant.");
                else { Check(child); Composite(font, child); }
                if (Get(font, "Encoding") is not (string or Dict { Stream: not null }))
                    Error(font, "9.7.6.1", "cmap", "Expected a predefined CMap name or an encoding stream.");
            }
            else if (subtype is "CIDFontType0" or "CIDFontType2")
            {
                CheckCid(font, subtype is "CIDFontType2");
                if (Get(font, "DW") is { } dw && (dw is not double || file.Version!="2.0" && !file.IsInteger(dw)) ||
                    Get(font, "DW2") is { } vertical && !Numbers(vertical, 2))
                    Error(font, "9.7.4.3", "defaults", "DW requires an integer in PDF 1.x or a number in PDF 2.0. DW2 requires a pair of numbers.");
                foreach (string key in new[] { "W", "W2" })
                    if (Get(font, key) is { } value && !Metrics(font, value, key == "W" ? 1 : 3))
                        Error(font, "9.7.4.3", "metrics", $"Invalid CID or metric tuple in {key}.");
                if (subtype is "CIDFontType2" && Get(font, "CIDToGIDMap") is not (null or "Identity" or Dict { Stream: not null }))
                    Error(font, "9.7.4.2", "gid", "CIDToGIDMap requires Identity or a stream.");
            }
            else if (subtype is "Type1" or "MMType1" or "TrueType" or "Type3")
            {
                if (subtype is "MMType1" && Get(font, "BaseFont") is string name && name.Contains(' '))
                    Error(font, "9.6.2.3", "instanceName", "Use an underscore for every space in a multiple master instance name.");
                object? first = Get(font, "FirstChar"), last = Get(font, "LastChar"), widths = Get(font, "Widths");
                if (subtype is "Type3" || first != null || last != null || widths != null)
                {
                    if (!file.ValidSimpleWidths(first, last, widths))
                        Error(font, subtype is "Type3" ? GlyphClause : "9.6.2.1", "widths",
                            "Expected ordered byte codes FirstChar and LastChar and one numeric width per code.");
                }
                if (subtype is "Type3" && (!Numbers(Get(font, "FontMatrix"), 6) ||
                    !Numbers(Get(font, "FontBBox"), 4) || Get(font, "CharProcs") is not Dict { Stream: null }))
                    Error(font, GlyphClause, "type3", "A Type 3 font requires FontMatrix, FontBBox and CharProcs.");
                else if (subtype is "Type3") Glyphs(font, (int)file.Num(first), widths as object?[]);
            }
        }

        bool Metrics(Dict font, object value, int stride)
        {
            if (value is not object?[] items) return false;
            Charge(items.Length);
            List<(int Start,int Last)>? declared = file.Version=="2.0" ? [] : null;
            for (int i = 0; i < items.Length;)
            {
                var start = file.Resolve(items[i++]);
                if (!file.IntegerValue(start) || (double)start! > 65535 || i == items.Length) return false;
                var next = file.Resolve(items[i++]);
                if (next is object?[] run)
                {
                    Charge(run.Length);
                    if (run.Length == 0 || run.Length % stride != 0 || (double)start! + run.Length / stride > 65536 ||
                        run.Any(v => file.Resolve(v) is not double)) return false;
                    declared?.Add(((int)(double)start!,(int)(double)start!+run.Length/stride-1));
                }
                else
                {
                    if (!file.IntegerValue(next) || (double)next! < (double)start! || (double)next! > 65535 ||
                        items.Length - i < stride) return false;
                    for (int j = 0; j < stride; j++)
                        if (file.Resolve(items[i++]) is not double) return false;
                    declared?.Add(((int)(double)start!,(int)(double)next!));
                }
            }
            // Check overlapping ranges without expanding them. A short
            // input can assign 65,536 values many times over.
            if (declared is { Count:>1 })
            {
                declared.Sort();
                for (int j=1; j<declared.Count; j++)
                    if (declared[j].Start<=declared[j-1].Last)
                    {
                        file.Diagnostics?.Advise("RepeatedCidMetric","Avoid repeating a CID in one metrics array. The first entry is used.",font.Number,"9.7.4.3");
                        break;
                    }
            }
            return true;
        }

        void TypeOne(Dict stream,byte[] data)
        {
            if (type1Work < 0) return; // the limit has already been reported
            var lengths = new[] { Get(stream, "Length1"), Get(stream, "Length2"), Get(stream, "Length3") };
            if (!lengths.All(x => file.IntegerValue(x)) || lengths.Sum(x => (double)x!) != data.Length ||
                file.Num(lengths[0]) == 0 || file.Num(lengths[1]) == 0)
                Error(stream, FontFileClause, "type1Lengths", "Expected Type 1 clear, encrypted and trailer lengths covering the decoded stream.");
            try
            {
                var decoder = new PdfType1(data, (int)file.Num(lengths[0]), (int)file.Num(lengths[1]));
                if (decoder.MultipleMaster)
                    Error(stream, "9.6.2.3", "masterProgram", "An embedded multiple master instance requires a static Type 1 snapshot.");
                if (!decoder.FixedTrailer)
                    Error(stream,FontFileClause,"type1Trailer","The Type 1 fixed portion requires 512 ASCII zeros followed by cleartomark.");
                if (decoder.AsciiEncrypted)
                    Error(stream,FontFileClause,"type1Binary","Use binary eexec data inside a PDF FontFile.");
                var metrics = new Dictionary<string,double>(StringComparer.Ordinal);
                if (decoder.Check(ref type1Work, token, metrics) is { } bad)
                    Error(stream, FontFileClause, "charString", $"Invalid Type 1 CharString for glyph {bad}.");
                else
                {
                    if (!metrics.ContainsKey(".notdef"))
                        Error(stream,FontFileClause,"notdef","The Type 1 program must define .notdef.");
                    if ((glyphBudget -= metrics.Count) < 0) throw new InvalidDataException("Embedded glyph budget limit.");
                    programs[stream] = new("FontFile",data.Length,Names:decoder.EncodingNames,
                        TypeOne:metrics,PostScriptName:decoder.PostScriptName);
                }
            }
            catch (Exception ex) when (ex is ArgumentException or IndexOutOfRangeException or OverflowException or
                FormatException || ex is InvalidDataException && !ex.Message.Contains("limit", StringComparison.OrdinalIgnoreCase))
            {
                Error(stream, FontFileClause, "type1Program", "Cannot read the Type 1 font dictionary or CharStrings.");
            }
        }

        void Descriptor(Dict descriptor,bool typeThree=false)
        {
            if (!descriptors.Add(descriptor)) return;
            Charge();
            Common(descriptor,typeThree);
            int programs = 0;
            foreach (string key in new[] { "FontFile", "FontFile2", "FontFile3" })
            {
                if (Get(descriptor, key) is not { } entry) continue;
                programs++;
                if (entry is not Dict { Stream: not null })
                    Error(descriptor, "9.9", "program", $"{key} requires a font program stream.");
                else Inspect((Dict)entry,key);
            }
            if (programs > 1)
                Error(descriptor, "9.8.1", "programs", "A descriptor can reference at most one embedded font program.");
        }
    }
}
