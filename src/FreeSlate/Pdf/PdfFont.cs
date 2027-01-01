using System.Text;
using FreeSlate.Fonts;
using FreeSlate.Text;

namespace FreeSlate.Pdf;

/// <summary>ISO 32000, 9.6–9.10. A code can have a drawable glyph and no Unicode equivalent, or vice versa.</summary>
sealed partial class PdfFont : IDisposable
{
    readonly Dictionary<int, double> widths = [];
    readonly Dictionary<int, (double Advance, double X, double Y)> verticalWidths = [];
    readonly Dictionary<int, string> differences = [];
    readonly Dictionary<(int, int), string> unicode = [];
    readonly Dictionary<(int, int), int> cids = [];
    readonly Dictionary<(int, int), int> notdefs = [];
    readonly List<(int Size, int First, int Last)> ranges = [], unicodeRanges = [];
    readonly FontData? face;
    readonly PdfCff? cff;
    readonly PdfType1? type1;
    readonly byte[]? gidMap;
    readonly uint[]? byteGlyphs;
    readonly double missing, defaultY, defaultAdvance;
    readonly bool composite, embedded, symbolic, customMap;
    readonly bool directTrueType;
    readonly Dictionary<int,string>? toldNames;
    readonly bool legacyLatin;
    readonly PdfFile? validating, checkingSimple;
    bool notedMissingWidth;
    readonly Dict? checkedDescendant;
    readonly Dictionary<(FontData Face, int Scalar),uint> verticalGlyphs = [];
    readonly int glyphCount = 65536;
    readonly string encoding;
    readonly string[] names;
    PdfCMap? predefined;
    readonly string[]? collection;
    string[]? unicodeParent;
    Dictionary<uint, int>? reverseGlyphs;
    Dictionary<string, uint>? postNames;
    int mappings;
    bool mapVertical, identity;
    readonly bool sloped;
    public readonly bool Vertical;
    public readonly PdfType3? Type3;
    public readonly string Name;
    internal readonly Dict Definition;
    public readonly PdfFontCharacteristics Characteristics;
    // How far the letters reach above and below the line, in ems. What a font says about itself is often out of proportion.
    internal readonly (double Above,double Below) Reach;

    public PdfFont(PdfFile file, Dict font, bool checkMapsOnly = false, bool glyphsOnly = false, bool progressive = false,
        bool appearanceDefault = false)
    {
        locator = file.LocalFonts;
        Definition = font;
        Name = PdfNameText.Display(file.Name(font.Get("BaseFont")));
        if (Name.Length > 7 && Name[6] == '+' && Name.AsSpan(0,6).IndexOfAnyExceptInRange('A','Z') < 0)
            Name = Name[7..];
        var descendant = file.Dictionary(file.Array(font.Get("DescendantFonts")).FirstOrDefault());
        composite = descendant != null;
        var metrics = descendant ?? font;
        if (file.Validating && !checkMapsOnly && !glyphsOnly && descendant != null)
            (validating,checkedDescendant) = (file,descendant);
        else if (file.Validating && !checkMapsOnly && !glyphsOnly)
            checkingSimple = file;
        var descriptor = file.FontDetails(metrics,out _);
        Characteristics=CharacterProperties.Read(file,descriptor,Name);
        // Some programs forget the flag for it.
        sloped = file.Num(descriptor?.Get("ItalicAngle")) is not 0 and > -60 and < 60 || Name.Contains("Italic",StringComparison.OrdinalIgnoreCase) || Name.Contains("Oblique",StringComparison.OrdinalIgnoreCase);
        double above = file.Num(descriptor?.Get("Ascent"))/1000, below = -Math.Abs(file.Num(descriptor?.Get("Descent")))/1000;
        Reach = (above > 0 ? Math.Clamp(above,.6,1.1) : .8,below < 0 ? Math.Clamp(below,-.35,-.1) : -.2);
        var enc = file.Dictionary(font.Get("Encoding"));
        customMap = composite && enc?.Stream != null;
        encoding = file.Name(font.Get("Encoding"), file.Name(enc?.Get("BaseEncoding")));
        legacyLatin = !composite && file.Version != "2.0" && encoding is "WinAnsiEncoding" or "MacRomanEncoding";
        symbolic = ((int)file.Num(descriptor?.Get("Flags")) & 4) != 0;
        names = PdfFontTables.Encoding(encoding.Length == 0 ? Name + "Encoding" : encoding);
        int code = 0;
        foreach (var item in file.Array(enc?.Get("Differences")))
        {
            var value = file.Resolve(item);
            if (value is double start) code = (int)start;
            else if (value is string name && (uint)code <= 255) differences[code++] = name;
        }
        // Establish the font's code lengths before reading a possibly
        // different ToUnicode codespace. It never segments a show string.
        if (composite) UseMap(encoding, true);
        if (enc?.Stream != null) ReadMap(file, enc, true);
        if (!glyphsOnly)
        {
            if (file.Validating) file.NoteFontMappings(font);
            if (file.Dictionary(font.Get("ToUnicode")) is { Stream: not null } map)
                ReadMap(file, map, false);
            else UseMap(file.Name(font.Get("ToUnicode")), false);
        }
        Vertical = mapVertical;
        if (checkMapsOnly) return;
        var system = file.Dictionary(metrics.Get("CIDSystemInfo"));
        string ordering = predefined?.Ordering ?? (file.Text(system?.Get("Registry")) == "Adobe" ?
            file.Text(system?.Get("Ordering")) : "");
        if (composite && ordering.Length > 0) collection = PdfCMap.Unicode(ordering);
        if (predefined != null && ranges.Count == 0) ranges.AddRange(predefined.CodeSpaces);
        if (identity && ranges.Count == 0) ranges.Add((2, 0, 0xffff));
        if (composite && enc == null && predefined == null && encoding is not ("Identity-H" or "Identity-V"))
            file.Warnings.Add($"Predefined CMap /{encoding} approximated");
        // The CID-to-glyph stream refers to the embedded program only.
        // Do not decode it to select a glyph from a substitute face.
        if (descriptor != null && (descriptor.ContainsKey("FontFile2") || descriptor.ContainsKey("FontFile3")) &&
            file.Dictionary(metrics.Get("CIDToGIDMap")) is { Stream: not null } gids)
            gidMap = file.Decode(gids);
        // An explicitly negative displacement can place a glyph to the
        // left of its predecessor. Only absent metrics need recovery.
        missing = composite ? file.Num(metrics.Get("DW"),1000) :
            file.Num(descriptor?.Get("MissingWidth"),file.Resolve(font.Get("Widths")) is object?[] ? 0 : double.NaN);
        var dw = file.Numbers(metrics.Get("DW2"));
        defaultY = dw.Length == 2 ? dw[0] : 880;
        defaultAdvance = dw.Length == 2 ? dw[1] : -1000;
        int first = (int)file.Num(font.Get("FirstChar"));
        foreach (var width in file.Numbers(font.Get("Widths")))
            if ((uint)first <= 255) widths[first++] = width;
        void Widths(string key, int size)
        {
            int total = 0;
            var w = file.Array(metrics.Get(key));
            for (int i = 0; i + 1 < w.Length;)
            {
                int from = (int)file.Num(w[i++]);
                void Set(int cid, object?[] source, int j)
                {
                    if (++total > 200000) throw new InvalidDataException("CID width expansion limit.");
                    if ((uint)cid > 65535) return;
                    if (size == 1) file.AssignCidMetric(widths,cid,file.Num(source[j]));
                    else file.AssignCidMetric(verticalWidths,cid,(file.Num(source[j]),file.Num(source[j+1]),file.Num(source[j+2])));
                }
                if (file.Resolve(w[i]) is object?[] list)
                {
                    i++;
                    for (int j = 0; j + size <= list.Length; j += size) Set(from++, list, j);
                }
                else
                {
                    int last = (int)file.Num(w[i++]);
                    if (i + size > w.Length || last > 65535 || from < 0 || last < from) break;
                    for (; from <= last; from++) Set(from, w, i);
                    i += size;
                }
            }
        }
        Widths("W", 1);
        Widths("W2", 3);
        if (file.Name(font.Get("Subtype")) == "Type3")
        {
            Type3 = new(file, font);
            HasProgram=true;
            CanCompose=false;
            // The complete Type 3 encoding is supplied by Differences.
            // Undefined codes have no default glyph, even when CharProcs
            // contains a .notdef or a name matching StandardEncoding.
            if (enc != null)
            {
                names = new string[256];
                Array.Fill(names, "");
            }
            return;
        }
        bool preview = progressive && !composite && file.Name(font.Get("Subtype")) is "Type1" or "TrueType" &&
            ((int)file.Num(descriptor?.Get("Flags")) & 32) != 0;
        bool declaredTypeOne = false;
        Dict? SelectedProgram()
        {
            if (descriptor == null) return null;
            foreach (string key in new[] { "FontFile2", "FontFile3", "FontFile" })
            {
                if (descriptor.Get(key) is not { } entry) continue;
                if (preview && !file.InLinearCache(entry)) return null;
                if (file.Dictionary(entry) is not { } stream) continue;
                declaredTypeOne = key == "FontFile";
                return stream;
            }
            return null;
        }
        if (SelectedProgram() is { } program)
        {
            HasProgram=true;
            CanCompose=false;
            try
            {
                byte[] data = file.Decode(program);
                if (data.Length is < 4 or > 64 * 1024 * 1024) throw new InvalidDataException("Embedded font size.");
                bool suppliedSfnt=!declaredTypeOne && (data.AsSpan().StartsWith("OTTO"u8) ||
                    data.AsSpan().StartsWith("true"u8) || PdfSfnt.I32(data,0)==0x10000);
                if (declaredTypeOne || data.AsSpan().StartsWith("%!"u8) || data[0] == 128)
                {
                    type1 = new PdfType1(data, (int)file.Num(program.Get("Length1")), (int)file.Num(program.Get("Length2")));
                    type1.Warning = s => file.Warnings.Add(s);
                    if (encoding.Length == 0) names = type1.EncodingNames;
                }
                else
                {
                    if (data[0] == 1)
                    {
                        cff = new PdfCff(data);
                        data = cff.AsOpenType(data);
                    }
                    else cff = PdfCff.OpenType(data,out data);
                    face = new FontData(data, Name, Name);
                    if (face.UnitsPerEm == 0) throw new InvalidDataException("Zero font units.");
                    if (cff == null && face.Table("maxp") is { Length: >= 6 } maxp)
                        glyphCount = System.Buffers.Binary.BinaryPrimitives.ReadUInt16BigEndian(maxp.AsSpan(4));
                    if (!composite && cff == null)
                    {
                        // 9.6.6.4 (1.7), 9.6.5.4 (2.0). The symbolic path
                        // ignores the whole Encoding entry, including a
                        // conflicting /.notdef in Differences. ToUnicode
                        // still has priority for extraction.
                        directTrueType = symbolic || file.Resolve(font.Get("Encoding")) == null;
                        if (directTrueType)
                        {
                            // 9.10.2. The names still tell the characters.
                            toldNames = differences.Select(d => (d.Key,Text:PdfFontTables.Unicode(d.Value))).Where(d => d.Text.Length != 0).ToDictionary(d => d.Key,d => d.Text);
                            differences.Clear();
                            names = PdfFontTables.Encoding(Name+"Encoding");
                        }
                        else if (enc != null)
                        {
                            // Undefined slots of an encoding dictionary are
                            // filled from StandardEncoding. An explicit
                            // difference, even /.notdef, still wins in NameOf.
                            names = names.Select((n,i) => n == ".notdef" ? PdfFontTables.Standard[i] : n).ToArray();
                        }
                        byteGlyphs = PdfTrueType.ByteGlyphs(face,directTrueType,NameOf);
                    }
                    if (encoding.Length == 0 && cff != null) names = cff.EncodingNames;
                }
                embedded = true;
                CanCompose=suppliedSfnt && face!=null && FontGrant.Read(face.Table("OS/2")) is { Editable:true };
                return;
            }
            catch (Exception e) when (e is ArgumentException or IndexOutOfRangeException or KeyNotFoundException
                or OverflowException or FormatException or InvalidDataException)
            {
                face?.Dispose();
                face = null;
                cff = null;
                file.Warnings.Add($"Damaged embedded font {Name}");
            }
        }
        if (glyphsOnly) return;
        int flags = (int)file.Num(descriptor?.Get("Flags"));
        bool bold = Name.Contains("Bold",StringComparison.OrdinalIgnoreCase) || file.Num(descriptor?.Get("FontWeight")) >= 600;
        bool italic = (flags&64) != 0 || file.Num(descriptor?.Get("ItalicAngle")) != 0 ||
            Name.Contains("Italic",StringComparison.OrdinalIgnoreCase) || Name.Contains("Oblique",StringComparison.OrdinalIgnoreCase);
        string declared = file.Text(descriptor?.Get("FontFamily")).Trim();
        string family = Name.Split('-', ',')[0] switch
        {
            "Helvetica" or "ArialMT" => "Arial",
            "Times" or "TimesNewRomanPS" or "TimesNewRomanPSMT" => "Times New Roman",
            "Courier" or "CourierNewPS" or "CourierNewPSMT" => "Courier New",
            "ZapfDingbats" or "Symbol" => "Segoe UI Symbol", var n => OriginalFamily(n)
        };
        var fallback = family switch { "Times New Roman" => "Liberation Serif", "Courier New" => "Liberation Mono",
            "Segoe UI Symbol" => "DejaVu Sans", _ => "Liberation Sans" };
        string[] regional = ordering switch
        {
            "Japan1" => ["Noto Sans JP", "Yu Gothic", "Meiryo", "Noto Sans CJK JP"],
            "GB1" => ["Noto Sans SC", "Microsoft YaHei", "SimSun", "Noto Sans CJK SC"],
            "CNS1" => ["Noto Sans TC", "Microsoft JhengHei", "MingLiU", "Noto Sans CJK TC"],
            "Korea1" or "KR" => ["Noto Sans KR", "Malgun Gothic", "Noto Sans CJK KR"],
            _ => []
        };
        // An unavailable or synthetic BaseFont often carries its real
        // family and style in the descriptor. Only consult indexed faces,
        // never interpret a document-provided family as a file name.
        string[] compatible = (flags&1) != 0 ? ["Courier New","Liberation Mono"] :
            (flags&2) != 0 ? ["Times New Roman","Liberation Serif"] : [];
        var candidates = new[] { Name, family, declared }.Concat(regional).Concat(compatible)
            .Append(fallback).Append(locator.SystemDefault ?? "");
        var selected = ResolveLocal(Name, candidates, bold, italic);
        face = selected.Data;
        localSymbol = Name == "Symbol" && selected.Face is { } symbol &&
            (symbol.Matches(Name) || MetricTwins.Of(Name).Any(t => symbol.Matches(t.Family)));
        substitution = $"Substituted font {Name} ({selected.Face?.Family ?? "missing"})";
        if (selected.Face is { } local && !composite && !Vertical && !HasProgram &&
            file.Name(font.Get("BaseFont")) == Name && local.Bold == bold && local.Italic == italic &&
            (descriptor == null || !descriptor.Keys.Any(k => k is "FontFile" or "FontFile2" or "FontFile3")))
        {
            bool familyMatch = local.Matches(family) || MetricTwins.Of(family).Any(t => local.Matches(t.Family));
            bool standard = (appearanceDefault || file.Name(font.Get("Subtype")) == "Type1") &&
                StandardFontMetrics.For(Name) != null &&
                (localSymbol || familyMatch || local.Matches(Name) || selected.Source == "LocalName");
            // In PDF 2.0 omission remains a file error even when the reader
            // can independently check its fallback against the standard metrics.
            bool useStandard = standard && !font.ContainsKey("Widths") && !font.ContainsKey("FirstChar") &&
                !font.ContainsKey("LastChar") && !font.ContainsKey("FontDescriptor");
            bool declaredMetrics = widths.Count != 0 && descriptor != null &&
                file.ValidSimpleWidths(file.Resolve(font.Get("FirstChar")), file.Resolve(font.Get("LastChar")),
                    file.Resolve(font.Get("Widths")));
            if (standard && (useStandard || declaredMetrics)) standardModel = Name;
            else if (familyMatch && declaredMetrics && file.Name(font.Get("Subtype")) is "TrueType" or "Type1")
                standardModel = StandardGlyphFit.Equivalent(Name);
            if (checkingSimple?.Diagnostics is { } checks && checks.LocalFonts.Count < 4096 &&
                (useStandard || declaredMetrics &&
                 (standardModel != null || selected.Source == "LocalName" ||
                  Name.Split(',') is [var original, "Bold" or "Italic" or "BoldItalic"] && local.Matches(OriginalFamily(original)))))
            {
                string reference = appearanceDefault ? "Appearance" : !useStandard ? "Declared" :
                    file.Version == "2.0" ? "StandardRecovery" : "Standard";
                localCheck = new(Name, local.Family, selected.Source)
                {
                    Reference = reference, ObjectNumber = font.Number, StandardFace = standardModel
                };
                checks.LocalFonts.Add(localCheck);
                checks.Advise("LocalFontMetrics", "Local glyphs and advances are checked on use. Outlines may differ.",
                    font.Number, "9.6");
                if (reference == "StandardRecovery")
                    checks.Advise("StandardFontRecovery", "Used standard metrics for display despite missing required font entries.",
                        font.Number,"9.6.2.1");
                return;
            }
        }
        file.Warnings.Add(substitution);
    }

    readonly Dictionary<string,FontData?> alternatives = [];
    readonly Dictionary<int,FontData?> alternativeScalars = [];

    FontData? ReplacementFamily(string family)
    {
        if (face?.Family == family) return face;
        if (alternatives.TryGetValue(family,out var saved)) return saved;
        return alternatives[family] = ResolveLocal(null, [family], false, false).Data;
    }

    FontData? SubstituteGlyph(int scalar)
    {
        if (alternativeScalars.TryGetValue(scalar,out var saved)) return saved;
        if (alternativeScalars.Count >= 65536 || scalar < 32) return null;
        string[] families = ["Segoe UI Symbol","Noto Sans Symbols 2","DejaVu Sans","Arial","Noto Sans",
            "Segoe UI Emoji","Apple Symbols","Arial Unicode MS","Noto Sans CJK SC","Noto Sans SC","Microsoft YaHei",
            "Yu Gothic","Malgun Gothic","Noto Sans JP","Noto Sans KR","Noto Sans Arabic"];
        foreach (var family in families)
        {
            if (family == face?.Family) continue;
            var candidate = ReplacementFamily(family);
            if (candidate != null && candidate.HasGlyph(scalar))
                return alternativeScalars[scalar] = candidate;
        }
        return alternativeScalars[scalar] = null;
    }

    void UseMap(string name, bool cid)
    {
        if (name.Length == 0) return;
        if (cid)
        {
            mapVertical = name == "V" || name.EndsWith("-V", StringComparison.Ordinal);
            identity = name is "Identity-H" or "Identity-V";
            predefined = identity ? null : PdfCMap.Find(name);
            if (ranges.Count == 0)
            {
                if (identity) ranges.Add((2,0,65535));
                else if (predefined != null) ranges.AddRange(predefined.CodeSpaces);
            }
        }
        else if (name.Length > 11 && name.StartsWith("Adobe-", StringComparison.Ordinal) && name.EndsWith("-UCS2", StringComparison.Ordinal))
            unicodeParent = PdfCMap.Unicode(name[6..^5]);
    }

    void ReadMap(PdfFile file, Dict map, bool cid)
    {
        var seen = new HashSet<Dict>();
        var levels = new Stack<(Dict Entry,object? Base)>();
        while (true)
        {
            if (!seen.Add(map))
            {
                file.ContentViolation(cid ? "9.7.5" : "9.10.3","font.cmapCycle","Circular UseCMap reference.",map.Number);
                break;
            }
            if (seen.Count>65536) throw new InvalidDataException("CMap inheritance limit.");
            var inherited=file.Resolve(map.Get("UseCMap"));
            levels.Push((map,inherited));
            if (inherited is not Dict { Stream: not null } parent) break;
            map=parent;
        }
        // Process ancestors before descendants. Share the token budget
        // over the whole chain, including a partial chain after a cycle.
        int tokens=0;
        string? programName=null;
        while (levels.TryPop(out var level))
            ReadMapLevel(file,level.Entry,cid,level.Base,ref tokens,ref programName);
    }

    void ReadMapLevel(PdfFile file, Dict map, bool cid, object? inherited,ref int tokens,ref string? programName)
    {
        // Keep tolerant rendering separate from ISO file diagnostics. In
        // particular a broken mapping must not change the PDF text advance.
        void Error(string code, string reason) =>
            file.ContentViolation(cid ? "9.7.5" : "9.10.3", code, reason, map.Number);
        if (inherited is string baseName) UseMap(baseName, cid);
        else if (inherited is not (null or Dict { Stream: not null }))
            Error("font.cmapBase", "UseCMap must be a name or stream.");
        bool usesParent = inherited != null;
        bool table125a = file.Validating && !cid && file.Version=="2.0";
        bool declarations = file.Validating && (cid || table125a);
        string? parentProgram=programName;
        programName=null;
        BaseMappings? original = usesParent && declarations ? new(this) : null;
        var spaces = cid ? ranges : unicodeRanges;
        if (!cid && inherited is string && unicodeParent == null)
            Error("font.unicodeBase","The base name must identify a known Unicode mapping.");
        if (!cid && unicodeParent != null && spaces.Count == 0) spaces.Add((2,0,65535));
        var declared = declarations ? file.Dictionary(map.Get("CIDSystemInfo")) : null;
        int systemKeys=0;
        bool named=false,vertical=false;
        string? expectedName=declarations ? file.Resolve(map.Get("CMapName")) as string : null;
        void SystemEntry(string key, object? actual)
        {
            if (declared == null) return;
            systemKeys |= key switch { "Registry"=>1,"Ordering"=>2,_=>4 };
            var expected = file.Resolve(declared.Get(key));
            if (key=="Supplement" && !file.IntegerValue(actual))
                Error("font.cmapSystem","A CMap Supplement must be a nonnegative integer.");
            bool equal = expected is byte[] value && actual is byte[] bytes ?
                bytes.AsSpan().SequenceEqual(value) : Equals(expected,actual);
            if (!equal) Error("font.cmapSystem", $"CMap {key} differs from its stream dictionary.");
        }
        var mode = cid || table125a ? file.Resolve(map.Get("WMode")) : null;
        if (cid && mode != null) mapVertical = mode is 1.0;
        if (file.Validating && cid)
        {
            if (mode is not (null or 0.0 or 1.0)) Error("font.cmapMode", "WMode must be 0 or 1.");
            if (map.ContainsKey("Type") && file.Name(map.Get("Type")) != "CMap")
                Error("font.cmapType", "Expected CMap as stream type.");
        }
        static int Value(byte[] b)
        {
            int v = 0;
            foreach (byte x in b) v = (v << 8) | x;
            return v;
        }
        var lex = file.Lex(file.Decode(map));
        int count = 0;
        bool mapped = false, used = false, begun = false, ended = false;
        bool compared = false, spaceBlock = false;
        string? name = null;
        string? endBlock = null;
        object? previous = null;
        while (true)
        {
            lex.Skip();
            if (lex.Peek < 0) break;
            if (++tokens > 2_000_000) throw new InvalidDataException("CMap operator limit.");
            var token = lex.Read(false);
            var prior = previous;
            previous = token;
            if (endBlock != null)
            {
                bool matches=token is Keyword end && end.Value==endBlock;
                if (!matches)
                    Error("font.cmapBlock", $"Expected {endBlock} after the declared mapping entries.");
                endBlock = null;
                if (matches) continue;
            }
            if (token is Keyword word)
            {
                if (word.Value=="begincmap")
                {
                    if (begun || mapped || used) Error("font.cmapEnvelope","Misplaced begincmap.");
                    begun=true;
                }
                else if (word.Value=="endcmap")
                {
                    if (ended || !begun) Error("font.cmapEnvelope","Unmatched endcmap.");
                    ended=true;
                }
                else if (word.Value is "endcodespacerange" or "endbfchar" or "endbfrange" or
                    "endcidchar" or "endcidrange" or "endnotdefchar" or "endnotdefrange")
                    Error("font.cmapBlock","Unexpected end of a mapping block.");
                else if (word.Value=="usecmap" && (name==null || ended))
                    Error("font.cmapBase","Expected a base name within the active CMap.");
            }
            if (file.Validating && !cid && name == "CMapType" && (token is not 2.0 || !file.IsInteger(token)))
                Error("font.unicodeType","A ToUnicode program must have CMapType 2.");
            if (declarations)
            {
                if (name == "CIDSystemInfo" && token is Dict info)
                    foreach (var key in new[] { "Registry","Ordering","Supplement" }) SystemEntry(key,info.Get(key));
                if (name is "Registry" or "Ordering" && token is byte[]) SystemEntry(name,token);
                if (name == "Supplement" && token is double) SystemEntry(name,token);
                if (table125a && name=="WMode" && token is not double)
                    Error("font.cmapMode","A CMap WMode must be an integer.");
                if (cid && name == "CMapType" && (token is not 1.0 || !file.IsInteger(token)))
                    Error("font.cmapProgramType", "Expected an encoding CMap of type 1.");
            }
            if (token is string keyName)
            {
                if (declarations && name=="CMapName")
                {
                    programName=keyName;
                    named=true;
                    if (expectedName!=null && expectedName!=keyName)
                        Error("font.cmapName", "CMapName in the stream differs from the dictionary.");
                    name=null;
                    continue;
                }
                name = keyName;
                continue;
            }
            if (token is double n)
            {
                if (name == "WMode")
                {
                    vertical=n==1;
                    if (cid) mapVertical=vertical;
                    if (!file.IsInteger(token) || n is not (0 or 1) || declarations && (mode as double? ?? 0) != n)
                        Error("font.cmapMode", "Invalid or inconsistent CMap writing mode.");
                }
                name = null;
                count = (int)n;
                continue;
            }
            if (token is Keyword { Value: "usecmap" } && name != null)
            {
                if (mapped || used)
                    Error("font.cmapBase", "Use a single base CMap before any local mapping blocks.");
                used = true;
                if (inherited == null || inherited is string expected && expected != name ||
                    declarations && inherited is Dict stream &&
                    (file.Resolve(stream.Get("CMapName")) as string ?? parentProgram) is string parentName && parentName != name)
                    Error("font.cmapBase", "The base CMap must also be identified by UseCMap.");
                // A stream base was processed above. Its name must not
                // replace the parent's resolved mapping or the local WMode.
                if (inherited == null)
                {
                    UseMap(name, cid);
                    if (mode is double local && cid) mapVertical = local == 1;
                    usesParent = true;
                }
            }
            if (file.Validating && token is Keyword keyword &&
                (keyword.Value is "beginrearrangedfont" or "endrearrangedfont" or "beginusematrix" or "endusematrix" ||
                 keyword.Value == "usefont" && (prior is not 0.0 || !file.IsInteger(prior)) ||
                 cid && keyword.Value is "beginbfchar" or "beginbfrange" ||
                 !cid && keyword.Value is "begincidchar" or "begincidrange" or "beginnotdefchar" or "beginnotdefrange"))
                Error("font.cmapOperator", "Operator or font index not permitted in this CMap.");
            name = null;
            if (token is not Keyword { Value: "begincodespacerange" or "beginbfchar" or "beginbfrange" or
                "begincidchar" or "begincidrange" or "beginnotdefchar" or "beginnotdefrange" } op) continue;
            if (file.Validating && (!file.IntegerValue(prior) || count > 100))
                Error("font.cmapCount", "A mapping block requires an integer count from 0 to 100.");
            mapped = true;
            endBlock = "end" + op.Value[5..];
            bool space = op.Value == "begincodespacerange";
            if (ended) Error("font.cmapEnvelope","No mapping block may follow endcmap.");
            if (!space && !usesParent && !spaceBlock)
                Error("font.cmapSpace","Define the codespace before character mappings.");
            if (space) spaceBlock=true;
            if (usesParent && space)
                Error("font.cmapSpace", "An inherited codespace cannot be redefined.");
            bool notdef = op.Value is "beginnotdefchar" or "beginnotdefrange";
            for (int i = 0; i < count; i++)
            {
                if (lex.Read(false) is not byte[] start || start.Length is < 1 or > 4)
                {
                    Error("font.cmapCode", "Expected a source code of one to four bytes.");
                    return;
                }
                if (!cid && !composite && start.Length != 1)
                    Error("font.cmapCode", "Simple font source codes must be one byte long.");
                int first = Value(start), last = first;
                if (op.Value.EndsWith("range", StringComparison.Ordinal))
                {
                    if (lex.Read(false) is not byte[] end || end.Length != start.Length)
                    {
                        Error("font.cmapBounds", "Range endpoints must have equal byte lengths.");
                        return;
                    }
                    last = Value(end);
                    if (space && file.Validating)
                        for (int k = 0; k < start.Length; k++)
                            if (start[k] > end[k]) Error("font.cmapBounds", "Invalid code space byte bounds.");
                }
                if (space)
                {
                    if (file.Validating && spaces.Any(r => Overlaps(r, start.Length, first, last)))
                        Error("font.cmapOverlap", "Codespace intervals or their leading bytes overlap.");
                    if (!cid && file.Validating && composite && ranges.Count != 0 && !ranges.Any(r => r.Size == start.Length))
                        Error("font.unicodeSpace","A ToUnicode code length cannot be used with this font encoding.");
                    if (spaces.Count < 256) spaces.Add((start.Length, first, last));
                    else file.Warnings.Add("CMap code space limit reached.");
                    continue;
                }
                var target = lex.Read(false);
                if ((uint)last < (uint)first || (uint)(last - first) > 65535)
                {
                    Error("font.cmapBounds", "Invalid CMap mapping bounds.");
                    return;
                }
                if (file.Validating)
                {
                    if (cid && (target is not double id || !file.IsInteger(target) || id < 0 ||
                        id + (notdef ? 0 : last - first) > 65535))
                        Error("font.cid", "Expected 16-bit character identifiers.");
                    if (!cid && target is object?[] values && (op.Value != "beginbfrange" || values.Length != last - first + 1))
                        Error("font.unicodeCount", "Expected one destination string per source code.");
                    if (!cid && target is byte[] { Length: > 0 } bytes && bytes[^1] + (last - first) > 255)
                        Error("font.unicodeCarry", "The final byte of a ToUnicode destination must not overflow.");
                }
                bool outside = false;
                for (int j = 0; j <= last - first; j++)
                {
                    if (++mappings > 400000) throw new InvalidDataException("CMap expansion limit.");
                    if (file.Validating && !outside &&
                        (spaces.Count > 0 && !Matches(spaces,start.Length,first+j) ||
                         !cid && composite && ranges.Count > 0 && !Matches(start.Length,first+j)))
                    {
                        Error("font.cmapDomain", "The mapping has codes outside its codespace.");
                        outside = true;
                    }
                    var key = (start.Length, first + j);
                    if (cid && target is double number && number is >= 0 and <= 65535)
                    {
                        int requested=(int)number+(notdef?0:j);
                        var values=notdef ? notdefs : cids;
                        if (!compared && original?.SameId(key,notdef,requested)==true)
                        {
                            Error("font.cmapDelta","A local mapping repeats its base instead of differing from it.");
                            compared=true;
                        }
                        if (requested<=65535) values[key]=requested;
                    }
                    if (!cid)
                    {
                        // 9.10.3 permits up to 512 bytes, including sequences
                        // of supplementary characters and ligatures.
                        if ((target is object?[] list ? list.ElementAtOrDefault(j) : target) is not byte[] value ||
                            value.Length is 0 or > 512)
                        {
                            if (file.Validating) Error("font.unicodeLength", "Expected a UTF-16BE destination of up to 512 bytes.");
                            continue;
                        }
                        file.Charge(value.Length);
                        var utf = value.ToArray();
                        if (target is byte[])
                            for (int k = utf.Length - 1, carry = j; k >= 0 && carry != 0; k--)
                            {
                                carry += utf[k];
                                utf[k] = (byte)carry;
                                carry >>= 8;
                            }
                        if (file.Validating && !PdfCMap.ValidUnicode(utf))
                            Error("font.unicodeEncoding", "Invalid UTF-16BE destination.");
                        var mappedText = utf.Length == 1 ? ((char)utf[0]).ToString() : Encoding.BigEndianUnicode.GetString(utf);
                        if (!compared && original?.SameText(key,mappedText)==true)
                        {
                            Error("font.cmapDelta","A local Unicode mapping repeats its base instead of differing from it.");
                            compared=true;
                        }
                        unicode[key]=mappedText;
                    }
                }
            }
        }
        if (table125a)
        {
            if (expectedName!=null && !named)
                Error("font.cmapName","Missing CMapName in the ToUnicode program.");
            if (declared!=null && systemKeys!=7)
                Error("font.cmapSystem","Missing CIDSystemInfo entries in the ToUnicode program.");
            if (mode is 1.0 && !vertical)
                Error("font.cmapMode","A ToUnicode program must agree with the declared vertical writing mode.");
        }
        if (endBlock != null) Error("font.cmapBlock", $"Missing {endBlock}.");
        if (cid && !begun || begun && !ended)
            Error("font.cmapEnvelope","Expected a CMap program bracketed by begincmap and endcmap.");
        if (inherited != null && !used) Error("font.cmapBase", "The CMap program does not reference its declared base.");
        if (spaces.Count == 0 && !usesParent)
            Error(cid ? "font.cmapSpace" : "font.unicodeSpace", "A CMap requires a codespace.");
    }

    static bool Overlaps((int Size, int First, int Last) prior, int length, int first, int last)
    {
        for (int i = 1; i <= Math.Min(prior.Size,length); i++)
        {
            int a = 8*(prior.Size-i), b = 8*(length-i);
            if ((byte)(prior.Last>>a) < (byte)(first>>b) || (byte)(last>>b) < (byte)(prior.First>>a))
                return false;
        }
        return true;
    }

    string NameOf(int code) => differences.GetValueOrDefault(code, names[code]);

    // ISO 32000-1, D.2 notes 5 and 6. The duplicate slots carry a distinct
    // meaning while still using the ordinary space or hyphen outline and
    // advance. PDF 2.0 leaves these alternate meanings to Differences.
    string LatinText(int code, string scalar)
    {
        if (!legacyLatin || directTrueType || differences.ContainsKey(code)) return scalar;
        return (encoding,code,scalar) switch
        {
            ("WinAnsiEncoding",173,"-") => "\u00ad",
            ("WinAnsiEncoding",160," ") or ("MacRomanEncoding",202," ") => "\u00a0",
            _ => scalar
        };
    }

    string CompositeText(ReadOnlySpan<byte> code, int cid)
    {
        if (encoding.Contains("-UTF16-", StringComparison.Ordinal) || encoding.Contains("-UCS2-", StringComparison.Ordinal))
            return Encoding.BigEndianUnicode.GetString(code);
        if (encoding.Contains("-UTF8-", StringComparison.Ordinal)) return Encoding.UTF8.GetString(code);
        if (encoding.Contains("-UTF32-", StringComparison.Ordinal) && code.Length == 4)
        {
            int value = System.Buffers.Binary.BinaryPrimitives.ReadInt32BigEndian(code);
            if (Rune.IsValid(value)) return char.ConvertFromUtf32(value);
        }
        return collection != null && (uint)cid < collection.Length ? collection[cid] : "";
    }

    // Code space bounds apply to individual bytes (e.g. GB18030 uses a digit as
    // the second byte of a four-byte code, overlapping the two-byte integer range).
    bool Matches(int length, int value) => Matches(ranges,length,value);

    static bool Matches(List<(int Size,int First,int Last)> spaces,int length,int value)
    {
        foreach (var range in spaces)
        {
            if (range.Size != length) continue;
            int shift = 0;
            for (; shift < length * 8; shift += 8)
                if ((byte)(value >> shift) < (byte)(range.First >> shift) ||
                    (byte)(value >> shift) > (byte)(range.Last >> shift)) break;
            if (shift == length * 8) return true;
        }
        return false;
    }

    // 9.7.6.3. On failure consume the shortest code with the longest matching
    // byte prefix, so an undefined character cannot swallow the following text.
    int InvalidCodeSize(ReadOnlySpan<byte> data)
    {
        int best = -1, size = 4;
        foreach (var range in ranges)
        {
            int matched = 0;
            for (; matched < range.Size && matched < data.Length; matched++)
            {
                int shift = 8 * (range.Size - 1 - matched);
                if (data[matched] < (byte)(range.First >> shift) || data[matched] > (byte)(range.Last >> shift)) break;
            }
            if (matched > best || matched == best && range.Size < size)
                (best, size) = (matched, range.Size);
        }
        return Math.Min(data.Length, size);
    }

    // The validator uses this exact selection path, without consulting an
    // extraction map and without allocating any outlines for unused glyphs.
    internal uint ProgramGlyph(int code)
    {
        if (!embedded || composite) return 0;
        string name = NameOf(code);
        return SelectGlyph(code,code,name,PdfFontTables.Unicode(name),"");
    }

    uint SelectGlyph(int code,int cid,string? proc,string scalar,string text)
    {
        uint glyph = 0;
        if (type1 != null && proc != null) glyph = type1.Glyph(proc);
        else if (composite && embedded) glyph = CidGlyph(cid);
        else if (face != null && !(proc == ".notdef" && differences.ContainsKey(code)))
        {
            if (localSymbol && SymbolCode(proc) is >= 0 and var symbol) return face.GlyphFor(symbol);
            if (proc != null && cff != null) glyph = cff.Glyph(proc);
            if (byteGlyphs != null) glyph = byteGlyphs[code];
            bool named = proc != null && embedded && cff == null && !directTrueType;
            if (named && byteGlyphs == null && scalar.Length > 0)
                glyph = face.GlyphFor(scalar.EnumerateRunes().First().Value);
            if (glyph >= glyphCount) glyph = 0;
            if (glyph == 0 && named && proc is not (null or ".notdef"))
                glyph = (postNames ??= PdfTrueType.PostNames(face)).GetValueOrDefault(proc);
            if (glyph == 0 && directTrueType && symbolic)
                glyph = face.GlyphFor(0xf000 + code);
            if (glyph == 0 && directTrueType) glyph = face.GlyphFor(code);
            if (glyph == 0 && scalar.Length > 0 && (!embedded || cff == null))
                glyph = face.GlyphFor(scalar.EnumerateRunes().First().Value);
            // A replacement face can draw a Unicode-only character. In an
            // embedded font a conflicting extraction map cannot select ink.
            if (glyph == 0 && !embedded && text.Length > 0)
                glyph = face.GlyphFor(text.EnumerateRunes().First().Value);
            if (glyph >= glyphCount) glyph = 0;
            if (!embedded && glyph != 0 && (scalar.Length != 0 || text.Length != 0))
            {
                int value = (scalar.Length > 0 ? scalar : text).EnumerateRunes().First().Value;
                if (face.GlyphFor(value) == glyph && !face.HasGlyph(value)) glyph = 0;
            }
        }
        return glyph;
    }

    uint CidGlyph(int cid)
    {
        if (cff != null) return cff.Cid(cid);
        int id = gidMap == null ? cid :
            (uint)cid < gidMap.Length / 2 ? 256 * gidMap[2 * cid] + gidMap[2 * cid + 1] : 0;
        return (uint)id < glyphCount ? (uint)id : 0;
    }

    public readonly record struct Letter(string Text, uint Id, string Path, double Em, double Width,
        bool Space, string? Procedure, double AdvanceY, double OriginX, double OriginY,
        PdfUnicodeSource Source = PdfUnicodeSource.Generated, uint Code = 0, int CodeLength = 0,
        FreeSlate.Html.Matrix? InkFit = null)
    {
        public FreeSlate.Html.Matrix InkTransform(double scale)
        {
            var units = FreeSlate.Html.Matrix.Scale(scale / Em, -scale / Em);
            return InkFit is { } fit ? units.Then(fit) : units;
        }
    }

    public Letter Next(byte[] data, ref int index, string? newCharacter=null)
    {
        int start = index, code = data[index++];
        bool valid = true;
        if (composite)
        {
            if (ranges.Count == 0)
            {
                int size = encoding.Contains("-UTF8-", StringComparison.Ordinal)
                    ? code switch { < 0xc0 => 1, < 0xe0 => 2, < 0xf0 => 3, _ => 4 }
                    : encoding.Contains("-UTF32-", StringComparison.Ordinal) ||
                        encoding.Contains("-UTF16-", StringComparison.Ordinal) && code is >= 0xd8 and <= 0xdb ? 4 : 2;
                while (index < data.Length && index - start < size) code = code * 256 + data[index++];
            }
            else
                while (!Matches(index - start, code))
                {
                    if (index == data.Length || index - start == 4)
                    {
                        valid = false;
                        int size = InvalidCodeSize(data.AsSpan(start));
                        code = (int)((uint)code >> (8 * (index - start - size)));
                        index = start + size;
                        break;
                    }
                    code = code * 256 + data[index++];
                }
        }
        int length = index - start;
        int cid = 0;
        bool mapped = valid && cids.TryGetValue((length, code), out cid);
        if (valid && !mapped)
        {
            if (predefined?.Cid(length, (uint)code) is int normal) { cid = normal; mapped = true; }
            else if (predefined == null && (!customMap || identity && length == 2)) { cid = code; mapped = true; }
        }
        // Preserve the character CID for 9.10.2. A missing outline in
        // a subset may select a notdef glyph with different metrics.
        int characterCid = cid;
        if (composite && (!mapped || cid != 0 && embedded && CidGlyph(cid) == 0))
        {
            cid = valid ? notdefs.GetValueOrDefault((length, code),
                predefined?.Cid(length, (uint)code, fallback: true) ?? 0) : 0;
            if (embedded && CidGlyph(cid) == 0) cid = 0;
        }
        string? proc = composite ? null : NameOf(code);
        string scalar = proc != null ? PdfFontTables.Unicode(proc) : CompositeText(data.AsSpan(start, length), cid);
        string text;
        PdfUnicodeSource source;
        if (unicode.TryGetValue((length,code),out var explicitText))
        {
            text = explicitText;
            source = PdfUnicodeSource.ToUnicode;
        }
        else if (unicodeParent != null && length == 2 && (uint)code < unicodeParent.Length &&
                 unicodeParent[code].Length != 0)
        {
            text = unicodeParent[code];
            source = PdfUnicodeSource.ToUnicode;
        }
        else if (composite && mapped && collection != null && (uint)characterCid < collection.Length)
        {
            text = collection[characterCid];
            source = PdfUnicodeSource.CharacterCollection;
        }
        else
        {
            text = LatinText(code,scalar);
            source = !composite && !directTrueType ? PdfUnicodeSource.GlyphName : PdfUnicodeSource.Recovery;
            if (toldNames != null && toldNames.TryGetValue(code,out var name)) (text,source) = (name,PdfUnicodeSource.GlyphName);
        }
        if (text.Length == 0) source = PdfUnicodeSource.Unresolved;
        if (Type3 != null)
        {
            // A missing assignment does not name a procedure. An explicitly
            // encoded empty PDF name, on the other hand, is a real key.
            if (proc == "" && !differences.ContainsKey(code)) proc = null;
            return new(text, 0, "", 1000, Type3.Width(code, proc, widths), code == 32, proc, 0, 0, 0,
                source,(uint)code,length);
        }
        uint glyph = SelectGlyph(code,cid,proc,scalar,text);
        bool unknown = text.AsSpan().IndexOfAnyExcept('\0') < 0;
        if ((unknown || directTrueType && source == PdfUnicodeSource.Recovery) &&
            embedded && glyph != 0 && face != null &&
            (reverseGlyphs ??= PdfTrueType.ReverseMap(face)).TryGetValue(glyph, out int unicodeValue))
        {
            text = char.ConvertFromUtf32(unicodeValue);
            source = PdfUnicodeSource.EmbeddedMap;
            unknown = false;
        }
        FontData? drawing = face;
        Variant? variant = null;
        if (!embedded && proc != null && scalar.Length == 1 && scalar[0] is >= '\ue000' and <= '\uf8ff' &&
            (glyph == 0 || text != scalar && face?.GlyphFor(scalar[0]) == 0) &&
            NamedVariant(proc) is { } part)
        {
            variant = part;
            drawing = part.Font;
            glyph = part.Glyph;
        }
        if (!embedded && glyph == 0 && (scalar.Length != 0 || text.Length != 0) &&
            (proc != ".notdef" || !differences.ContainsKey(code)))
        {
            int value = (scalar.Length > 0 ? scalar : text).EnumerateRunes().First().Value;
            if (SubstituteGlyph(value) is { } alternative)
            {
                drawing = alternative;
                glyph = drawing.GlyphFor(value);
            }
        }
        if (Vertical && !embedded && glyph != 0 && drawing != null && (scalar.Length != 0 || text.Length != 0))
        {
            int value = (scalar.Length > 0 ? scalar : text).EnumerateRunes().First().Value;
            if (!verticalGlyphs.TryGetValue((drawing,value), out uint alternate))
            {
                alternate = drawing.VerticalGlyph(value);
                if (verticalGlyphs.Count < 65536) verticalGlyphs[(drawing,value)] = alternate;
            }
            if (alternate != 0) glyph = alternate;
        }
        double em = drawing?.UnitsPerEm ?? 1000;
        double width = widths.GetValueOrDefault(cid, missing);
        if (newCharacter!=null && Definition.Get("Subtype")==null &&
            (drawing==null || !MayCopyOutline(drawing))) return SubstituteForEdit(newCharacter);
        var outline = type1?.Draw(glyph);
        if (double.IsNaN(width))
        {
            int standard = embedded ? -1 : PdfFontTables.StandardWidth(Name,proc);
            width = standard >= 0 ? standard : outline?.Width ?? (variant?.Advance ?? drawing?.GlyphAdvance(glyph) ?? 0)*1000/em;
        }
        if (unknown && Origin(glyph,width) is { } origin) (text,source) = (origin,PdfUnicodeSource.Recovery);
        // Preserve the character code, Unicode, glyph ID and text matrix. Only
        // change substitute ink, and never fit a MissingWidth overflow code.
        FreeSlate.Html.Matrix? fit = null;
        if (standardModel != null && face != null && drawing == face && variant == null && glyph != 0 &&
            proc != null && scalar.Length == 1 && !char.IsSurrogate(scalar[0]) &&
            (widths.ContainsKey(code) || widths.Count == 0 && double.IsNaN(missing)) &&
            !localSymbol && face.GlyphFor(scalar[0]) == glyph)
            fit = StandardGlyphFit.For(standardModel, proc, face, glyph, width);
        if (localCheck != null) CheckLocalAdvance(code, proc, scalar, drawing, glyph, width, fit != null);
        // Only a used code exposes a measurable ambiguity. MissingWidth
        // still governs positioning even when its outline disagrees.
        if (checkingSimple != null && !notedMissingWidth && embedded && widths.Count!=0 &&
            !widths.ContainsKey(code) && glyph!=0)
        {
            double? actual = outline?.Width ?? drawing?.GlyphAdvance(glyph)*1000.0/em;
            if (actual is double measured && Math.Abs(measured-width)>1.000001)
            {
                notedMissingWidth=true;
                checkingSimple.Diagnostics?.Advise("MissingWidth",
                    "An actual glyph outside the width interval disagrees with MissingWidth. Placement may vary.",
                    Definition.Number,"9.8.1");
            }
        }
        if (validating != null && embedded && glyph != 0 && drawing != null)
            validating.CompareCidWidth(checkedDescendant!,cid,width,drawing.GlyphAdvance(glyph)*1000.0/em);
        var v = verticalWidths.GetValueOrDefault(cid, (defaultAdvance, width / 2, defaultY));
        Drawn = (drawing, characterCid);
        return new(text, glyph, outline?.Path ?? variant?.Path ?? drawing?.Outline(glyph) ?? "", em, width / 1000,
            length == 1 && code == 32, proc, v.Item1 / 1000, v.Item2 / 1000, v.Item3 / 1000,
            source,(uint)code,length,fit);
    }

    Dictionary<string, byte[]>? reverseCodes;

    internal double PairAdjustment(uint left,uint right) => face?.LegacyKerning(left,right) ?? 0;

    // The codes for characters, at least the ones that the font has for this one.
    Dictionary<string, byte[]> Codes(Rune rune)
    {
        if (reverseCodes == null)
        {
            reverseCodes = [];
            foreach (var ((length, code), text) in unicode)
            {
                var bytes = new byte[length];
                for (int i = 0; i < length; i++) bytes[length - 1 - i] = (byte)(code >> (8 * i));
                reverseCodes.TryAdd(text, bytes);
            }
            if (!composite)
                for (int i = 0; i <= 255; i++)
                {
                    string text = LatinText(i,PdfFontTables.Unicode(NameOf(i)));
                    if (!unicode.ContainsKey((1, i))) reverseCodes.TryAdd(text, [(byte)i]);
                }
        }
        string value = rune.ToString();
        if (composite && predefined != null)
        {
            if (encoding.Contains("-UTF16-", StringComparison.Ordinal) ||
                encoding.Contains("-UCS2-", StringComparison.Ordinal) && rune.IsBmp)
                reverseCodes.TryAdd(value, Encoding.BigEndianUnicode.GetBytes(value));
            else if (encoding.Contains("-UTF8-", StringComparison.Ordinal))
                reverseCodes.TryAdd(value, Encoding.UTF8.GetBytes(value));
            else if (encoding.Contains("-UTF32-", StringComparison.Ordinal))
                reverseCodes.TryAdd(value, new UTF32Encoding(true,false).GetBytes(value));
        }
        return reverseCodes;
    }

    /// <summary>A glyph for a Unicode form value, which is not an encoded PDF string.</summary>
    public Letter FromUnicode(Rune rune,bool editing=false)
    {
        string value = rune.ToString();
        if (Codes(rune).TryGetValue(value, out var encoded))
        {
            int position = 0;
            return Next(encoded, ref position,editing ? value : null);
        }
        var drawing = face;
        uint id = drawing != null && drawing.HasGlyph(rune.Value) ? drawing.GlyphFor(rune.Value) : 0;
        if (id == 0 && SubstituteGlyph(rune.Value) is { } alternative)
        {
            drawing = alternative;
            id = drawing.GlyphFor(rune.Value);
        }
        if (editing && (drawing==null || !MayCopyOutline(drawing))) return SubstituteForEdit(value);
        double em = drawing?.UnitsPerEm ?? 1000;
        return new(value, id, drawing?.Outline(id) ?? "", em, (drawing?.GlyphAdvance(id) ?? 0) / em,
            rune.Value == 32, null, 0, 0, 0);
    }

    public void Dispose()
    {
        face?.Dispose();
        bundled?.Dispose();
        foreach (var font in alternatives.Values) font?.Dispose();
        alternatives.Clear();
        alternativeScalars.Clear();
    }
}
