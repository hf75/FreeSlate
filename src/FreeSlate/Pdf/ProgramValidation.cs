namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    readonly HashSet<Dict> inconsistentCidWidths = [];

    // Table 115, 9.7.4.3. Apply identical precedence while validating an
    // unpainted font and while positioning actual glyphs. Use the same
    // convention for ambiguous W2 entries, retaining legacy file order.
    internal void AssignCidMetric<T>(Dictionary<int,T> values,int cid,T metric)
    {
        if (Version=="2.0") values.TryAdd(cid,metric);
        else values[cid]=metric;
    }

    internal void CompareCidWidth(Dict font,int cid,double declared,double actual)
    {
        if (Math.Abs(declared-actual) <= 1.000001 || !double.IsFinite(actual) || !inconsistentCidWidths.Add(font)) return;
        ContentViolation("9.7.4.3","font.cidWidth",
            $"Horizontal metric for CID {cid} disagrees with the embedded advance.",font.Number);
    }

    sealed partial class FontChecks
    {
        sealed record ProgramInfo(string Key,int Length,PdfSfnt? Sfnt = null,PdfCff? Compact = null,
                                  string[]? Names = null,Dictionary<string,double>? TypeOne = null,
                                  string? PostScriptName = null)
        {
            public double[]? Advances => Sfnt?.Advances ?? Compact?.Advances;
            public int Units => Sfnt?.Units ?? Compact?.UnitsPerEm ?? 1000;
            public double Width(uint gid) => Advances![gid]*1000/Units;
            public bool TrueType => Sfnt != null && Compact == null;
        }

        readonly Dictionary<Dict,ProgramInfo> programs = [];
        readonly Dictionary<string,(Dict Descriptor,Dict? Program)> tags = new(StringComparer.Ordinal);
        readonly Dictionary<Dict,string> programHashes = [];

        string Fingerprint(Dict stream)
        {
            if (!programHashes.TryGetValue(stream,out var digest))
                programHashes[stream] = digest = Convert.ToHexString(
                    System.Security.Cryptography.SHA256.HashData(file.Decode(stream)));
            return digest;
        }

        long fontBytes = 256L*1024*1024;
        int glyphBudget = 8_000_000;
        string FontFileClause => file.Version == "2.0" ? "9.9.1" : "9.9";
        string SubsetClause => file.Version == "2.0" ? "9.9.2" : "9.6.4";

        void Inspect(Dict stream,string key)
        {
            if (!checkedPrograms.Add(stream))
            {
                if (programs.TryGetValue(stream,out var found) && found.Key != key)
                    Error(stream,FontFileClause,"programKind","A single stream was declared as incompatible font formats.");
                return;
            }
            byte[] data = file.Decode(stream);
            if (data.Length > 64*1024*1024 || (fontBytes -= data.Length) < 0)
                throw new InvalidDataException("PDF embedded program inspection limit.");
            if (key == "FontFile")
            {
                TypeOne(stream,data);
                return;
            }
            object? subtype = Get(stream,"Subtype");
            if (key == "FontFile2")
            {
                if (!file.IntegerValue(Get(stream,"Length1")) || file.Num(stream.Get("Length1")) != data.Length)
                    Error(stream,FontFileClause,"ttLength","Length1 must equal the decoded TrueType length.");
            }
            else if (subtype is not ("Type1C" or "CIDFontType0C" or "OpenType"))
            {
                Error(stream,FontFileClause,"fileSubtype","FontFile3 must identify Type1C, CIDFontType0C or OpenType.");
                return;
            }
            try
            {
                PdfSfnt? sfnt = null;
                PdfCff? compact;
                if (key == "FontFile3" && subtype is "Type1C" or "CIDFontType0C")
                    compact = new PdfCff(data,token);
                else
                {
                    sfnt = new PdfSfnt(data,token);
                    compact = sfnt.Compact;
                    if (key == "FontFile2" && compact != null)
                        Error(stream,FontFileClause,"ttOutline","FontFile2 requires TrueType outlines.");
                    if (sfnt.MissingHints is { } missing) Error(stream,FontFileClause,"sfnt",missing);
                    if (sfnt.UncertainHints)
                        file.Diagnostics?.Advise("TrueTypeHints","Check conditional TrueType instructions against the source font's hint tables.",
                            stream.Number,FontFileClause);
                    if (sfnt.InconsistentWidths)
                        Error(stream,FontFileClause,"compactAdvance","OpenType advances disagree with the CFF program.");
                    if (compact != null && !sfnt.HasCmap)
                        Error(stream,FontFileClause,"compactCmap","An OpenType CFF font requires a cmap table.");
                }
                if (compact != null)
                {
                    if (Get(stream,"Length1") != null || Get(stream,"Length2") != null || Get(stream,"Length3") != null)
                        Error(stream,FontFileClause,"compactLengths","Omit the Type 1 segment lengths for compact outlines.");
                    if (compact.BadGlyph >= 0)
                        Error(stream,FontFileClause,"type2CharString",$"Invalid CFF Type 2 charstring at glyph {compact.BadGlyph}.");
                    if (compact.IsCid && subtype is "Type1C")
                        Error(stream,FontFileClause,"compactKind","A name-keyed Type1C font cannot use CIDFont operators.");
                }
                int count = sfnt?.Advances.Length ?? compact!.GlyphCount;
                if ((glyphBudget -= count) < 0) throw new InvalidDataException("PDF embedded glyph budget limit.");
                programs[stream] = new(key,data.Length,sfnt,compact,compact?.EncodingNames);
            }
            catch (Exception ex) when (ex is ArgumentException or IndexOutOfRangeException or OverflowException or
                FormatException || ex is InvalidDataException && !ex.Message.Contains("limit",StringComparison.OrdinalIgnoreCase))
            {
                bool raw = key == "FontFile3" && subtype is "Type1C" or "CIDFontType0C";
                string detail = ex is InvalidDataException ? ex.Message : "Missing or out-of-range font data.";
                Error(stream,FontFileClause,raw ? "compactProgram" : "sfnt",detail);
            }
        }

        // A subset may keep an empty slot for an omitted TrueType glyph.
        // Do not infer the original character repertoire from maxp alone.
        void CheckSubset(Dict font,Dict descriptor,Dict? stream,string name)
        {
            var set = Get(descriptor,"CIDSet");
            var list = Get(descriptor,"CharSet");
            bool hasPrefix = name.Length >= 7 && name[6] == '+';
            bool tagged = hasPrefix && name.AsSpan(0,6).IndexOfAnyExceptInRange('A','Z') < 0 && name.Length > 7;
            if ((hasPrefix || set != null || list != null) && !tagged)
                Error(font,SubsetClause,"subsetTag","A subset requires six uppercase ASCII letters, a plus sign and the original font name.");
            if (tagged)
            {
                // 1.7 requires unique tags across subsets. 2.0 narrows
                // the uniqueness rule to subsets of the same original face.
                string key = file.Version == "2.0" ? name : name[..6];
                if (!tags.TryAdd(key,(descriptor,stream)))
                {
                    var existing = tags[key];
                    if (existing.Descriptor != descriptor && (stream == null || existing.Program == null ||
                        Get(existing.Descriptor,"FontName") as string != name ||
                        existing.Program != stream && Fingerprint(existing.Program) != Fingerprint(stream)))
                        Error(font,SubsetClause,"subsetReuse","Different subsets cannot use the same six-letter tag.");
                }
            }
        }

        void CompactNames(Dict descriptor, ProgramInfo? program, bool typeOne)
        {
            if (Get(descriptor,"CharSet") is not { } value) return;
            if (!typeOne || value is not byte[] data)
            {
                Error(descriptor,"9.8.1","charSet","CharSet requires an ASCII glyph list for a Type 1 font.");
                return;
            }
            var reader = new Lexer(data);
            var declared = new HashSet<string>(StringComparer.Ordinal);
            bool ok = data.All(c => c < 128);
            try
            {
                while (ok)
                {
                    reader.Skip();
                    if (reader.Peek == -1) break;
                    Charge();
                    ok = reader.Peek == '/' && reader.Read() is string { Length: > 0 } name &&
                         name != ".notdef" && declared.Add(name);
                }
            }
            catch (InvalidDataException ex) when (!ex.Message.Contains("limit",StringComparison.OrdinalIgnoreCase)) { ok = false; }
            IEnumerable<string>? available = program?.Compact?.Names ?? program?.TypeOne?.Keys;
            if (!ok || available != null && !declared.SetEquals(available.Where(n => n != ".notdef")))
                Error(descriptor,"9.8.1","charSet","CharSet must list the subset glyph names, excluding .notdef.");
        }

        void Program(Dict font,string subtype,Dict descriptor,string name,string[]? encoding)
        {
            var stream = (Get(descriptor,"FontFile") ?? Get(descriptor,"FontFile2") ?? Get(descriptor,"FontFile3")) as Dict;
            bool cid = subtype is "CIDFontType0" or "CIDFontType2", typeOne = subtype is "Type1" or "MMType1";
            CheckSubset(font,descriptor,stream,name);
            var info = stream == null ? null : programs.GetValueOrDefault(stream);
            if (subtype=="TrueType") TrueTypeAdvice(font,descriptor,stream,info?.Sfnt);
            if (file.Version=="2.0" && name.Length>7 && name[6]=='+' &&
                name.AsSpan(0,6).IndexOfAnyExceptInRange('A','Z')<0 && info?.Sfnt?.MissingNotdef==true)
                Error(font,SubsetClause,"subsetNotdef","The first glyph of a TrueType subset contradicts .notdef.");
            CompactNames(descriptor,info,typeOne);
            if (!cid && Get(descriptor,"CIDSet") != null)
                Error(descriptor,"9.8.3.1","cidSet","CIDSet applies only to a CIDFont.");
            if (subtype == "TrueType" &&
                (name.Contains(' ') || info?.Sfnt?.PostScriptNames?.Matches(name) == false))
            {
                const string reason = "Use the TrueType PostScript name, or a space-free host name when it is absent.";
                if (file.Version=="2.0") file.Diagnostics?.Advise("TrueTypeName",reason,font.Number,"9.6.3");
                else Error(font,"9.6.3","trueTypeName",reason);
            }
            if (stream == null || info == null) return;
            var kind = Get(stream,"Subtype");
            if (info.Sfnt?.Grant is { } grant)
            {
                if (grant.Usage is not (0 or 4 or 8) || grant.BitmapOnly)
                    file.Diagnostics?.Advise("FontEmbeddingRights","Check independent authorization for this embedded outline program.",stream.Number,FontFileClause);
                if (grant.NoSubset && name.Length>7 && name[6]=='+')
                    file.Diagnostics?.Advise("FontSubsettingRights","The font requests no subsetting. Verify the subset grant.",stream.Number,FontFileClause);
            }
            if (info.TrueType && info.Key=="FontFile3" && kind is "OpenType" && !cid)
                file.Diagnostics?.Advise("OpenTypeIdentity","Writers should use a Type 0 Identity-H font for unambiguous OpenType glyph indices.",
                    font.Number,FontFileClause);
            bool allowed = info.Key switch
            {
                "FontFile" => typeOne,
                "FontFile2" => subtype is "TrueType" or "CIDFontType2",
                _ when kind is "OpenType" => info.TrueType ? subtype is "TrueType" or "CIDFontType2" :
                    subtype is "CIDFontType0" || subtype is "Type1" && info.Compact?.IsCid == false,
                _ when kind is "Type1C" => typeOne,
                _ => subtype == "CIDFontType0"
            };
            if (!allowed)
            {
                Error(font,FontFileClause,"programKind","Font subtype and embedded outline format disagree.");
                return;
            }
            if (info.TrueType && info.Sfnt!.HasCmap == cid)
                Error(font,FontFileClause,"ttCmap",cid ? "Omit the TrueType cmap in a CIDFont." :
                    "A simple TrueType font requires a cmap.");
            if (info.Compact is { IsCid: true } compact && SystemInfo(font) is { } system &&
                (system.Registry != compact.Registry || system.Ordering != compact.Ordering))
                Error(font,"9.7.3","programCollection","Embedded CIDFont and PDF character collections disagree.");
            if (subtype == "Type1" && info.PostScriptName is string internalName && name != internalName &&
                !(name.Length > 7 && name[6] == '+' && name[7..] == internalName))
                Error(font,"9.6.2.1","programName","BaseFont and the Type 1 program name disagree.");
            if (cid) CidAdvances(font,descriptor,info);
            else SimpleAdvances(font,info,encoding);
        }

        // PDF metrics are thousandths of a text unit. Producers routinely
        // truncate or round to integer units after scaling the em square.
        static bool Differs(double declared,double actual) => Math.Abs(declared-actual) > 1.000001;

        void SimpleAdvances(Dict font,ProgramInfo data,string[]? encoding)
        {
            if (Get(font,"Widths") is not object?[] widths || widths.Length > 256 ||
                Get(font,"FirstChar") is not double first || first < 0 || first+widths.Length > 256) return;
            if (data.TrueType && (fontBytes -= data.Length) < 0)
                throw new InvalidDataException("PDF font encoding work limit.");
            // Name-based fonts need only the parsed metrics. For a TrueType
            // program, run precisely the platform/name selection used by the
            // renderer. No fallback face or ToUnicode mapping is involved.
            using var tt = data.TrueType ? new PdfFont(file,font,glyphsOnly:true) : null;
            var names = encoding ?? data.Names;
            for (int i = 0; i < widths.Length; i++)
            {
                if (file.Resolve(widths[i]) is not double declared) continue;
                int code = (int)first+i;
                string name = names?[code] ?? ".notdef";
                double actual;
                if (data.TypeOne != null)
                {
                    if (name == ".notdef" || !data.TypeOne.TryGetValue(name,out actual)) continue;
                }
                else
                {
                    uint gid = tt?.ProgramGlyph(code) ?? data.Compact!.Glyph(name);
                    if (gid == 0 || gid >= data.Advances!.Length) continue;
                    actual = data.Width(gid);
                }
                if (!Differs(declared,actual)) continue;
                Error(font,"9.6.2.1","programWidth",$"Width for code {code} disagrees with the embedded advance.");
                break;
            }
        }

        void CidAdvances(Dict font,Dict descriptor,ProgramInfo data)
        {
            if (data.Advances == null) return;
            var w = file.Array(font.Get("W"));
            var widths = new Dictionary<int,double>();
            for (int i = 0; i+1 < w.Length;)
            {
                int first = (int)file.Num(w[i++]);
                object? value = file.Resolve(w[i++]);
                if (value is object?[] run)
                {
                    if ((gidWork -= run.Length) < 0) throw new InvalidDataException("CID metric validation limit.");
                    foreach (var width in run) file.AssignCidMetric(widths,first++,file.Num(width));
                }
                else
                {
                    if (i == w.Length || value is not double end || first < 0 || end < first || end > 65535) return;
                    if ((gidWork -= (int)end-first+1) < 0) throw new InvalidDataException("CID metric validation limit.");
                    double advance = file.Num(w[i++]);
                    for (; first <= end; first++) file.AssignCidMetric(widths,first,advance);
                }
            }

            byte[]? set = null;
            if (Get(descriptor,"CIDSet") is Dict { Stream: not null } bits)
                set = file.Decode(bits);
            byte[]? map = null;
            if (data.TrueType && Get(font,"CIDToGIDMap") is Dict { Stream: not null } source)
                map = file.Decode(source);
            int count = data.Advances.Length;
            bool keyed = data.Compact?.IsCid == true;
            int n = keyed || set != null ? 65536 : map == null ? count : Math.Min(65536,map.Length/2);
            if ((gidWork -= n) < 0) throw new InvalidDataException("CID metric validation limit.");
            double dw = file.Num(font.Get("DW"),1000);
            bool widthError = false, setError = false;
            for (int cid = 1; cid < n; cid++)
            {
                uint glyph = keyed ? data.Compact!.Cid(cid) : map == null ? (uint)cid :
                    cid < map.Length/2 ? (uint)(256*map[2*cid]+map[2*cid+1]) : 0;
                bool present = glyph != 0 && glyph < count;
                bool empty = present && data.Sfnt?.Empty?[glyph] == true;
                if (set != null && !setError)
                {
                    bool listed = cid/8 < set.Length && (set[cid/8] & (128>>(cid%8))) != 0;
                    if (listed && !present || !listed && present && !empty)
                    {
                        Error(descriptor,"9.8.3.1","cidSet",$"CIDSet disagrees with the embedded mapping at CID {cid}.");
                        setError = true;
                    }
                }
                if (!present || widthError) continue;
                // Unmapped holes retained by index-preserving subsetters can
                // have a zero-length glyf record. Named space glyphs can too.
                bool declared = widths.TryGetValue(cid,out double width);
                // A zero-size outline with a zero advance amid an
                // interval cannot identify a retained glyph by itself.
                // Compare every glyph actually shown in PdfFont.Next.
                if (empty && map == null && (!declared || data.Advances[glyph] == 0)) continue;
                if (Differs(declared ? width : dw,data.Width(glyph)))
                {
                    file.CompareCidWidth(font,cid,declared ? width : dw,data.Width(glyph));
                    widthError = true;
                }
            }
        }
    }
}
