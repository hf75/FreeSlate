namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    sealed partial class FontChecks
    {
        static bool Standard(string name) => name is
            "Courier" or "Courier-Bold" or "Courier-Oblique" or "Courier-BoldOblique" or
            "Helvetica" or "Helvetica-Bold" or "Helvetica-Oblique" or "Helvetica-BoldOblique" or
            "Times-Roman" or "Times-Bold" or "Times-Italic" or "Times-BoldItalic" or
            "Symbol" or "ZapfDingbats";

        void Entries(Dict font,string subtype)
        {
            bool composite = subtype == "Type0", cid = subtype is "CIDFontType0" or "CIDFontType2";
            bool typeThree = subtype == "Type3", simple = !composite && !cid && !typeThree;
            string clause = composite ? "9.7.6.1" : cid ? "9.7.4.1" : typeThree ? GlyphClause : "9.6.2.1";
            string name = file.Name(font.Get("BaseFont"));
            if (!typeThree && name.Length == 0)
                Error(font,clause,"baseName","A non-Type 3 font requires a BaseFont name.");
            var resourceName = Get(font,"Name");
            if (resourceName is not (null or string))
                Error(font,clause,"resourceName","Font Name must be a name when present.");
            else if (file.Version=="1.0" && (simple || typeThree) && resourceName == null)
                Error(font,clause,"resourceName","PDF 1.0 requires the font resource Name.");
            if (composite)
            {
                if (Get(font,"FontDescriptor") != null)
                    Error(font,"9.8.1","compositeDescriptor","A Type 0 font must leave the descriptor to its descendant.");
                return;
            }
            var descriptor = Get(font,"FontDescriptor") as Dict;
            if ((simple || typeThree) && font.Get("Widths") is object?[])
                file.Diagnostics?.Advise("FontWidths","Prefer an indirect Widths array for this font.",font.Number,clause);
            if (simple)
            {
                bool optional = subtype == "Type1" && file.Version != "2.0" && Standard(name);
                int count = 0;
                foreach (string key in new[] { "FontDescriptor","FirstChar","LastChar","Widths" })
                    if (Get(font,key) != null) count++;
                if (count != 4 && (!optional || count != 0))
                    Error(font,clause,"requiredMetrics","The width interval, Widths and FontDescriptor are required together.");
            }
            if (descriptor == null)
            {
                if (cid) Error(font,clause,"requiredDescriptor","A CIDFont requires a font descriptor.");
                if (simple) SimpleEncoding(font,null);
                return;
            }
            // EC3 #106 removes the indirect-only restriction in Tables
            // 109, 110 and 115. The descriptor itself is still checked.
            if (file.Version!="2.0" && font.Get("FontDescriptor") is not Reference)
                Error(font,clause,"directDescriptor","FontDescriptor must be an indirect reference.");
            if (!typeThree && Get(descriptor,"FontName") as string != name)
                Error(font,"9.8.1","descriptorName","FontName must agree with BaseFont.");
            if (typeThree && file.Version=="2.0" && Get(font,"Name") is string typeName &&
                Get(descriptor,"FontName") is string typeDescriptor && typeName!=typeDescriptor)
                Error(font,"9.8.1","descriptorName","An explicit Type 3 FontName must agree with the font Name.");

            var stream = (Get(descriptor,"FontFile") ?? Get(descriptor,"FontFile2") ?? Get(descriptor,"FontFile3")) as Dict;
            var program = stream == null ? null : programs.GetValueOrDefault(stream);
            string[]? names = simple ? SimpleEncoding(font,program?.Names) : null;
            if (!typeThree)
            {
                if (!Numbers(Get(descriptor,"FontBBox"),4) || Get(descriptor,"Ascent") is not double ||
                    Get(descriptor,"Descent") is not double || Get(descriptor,"StemV") is not double)
                    Error(descriptor,"9.8.1","descriptorMetrics","Expected FontBBox, Ascent, Descent and StemV.");
                bool latin = program?.Sfnt?.Latin == true || program?.Compact is { IsCid:false } cff &&
                    cff.Names.Any(LatinName) || program?.TypeOne?.Keys.Any(LatinName) == true ||
                    simple && stream == null && ((int)file.Num(descriptor.Get("Flags"))&32) != 0;
                if (latin && Get(descriptor,"CapHeight") is not double)
                    Error(descriptor,"9.8.1","capHeight","A font with Latin letters requires CapHeight.");
            }
            if (cid) CidDescriptor(font,descriptor,program?.Sfnt);
            Program(font,subtype,descriptor,name,names);

            static bool LatinName(string glyph) => PdfFontTables.Unicode(glyph) is [>= 'A' and <= 'Z' or >= 'a' and <= 'z'];
        }

        string[]? SimpleEncoding(Dict font,string[]? builtin)
        {
            string clause = file.Version == "2.0" ? "9.6.5.1" : "9.6.6.1";
            var encoding = Get(font,"Encoding");
            if (encoding == null) return builtin;
            var dictionary = encoding as Dict;
            var name = dictionary == null ? encoding : Get(dictionary,"BaseEncoding");
            if (name is not (null or "WinAnsiEncoding" or "MacRomanEncoding" or "MacExpertEncoding") ||
                dictionary != null && (dictionary.Stream != null || Get(dictionary,"Type") is not (null or "Encoding")))
                Error(font,clause,"encoding","Invalid simple font encoding or BaseEncoding.");
            var names = name is string id ? PdfFontTables.Encoding(id) : builtin;
            if (dictionary == null || Get(dictionary,"Differences") is not { } raw) return names;
            if (raw is not object?[] items)
            {
                Error(font,clause,"differences","Encoding Differences must be an array.");
                return names;
            }
            Charge(items.Length);
            var result = (names ?? PdfFontTables.Standard).ToArray();
            int code = -1;
            var assigned = new HashSet<int>();
            bool expecting = false, ok = true;
            foreach (var item in items)
            {
                var value = file.Resolve(item);
                if (file.IntegerValue(value) && value is <= 255.0 && !expecting)
                {
                    code = (int)(double)value;
                    expecting = true;
                }
                else if (value is string { Length: > 0 } glyph && (uint)code <= 255 && assigned.Add(code))
                {
                    result[code++] = glyph;
                    expecting = false;
                }
                else { ok = false; break; }
            }
            if (!ok || expecting)
                Error(font,clause,"differences","Use non-overlapping byte codes followed by one or more glyph names.");
            return result;
        }

        // The corrected PDF 2.0 minimum also permits zero (EC3 #190).
        bool Descent(object? value) => value is < 0d || file.Version == "2.0" && value is 0d;

        void Common(Dict descriptor,bool typeThree)
        {
            var name = Get(descriptor,"FontName");
            bool optional = typeThree && file.Version=="2.0"; // EC3 #11
            if (Get(descriptor,"Type") is not "FontDescriptor" || (name != null || !optional) && name is not string { Length: > 0 } ||
                Get(descriptor,"ItalicAngle") is not double)
                Error(descriptor,"9.8.1","descriptorEntries","Missing or invalid Type, FontName or ItalicAngle in a font descriptor.");
            var raw = Get(descriptor,"Flags");
            if (!file.IsInteger(raw) || raw is < 0.0 or > 4294967295.0)
                Error(descriptor,"9.8.2","flags","Descriptor Flags requires an unsigned integer.");
            else
            {
                uint flags = (uint)(double)raw!;
                if ((flags&~0x7006fu) != 0 || (flags&36) is 0 or 36)
                    Error(descriptor,"9.8.2","flagBits","Set exactly one of Symbolic and Nonsymbolic and clear the reserved bits.");
            }
            if (Get(descriptor,"FontFamily") is not (null or byte[]) ||
                Get(descriptor,"FontStretch") is not (null or "UltraCondensed" or "ExtraCondensed" or "Condensed" or
                    "SemiCondensed" or "Normal" or "SemiExpanded" or "Expanded" or "ExtraExpanded" or "UltraExpanded") ||
                Get(descriptor,"FontWeight") is { } weight && !CharacterProperties.ValidWeight(file,weight))
                Error(descriptor,"9.8.1","family","Invalid font family, stretch or weight.");
            else if (file.Version=="2.0" && Get(descriptor,"FontWeight") is double w &&
                     (w%100!=0 || w==1000))
                file.Diagnostics?.Advise("FontWeight","Prefer the traditional font weights 100 through 900 in steps of 100.",descriptor.Number,"9.8.1");
            foreach (var key in new[] { "Ascent","Descent","Leading","CapHeight","XHeight","StemV","StemH",
                                         "AvgWidth","MaxWidth","MissingWidth" })
                if (Get(descriptor,key) is { } value && (value is not double ||
                    key is "StemV" or "StemH" && value is < 0.0 || key == "Descent" && !Descent(value)))
                    Error(descriptor,"9.8.1","descriptorMetric",$"Invalid value for {key}.");
            if (Get(descriptor,"FontBBox") is { } bbox && !Numbers(bbox,4))
                Error(descriptor,"9.8.1","descriptorBox","FontBBox must contain four numbers.");
        }

        void CidDescriptor(Dict font,Dict descriptor,PdfSfnt? embedded)
        {
            var style = Get(descriptor,"Style");
            if (style != null && (style is not Dict { Stream:null } attributes ||
                Get(attributes,"Panose") is not (null or byte[] { Length:12 })))
                Error(descriptor,"9.8.3.2","style","CIDFont Style requires a dictionary with a 12-byte Panose value if present.");
            else if (embedded?.Panose is { } expected && style is Dict valid &&
                     Get(valid,"Panose") is byte[] classification && !expected.AsSpan().SequenceEqual(classification))
                Error(descriptor,"9.8.3.2","panose","Panose differs from the embedded OS/2 family class or classification.");
            if (Get(descriptor,"Lang") is { } lang && (lang is not string tag || !PdfLanguage.Valid(tag)))
                Error(descriptor,"9.8.3.1","language","The CIDFont language must be a language tag expressed as a name.");
            if (Get(descriptor,"FD") is { } fd) ClassMetrics(font,descriptor,fd);
            if (Get(descriptor,"CIDSet") is not (null or Dict { Stream:not null }))
                Error(descriptor,"9.8.3.1","cidSet","CIDSet requires a bit stream.");
        }
    }
}
