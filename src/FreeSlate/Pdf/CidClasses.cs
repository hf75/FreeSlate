namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    sealed partial class FontChecks
    {
        // ISO 32000-1 Table 125 and ISO 32000-2 Table 123. Class names
        // depend on the character collection, not the current CMap name.
        // Leave unlisted collections (including Identity) to their owners.
        bool KnownClass(Collection? collection,string name)
        {
            if (collection is not { Registry:"Adobe" } ros) return true;
            bool shared = name is "Alphabetic" or "Dingbats";
            bool common = shared || name is "Generic" or "HRoman" or "HRomanRot" or "Kana" or "Proportional" or "ProportionalRot";
            return ros.Ordering switch
            {
                "GB1" or "CNS1" => common || name == "Hanzi",
                "Japan1" => common || name is "AlphaNum" or "DingbatsRot" or "GenericRot" or "HKana" or "HKanaRot"
                    or "Kanji" or "Ruby",
                "Japan2" => shared || name == "HojoKanji",
                "Korea1" => common || name is "Hangul" or "Hanja",
                "KR" when file.Version == "2.0" => common || name is "Hangul" or "Hanja",
                _ => true
            };
        }

        // FD overrides are descriptor subsets. They can occur earlier in
        // the file than the font that references them. Delay the orphan
        // descriptor pass until all referenced classes have been identified.
        readonly HashSet<Dict> overrides = [];
        public void Standalone(Dict descriptor)
        {
            if (!overrides.Contains(descriptor)) Descriptor(descriptor);
        }

        void ClassMetrics(Dict font,Dict descriptor,object entry)
        {
            if (entry is not Dict { Stream:null } classes)
            {
                Error(descriptor,"9.8.3.3","classes","FD must be a dictionary of per-class descriptor overrides.");
                return;
            }
            var system = SystemInfo(font);
            Charge(classes.Count);
            foreach (var (name,reference) in classes)
            {
                var value = file.Resolve(reference);
                if (value == null) continue;
                if (name.Length == 0 || !KnownClass(system,name))
                    Error(descriptor,"9.8.3.3","className","Invalid glyph class for this character collection.");
                if (value is not Dict { Stream:null } subset)
                {
                    Error(descriptor,"9.8.3.3","classes","A glyph-class override must be a descriptor dictionary.");
                    continue;
                }
                if (!overrides.Add(subset)) continue;
                Charge(subset.Count);
                // EC3 #5. The descriptor examples retain identification
                // fields and flags. No new program or CID descriptor belongs
                // in the subset. A class need only specify the changed metrics.
                bool badKey = false, badMetric = false;
                foreach (var (key,raw) in subset)
                {
                    if (file.Resolve(raw) is not { } item) continue;
                    bool valid;
                    switch (key)
                    {
                        case "Type": valid = item is "FontDescriptor"; break;
                        case "FontName": valid = item is string { Length: >0 }; break;
                        case "Flags":
                            valid = file.IsInteger(item) && item is >= 0.0 and <= 4294967295.0 &&
                                ((uint)(double)item & ~0x7006fu) == 0 && ((uint)(double)item & 36) != 36;
                            break;
                        case "FontBBox": valid = Numbers(item,4); break;
                        case "Descent": valid = Descent(item); break;
                        case "StemH" or "StemV": valid = item is >= 0.0; break;
                        case "ItalicAngle" or "Ascent" or "Leading" or "CapHeight" or "XHeight" or
                             "AvgWidth" or "MaxWidth" or "MissingWidth": valid = item is double; break;
                        default: badKey = true; continue;
                    }
                    if (!valid) badMetric = true;
                }
                var owner = subset.Number == null ? descriptor : subset;
                if (badKey)
                    Error(owner,"9.8.3.3","classKey","A class descriptor may override metrics only.");
                if (badMetric)
                    Error(owner,"9.8.3.3","classMetric","Invalid value in a class descriptor.");
            }
        }
    }
}
