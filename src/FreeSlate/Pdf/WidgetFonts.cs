using System.Globalization;
using System.Text;
using FreeSlate.Html;
using static FreeSlate.Pdf.WidgetPath;

namespace FreeSlate.Pdf;

// Reuse the actual resource and original character code when the field's
// font can encode the character. For a fallback glyph, retain its outline,
// horizontal advance and Unicode mapping as an uncoloured Type 3 glyph.
// Never replace a font already used by the non-variable part of an AP.
sealed class WidgetFonts(PdfFile file,ObjectPlan objects,Dict resources)
{
    readonly Dictionary<PdfFont,string> names = [];
    readonly Dictionary<(PdfFont Font,string Text),(string Font,string Hex)> encoded = [];
    readonly List<GlyphSet> subsets = [];
    int next;

    string Register(object font)
    {
        string key;
        do key = "FS"+(++next).ToString(CultureInfo.InvariantCulture); while (resources.ContainsKey(key));
        resources[key] = font;
        return PdfFile.PdfName(key);
    }

    internal (string Font,string Hex) Encode(PdfFont font,PdfFont.Letter glyph)
    {
        if (glyph.CodeLength is >0 and <=4 && font.Definition.Get("Subtype") != null)
        {
            if (!names.TryGetValue(font,out var resource))
            {
                var existing = resources.FirstOrDefault(e => file.Dictionary(e.Value) == font.Definition);
                if (existing.Key != null) resource = PdfFile.PdfName(existing.Key);
                else resource = Register(font.Definition.Number != null ? file.ReferenceTo(font.Definition) : objects.Add(font.Definition));
                names[font] = resource;
            }
            return (resource,glyph.Code.ToString($"X{2*glyph.CodeLength}",CultureInfo.InvariantCulture));
        }
        var key = (font,glyph.Text);
        if (encoded.TryGetValue(key,out var saved)) return saved;
        if (encoded.Count >= 65536) throw new InvalidDataException("PDF field fallback glyph limit.");
        if (subsets.LastOrDefault() is not { Count:<255 } set)
        {
            var definition = new Dict();
            set = new(objects,Register(objects.Add(definition)),definition);
            subsets.Add(set);
        }
        return encoded[key] = set.Add(glyph);
    }

    internal void Finish()
    {
        if (subsets.Count==0) return;
        bool tagged=file.Resolve(file.Dictionary(file.Catalog.Get("MarkInfo"))?.Get("Marked")) is true;
        foreach (var set in subsets) set.Finish(tagged);
    }

    sealed class GlyphSet(ObjectPlan plan,string resource,Dict font)
    {
        readonly List<string> characters = [];
        readonly List<object> widths = [];
        readonly List<object> codes = [1];
        readonly Dict procedures = new();
        readonly double[] box = [0,0,0,0];
        internal int Count => characters.Count;

        internal (string,string) Add(PdfFont.Letter g)
        {
            var body = new StringBuilder();
            double unit = 1000/g.Em;
            var bounds = WidgetPath.Emit(body,g.Path,Matrix.Scale(unit,-unit));
            if (body.Length > 0) body.Append("f\n");
            double width = g.Width*1000;
            for (int i = 0; i < 4; i++) box[i] = i < 2 ? Math.Min(box[i],bounds[i]) : Math.Max(box[i],bounds[i]);
            string d1 = N(width)+" 0 "+string.Join(" ",bounds.Select(N))+" d1\n";
            characters.Add(Convert.ToHexString(Encoding.BigEndianUnicode.GetBytes(g.Text)));
            string code = Count.ToString("X2",CultureInfo.InvariantCulture);
            string id = "g"+code;
            procedures[id] = plan.Add(new Dict { Stream = Encoding.ASCII.GetBytes(d1+body) });
            codes.Add(id);
            widths.Add(width);
            return (resource,code);
        }

        internal void Finish(bool tagged)
        {
            var map = new StringBuilder("/CIDInit /ProcSet findresource begin\n12 dict begin\nbegincmap\n"+
                "/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def\n"+
                "/CMapName /FreeSlateWidget def\n/CMapType 2 def\n1 begincodespacerange\n<00> <FF>\nendcodespacerange\n");
            for (int start = 0; start < Count; start += 100)
            {
                int n = Math.Min(100,Count-start);
                map.Append(CultureInfo.InvariantCulture,$"{n} beginbfchar\n");
                for (int i = start; i < start+n; i++)
                    map.Append(CultureInfo.InvariantCulture,$"<{i+1:X2}> <{characters[i]}>\n");
                map.Append("endbfchar\n");
            }
            map.Append("endcmap\nCMapName currentdict /CMap defineresource pop\nend\nend\n");
            font["Type"] = "Font";
            font["Subtype"] = "Type3";
            font["FontBBox"] = box.Cast<object>().ToArray();
            font["FontMatrix"] = new object[] { .001,0,0,.001,0,0 };
            font["CharProcs"] = procedures;
            font["Encoding"] = new Dict { ["Type"] = "Encoding",["Differences"] = codes.ToArray() };
            font["FirstChar"] = 1;
            font["LastChar"] = Count;
            font["Widths"] = plan.Add(widths.ToArray());
            if (tagged)
            {
                // These synthetic glyphs have private names and may come
                // from several faces. Describe the generated font itself.
                var descriptor = new Dict
                {
                    ["Type"]="FontDescriptor",["Flags"]=4,["ItalicAngle"]=0,
                    ["FontName"]="FreeSlateWidget"+plan.Size.ToString(CultureInfo.InvariantCulture),
                    ["FontFamily"]="FreeSlate Widget"u8.ToArray(),
                    ["FontBBox"]=box.Cast<object>().ToArray(),
                    ["FontStretch"]="Normal",["FontWeight"]=400,["Ascent"]=box[3]
                };
                if (box[1]<0) descriptor["Descent"]=box[1];
                font["FontDescriptor"]=plan.Add(descriptor);
            }
            font["Resources"] = new Dict();
            font["ToUnicode"] = plan.Add(new Dict { Stream = Encoding.ASCII.GetBytes(map.ToString()) });
        }
    }
}
