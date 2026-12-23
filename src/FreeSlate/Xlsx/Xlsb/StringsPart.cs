using System.Globalization;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>
/// The shared strings part ([MS-XLSB] 2.1.7.48) as the sharedStrings.xml Excel writes for it, and the rich strings
/// (RichStr) of cells and comments as the markup of their runs and phonetic runs.
/// </summary>
static class StringsPart
{
    public static byte[] ToXml(byte[] part, IReadOnlyList<string> runFonts, Diagnostics diagnostics)
    {
        var xml = new Markup();
        xml.Start("sst").Attr("xmlns", "http://schemas.openxmlformats.org/spreadsheetml/2006/main");
        var reader = new RecordReader(part);
        while (reader.Read())
        {
            var data = reader.Data;
            switch (reader.Type)
            {
                case Brt.BeginSst:
                    xml.Attr("count", data.U32()).Attr("uniqueCount", data.U32());
                    break;
                case Brt.SSTItem:
                    xml.Start("si");
                    RichText(xml, ref data, runFonts);
                    xml.End();
                    break;
                case Brt.EndSst:
                case Brt.FRTBegin:
                case Brt.FRTEnd:
                    break;
                default:
                    diagnostics.Skipped("sharedStrings", reader.Type);
                    break;
            }
        }
        return xml.ToArray();
    }

    /// <summary>
    /// A RichStr as the content of si or is: the text alone, or its runs each with its font's properties; then the
    /// phonetic runs and their properties.
    /// </summary>
    public static void RichText(Markup xml, ref Fields data, IReadOnlyList<string> runFonts)
    {
        var flags = data.U8();
        var text = data.Text();
        var runs = new List<(int At, int Font)>();
        if ((flags & 1) != 0)
        {
            var count = data.Count(4);
            for (var i = 0; i < count; i++)
                runs.Add((data.U16(), data.U16()));
        }
        string? phonetic = null;
        var phonetics = new List<(int First, int Base, int Length)>();
        var look = (Font: 0, Kinds: 0);
        if ((flags & 2) != 0)
        {
            // Font and look stand once behind the runs, whatever [MS-XLSB] 2.5.103 says of ten bytes for each.
            phonetic = data.Text();
            var count = data.Count(6);
            for (var i = 0; i < count; i++)
                phonetics.Add((data.U16(), data.U16(), data.U16()));
            look = (data.U16(), data.U16());
        }
        if (runs.Count == 0)
            xml.TextElement("t", text);
        else
        {
            if (runs[0].At > 0)
                xml.Start("r").TextElement("t", text[..Math.Min(runs[0].At, text.Length)]).End();
            for (var i = 0; i < runs.Count; i++)
            {
                var start = Math.Min(runs[i].At, text.Length);
                var end = i + 1 < runs.Count ? Math.Min(runs[i + 1].At, text.Length) : text.Length;
                if (end < start)
                    end = start;
                xml.Start("r");
                if (runs[i].Font < runFonts.Count)
                    xml.Start("rPr").Raw(runFonts[runs[i].Font]).End();
                xml.TextElement("t", text[start..end]).End();
            }
        }
        if (phonetic == null)
            return;
        for (var i = 0; i < phonetics.Count; i++)
        {
            var (first, at, length) = phonetics[i];
            var next = i + 1 < phonetics.Count ? phonetics[i + 1].First : phonetic.Length;
            if (length == 0 && next <= first)
                continue;
            var start = Math.Min(first, phonetic.Length);
            var end = Math.Clamp(next, start, phonetic.Length);
            xml.Start("rPh").Attr("sb", at).Attr("eb", at + length).TextElement("t", phonetic[start..end]).End();
        }
        xml.Start("phoneticPr").Attr("fontId", look.Font);
        var type = look.Kinds & 3;
        var alignment = (look.Kinds >> 2) & 3;
        if (type != 1)
            xml.Attr("type", type switch { 0 => "halfwidthKatakana", 2 => "Hiragana", _ => "noConversion" });
        if (alignment != 1)
            xml.Attr("alignment", alignment switch { 0 => "noControl", 2 => "center", _ => "distributed" });
        xml.End();
    }

    /// <summary>The text of a RichStr alone.</summary>
    public static string Text(ref Fields data)
    {
        var flags = data.U8();
        var text = data.Text();
        if ((flags & 1) != 0)
            data.Skip(data.Count(4) * 4);
        if ((flags & 2) != 0)
        {
            data.Text();
            data.Skip(data.Count(6) * 6 + 4);
        }
        return text;
    }

    internal static string Number(int value) => value.ToString(CultureInfo.InvariantCulture);
}
