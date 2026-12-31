using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>
/// The texts the cells of a workbook share, each once, and their records (sharedStrings.bin, [MS-XLSB] 2.1.7.48); and
/// texts with runs and phonetic text as records hold them, which name their fonts among those of the styles.
/// </summary>
sealed class TextRecords(StyleRecords styles, Stylesheet formats)
{
    /// <summary>A text with runs, and the cell format its first run and the ones that say nothing of their font take theirs from.</summary>
    readonly record struct Rich(string Text, string Markup, int Font);

    readonly Dictionary<string, int> plain = new(StringComparer.Ordinal);
    readonly Dictionary<Rich, int> rich = [];
    readonly RecordWriter records = new(16384);
    int count, uses;

    /// <summary>Whether any cell has a text.</summary>
    public bool Any => count > 0;

    /// <summary>The place of a cell's text, a string or a <see cref="RichText"/>, among the workbook's.</summary>
    /// <param name="item">The text.</param>
    /// <param name="style">The number of the cell's format.</param>
    public int Place(object item, int style)
    {
        uses++;
        if (item is string text)
        {
            ref var place = ref System.Runtime.InteropServices.CollectionsMarshal.GetValueRefOrAddDefault(plain, text, out var there);
            if (!there)
            {
                place = count++;
                records.Begin(Brt.SSTItem).U8(0).Text(Openable.Text(text)).End();
            }
            return place;
        }
        var runs = (RichText)item;
        var format = formats.CellFormat(style);
        // The cell's font counts only where a run stands in it; a text that has only phonetic text is one for all cells.
        var key = new Rich(runs.Text, runs.Markup, runs.Markup.Contains("<r>", StringComparison.Ordinal) ? format.FontId : 0);
        if (!rich.TryGetValue(key, out var known))
        {
            rich.Add(key, known = count++);
            records.Begin(Brt.SSTItem);
            Put(records, runs, format);
            records.End();
        }
        return known;
    }

    /// <summary>The part of the texts.</summary>
    public byte[] Write()
    {
        var part = new RecordWriter(records.Count + 64);
        part.Begin(Brt.BeginSst).I32(uses).I32(count).End();
        part.Bytes(records.Written);
        part.Empty(Brt.EndSst);
        return part.ToArray();
    }

    /// <summary>Writes a text: what it has besides its characters, the characters, its runs, its phonetic text (RichStr).</summary>
    /// <param name="output">The record.</param>
    /// <param name="item">The text, a string or a <see cref="RichText"/>.</param>
    /// <param name="cell">The format of the cell it stands in.</param>
    /// <param name="fonts">Gives the number of the font a run's properties say, where that is none of the workbook's.</param>
    public void Put(RecordWriter output, object item, CellFormat cell, Func<XElement?, int>? fonts = null)
    {
        if (item is not RichText { Markup: var markup } text)
        {
            output.U8(0).Text((string)item);
            return;
        }
        List<XElement> elements;
        try
        {
            elements = [.. XElement.Parse("<root>" + markup + "</root>", LoadOptions.PreserveWhitespace).Elements()];
        }
        catch (XmlException)
        {
            output.U8(0).Text(text.Text);
            return;
        }
        Put(output, elements, text.Text, cell, fonts);
    }

    /// <summary>Writes a text from the children of its element (si, is, or a comment's text).</summary>
    /// <param name="output">The record.</param>
    /// <param name="elements">Its texts and runs, and the phonetic ones.</param>
    /// <param name="whole">Its characters, where they are known.</param>
    /// <param name="cell">The format of the cell it stands in.</param>
    /// <param name="fonts">Gives the number of the font a run's properties say, where that is none of the workbook's.</param>
    public void Put(RecordWriter output, List<XElement> elements, string? whole, CellFormat cell, Func<XElement?, int>? fonts = null)
    {
        var characters = new StringBuilder();
        var runs = new List<(int At, int Font)>();
        foreach (var element in elements)
        {
            if (element.Name.LocalName == "t")
                characters.Append(Text(element, whole != null));
            else if (element.Name.LocalName == "r" && Child(element, "t") is { } part)
            {
                // The first characters stand in the cell's font until a run says another; those of a later run without properties again.
                // A run without characters counts only behind the last ones, for what is typed there.
                var properties = Child(element, "rPr");
                if (runs.Count > 0 && runs[^1].At == characters.Length)
                    runs.RemoveAt(runs.Count - 1);
                if (characters.Length > 0 || properties != null)
                    runs.Add((characters.Length, fonts != null ? fonts(properties) : styles.Font(properties, cell)));
                characters.Append(Text(part, whole != null));
            }
        }
        var text = characters.ToString();
        if (whole != null && text != whole)
            text = whole;
        var phonetic = new StringBuilder();
        var above = new List<(int First, int Base, int Length)>();
        foreach (var element in elements.Where(e => e.Name.LocalName == "rPh"))
        {
            var (start, end) = (Whole(element, "sb") ?? 0, Whole(element, "eb") ?? 0);
            if (start < 0 || end < start || end > 0xFFFF)
                continue;
            above.Add((phonetic.Length, start, end - start));
            foreach (var part in element.Elements().Where(e => e.Name.LocalName == "t"))
                phonetic.Append(XString.Decode(part.Value));
        }
        var look = elements.Find(e => e.Name.LocalName == "phoneticPr");
        output.U8((runs.Count > 0 ? 1 : 0) | (above.Count > 0 || look != null ? 2 : 0)).Text(text);
        if (runs.Count > 0)
        {
            output.I32(runs.Count);
            foreach (var (at, font) in runs)
                output.U16(at).U16(font);
        }
        if (above.Count == 0 && look == null)
            return;
        // How phonetic text looks stands once behind its runs, not in each as [MS-XLSB] 2.5.103 has it (measured: "02000000 0000 0700 0100
        // 0200 0800 0100 0100 3500" for two runs in font 1); texts without any have it as well.
        output.Text(phonetic.ToString()).I32(above.Count);
        foreach (var (first, at, length) in above)
            output.U16(first).U16(at).U16(length);
        output.U16(Whole(look, "fontId") ?? 0).U16(Look(look) | 0x30);
    }

    /// <summary>Which characters phonetic text is shown with, and how it stands above the text.</summary>
    static int Look(XElement? properties) =>
        ((string?)properties?.Attribute("type") switch { "halfwidthKatakana" => 0, "Hiragana" => 2, "noConversion" => 3, _ => 1 })
        | ((string?)properties?.Attribute("alignment") switch { "noControl" => 0, "center" => 2, "distributed" => 3, _ => 1 }) << 2;

    /// <summary>The characters of an element t: it loses the blanks around them unless it says that they are to stay.</summary>
    static string Text(XElement element, bool cut)
    {
        var text = element.Value;
        if (cut && (string?)element.Attribute(XNamespace.Xml + "space") != "preserve")
            text = text.Trim(' ', '\t', '\r', '\n');
        return XString.Decode(text);
    }

    static XElement? Child(XElement element, string name) => element.Elements().FirstOrDefault(e => e.Name.LocalName == name);

    static int? Whole(XElement? element, string name) =>
        int.TryParse((string?)element?.Attribute(name), NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value : null;
}
