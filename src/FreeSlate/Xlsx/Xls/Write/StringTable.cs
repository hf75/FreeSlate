using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Xls;

/// <summary>The texts of the workbook's cells as the shared strings of a BIFF8 file (SST), each once, with their runs in other fonts and their phonetic text.</summary>
sealed class StringTable(Stylesheet styles, StyleTable formats)
{
    /// <summary>The most characters a cell holds.</summary>
    const int Longest = 32_767;

    sealed record Item(string Text, (int Start, int Font)[] Runs, byte[]? Phonetic);

    /// <summary>Tells texts apart: strings by their characters, texts with runs by what they are written as.</summary>
    sealed class Same : IEqualityComparer<object>
    {
        public new bool Equals(object? a, object? b) => ReferenceEquals(a, b)
            || a is string x && b is string y && x == y
            || a is RichText r && b is RichText q && r.Text == q.Text && r.Markup == q.Markup;

        public int GetHashCode(object item) => item is RichText rich ? rich.Text.GetHashCode() ^ 1 : item.GetHashCode();
    }

    readonly Dictionary<object, int> places = new(new Same());
    readonly List<Item> items = [];
    int references;

    public int Count => items.Count;

    /// <summary>The place of a cell's text, a string or a <see cref="RichText"/>, among the file's; a run that names no font has the one given.</summary>
    public int Place(object text, CellFont font)
    {
        references++;
        if (places.TryGetValue(text, out var place))
            return place;
        places[text] = place = items.Count;
        items.Add(text is RichText rich ? Read(rich, font) : new Item(Cut((string)text), [], null));
        return place;
    }

    static string Cut(string text) => text.Length > Longest ? text[..Longest] : text;

    Item Read(RichText rich, CellFont font)
    {
        var text = Cut(rich.Text);
        var runs = new List<(int Start, int Font)>();
        var at = 0;
        // The first characters stand in the cell's own font until a run says another.
        var last = formats.Font(font);
        foreach (var run in rich.Runs(font, styles.DefaultFont))
        {
            var number = formats.Font(run.Font);
            if (at < text.Length && run.Text.Length > 0 && (number != last || runs.Count > 0 && number != runs[^1].Font))
                runs.Add((at, number));
            last = number;
            at += run.Text.Length;
        }
        return new Item(text, [.. runs], Phonetic(rich, text));
    }

    /// <summary>The phonetic text of a text ([MS-XLS] 2.5.109 ExtRst); null where it has none.</summary>
    byte[]? Phonetic(RichText rich, string text)
    {
        if (!rich.Markup.Contains("rPh", StringComparison.Ordinal) && !rich.Markup.Contains("phoneticPr", StringComparison.Ordinal))
            return null;
        XElement root;
        try
        {
            root = XElement.Parse("<root>" + rich.Markup + "</root>", LoadOptions.PreserveWhitespace);
        }
        catch (XmlException)
        {
            return null;
        }
        var characters = new System.Text.StringBuilder();
        var runs = new List<(int First, int Base, int Count)>();
        foreach (var run in root.Elements().Where(e => e.Name.LocalName == "rPh"))
        {
            var (start, end) = (Whole(run, "sb") ?? 0, Whole(run, "eb") ?? 0);
            if (start < 0 || end < start || end > text.Length || runs.Count > 0 && start <= runs[^1].Base)
                continue;
            runs.Add((characters.Length, start, end - start));
            foreach (var part in run.Elements().Where(e => e.Name.LocalName == "t"))
                characters.Append(XString.Decode(part.Value));
        }
        if (characters.Length > Longest)
            return null;
        var properties = root.Elements().FirstOrDefault(e => e.Name.LocalName == "phoneticPr");
        if (runs.Count == 0)
        {
            // How phonetic text would be shown, without any.
            if (properties == null)
                return null;
            return new BiffWriter().U16(1).U16(12).U16(PhoneticFont(properties)).U16(PhoneticLook(properties)).Zeros(8).ToArray();
        }
        // One that stands above the whole text says no places (as Excel writes it).
        if (runs is [(_, 0, var all)] && all == text.Length)
            runs.Clear();
        var output = new BiffWriter();
        output.U16(1).U16(4 + 4 + 2 + 2 * characters.Length + 6 * runs.Count);
        output.U16(PhoneticFont(properties)).U16(PhoneticLook(properties));
        output.U16(runs.Count).U16(characters.Length).WideText(characters.ToString());
        foreach (var (first, at, count) in runs)
            output.U16(first).U16(at).U16(count);
        return output.ToArray();
    }

    /// <summary>The number of the font phonetic text is shown in.</summary>
    public int PhoneticFont(XElement? properties) =>
        Whole(properties, "fontId") is { } font && (uint)font < (uint)styles.Fonts.Count ? formats.Font(styles.Fonts[font]) : 0;

    /// <summary>Which characters phonetic text is shown with and how it stands above the text ([MS-XLS] 2.5.201 Phs).</summary>
    public static int PhoneticLook(XElement? properties)
    {
        var type = (string?)properties?.Attribute("type") switch { "halfwidthKatakana" => 0, "Hiragana" => 2, "noConversion" => 3, _ => 1 };
        var alignment = (string?)properties?.Attribute("alignment") switch { "noControl" => 0, "center" => 2, "distributed" => 3, _ => 1 };
        // Excel sets the two bits behind them, too, which the format leaves open.
        return type | alignment << 2 | 0x30;
    }

    static int? Whole(XElement? element, string name) =>
        int.TryParse((string?)element?.Attribute(name), NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value : null;

    /// <summary>
    /// Writes the texts and where every so many of them begin, for programs that look one up. A text may go on in the next
    /// record: between two characters, where the next record says anew how they are stored, and between two runs. How it is
    /// read aloud begins a record where it would not fit whole: Excel opens no file in which its first bytes are parted (measured).
    /// </summary>
    /// <param name="output">The stream.</param>
    /// <param name="offset">What is to be added to the places in it, for the places in the file.</param>
    public void Write(BiffWriter output, int offset)
    {
        var group = Math.Max(items.Count / 128 + 1, 8);
        var places = new List<(int Place, int Within)>();
        output.Begin(Rt.Sst);
        output.I32(references).I32(items.Count);
        void Need(int count)
        {
            if (output.Room < count)
                output.Next();
        }
        for (var i = 0; i < items.Count; i++)
        {
            var (text, runs, phonetic) = items[i];
            var wide = !BiffWriter.IsNarrow(text);
            Need(3 + (runs.Length > 0 ? 2 : 0) + (phonetic != null ? 4 : 0));
            if (i % group == 0)
                places.Add((offset + output.Length, output.Size + 4));
            output.U16(text.Length).U8((wide ? 1 : 0) | (phonetic != null ? 4 : 0) | (runs.Length > 0 ? 8 : 0));
            if (runs.Length > 0)
                output.U16(runs.Length);
            if (phonetic != null)
                output.I32(phonetic.Length);
            for (var at = 0; at < text.Length;)
            {
                var size = wide ? 2 : 1;
                if (output.Room < size)
                {
                    output.Next();
                    output.U8(wide ? 1 : 0);
                }
                var take = Math.Min(text.Length - at, output.Room / size);
                output.Characters(text.AsSpan(at, take), wide);
                at += take;
            }
            foreach (var (start, font) in runs)
            {
                Need(4);
                output.U16(start).U16(font);
            }
            for (var at = 0; phonetic != null && at < phonetic.Length;)
            {
                Need(Math.Min(phonetic.Length - at, BiffWriter.Largest));
                var take = Math.Min(phonetic.Length - at, output.Room);
                output.Bytes(phonetic.AsSpan(at, take));
                at += take;
            }
        }
        output.End();
        output.Begin(Rt.ExtSst).U16(group);
        foreach (var (place, within) in places)
            output.I32(place).U16(within).U16(0);
        output.End();
    }
}
