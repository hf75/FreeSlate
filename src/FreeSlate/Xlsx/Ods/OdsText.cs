using System.Globalization;
using System.Text;
using System.Xml;

namespace FreeSlate.Xlsx.Ods;

/// <summary>
/// The text of a paragraph (text:p) as a cell holds it (ODF 1.3 part 3, 6.1.2): white space of the markup collapsed
/// to single blanks and taken away at the paragraph's ends, the blanks, tabs and line breaks written as elements of
/// their own (text:s, text:tab, text:line-break) kept, spans with their text styles, the targets of links.
/// LibreOffice takes nothing away in cells: it reads white space as it stands, a new line of the markup as one of the text,
/// and writes blanks at the end of a text and several in a row that way (measured).
/// </summary>
static class OdsText
{
    /// <summary>The most characters a paragraph is read to: a cell holds 32,767.</summary>
    const int MaxLength = 1 << 20;

    /// <summary>What stands before the style of a run that is the text of a link, where the white space stays as written: LibreOffice gives links a look of their own.</summary>
    public const char Link = '\u0001';

    /// <summary>Reads the paragraph the reader stands on and moves behind it.</summary>
    /// <param name="asWritten">
    /// Whether the white space stays as the markup has it, line breaks as line breaks. LibreOffice does so in cells (measured with
    /// 26.8), against the standard, and itself writes blanks as they are where a cell has several paragraphs or a link.
    /// </param>
    public static OdsParagraph Paragraph(XmlReader reader, bool asWritten = false)
    {
        var paragraph = new OdsParagraph();
        var characters = new List<(char C, bool Kept, string? Style)>();
        var (depthOfLink, outside, spaced) = (0, false, false);
        if (reader.IsEmptyElement)
        {
            reader.Read();
            return paragraph;
        }
        var depth = reader.Depth;
        var styles = new Stack<string?>();
        styles.Push(null);
        var ends = new Stack<int>();
        reader.Read();
        while (!reader.EOF && reader.Depth > depth)
        {
            switch (reader.NodeType)
            {
                case XmlNodeType.Text or XmlNodeType.Whitespace or XmlNodeType.SignificantWhitespace or XmlNodeType.CDATA:
                    outside |= depthOfLink == 0 && !string.IsNullOrWhiteSpace(reader.Value);
                    spaced = asWritten && depthOfLink > 0 && reader.Value.EndsWith(' ');
                    // A carriage return said by its number begins a line as well, one with a line feed behind it a single one (measured).
                    foreach (var c in asWritten ? reader.Value.Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n') : reader.Value)
                    {
                        // A tab within a link is one: as an element LibreOffice would leave it out there (see the writer).
                        if (characters.Count < MaxLength)
                            characters.Add((c, asWritten || c == '\t' && depthOfLink > 0, styles.Peek()));
                    }
                    reader.Read();
                    break;
                case XmlNodeType.Element:
                    if (reader.NamespaceURI != OdsNs.Text)
                    {
                        // Annotations and frames within the text are not the cell's text.
                        reader.Skip();
                        break;
                    }
                    switch (reader.LocalName)
                    {
                        case "s":
                            var count = int.TryParse(reader.GetAttribute("c", OdsNs.Text), NumberStyles.Integer, CultureInfo.InvariantCulture, out var n) ? Math.Clamp(n, 1, MaxLength) : 1;
                            // Behind the blanks of a link that stand as they are these are the same once more, for the programs that make one of several (see the writer).
                            for (var i = 0; i < count && !spaced && characters.Count < MaxLength; i++)
                                characters.Add((' ', true, styles.Peek()));
                            spaced = false;
                            reader.Skip();
                            break;
                        case "tab":
                            if (characters.Count < MaxLength)
                                characters.Add(('\t', true, styles.Peek()));
                            reader.Skip();
                            break;
                        case "line-break":
                            if (characters.Count < MaxLength)
                                characters.Add(('\n', true, styles.Peek()));
                            reader.Skip();
                            break;
                        case "note" or "ruby-text" or "bookmark" or "bookmark-start" or "bookmark-end" or "reference-mark" or "soft-page-break":
                            reader.Skip();
                            break;
                        default:
                            // A span, a link, a field: its content, with the style a span gives.
                            if (reader.LocalName == "a" && reader.GetAttribute("href", OdsNs.XLink) is { } href)
                                paragraph.Links.Add((href, reader.GetAttribute("title", OdsNs.Office)));
                            if (reader.IsEmptyElement)
                            {
                                reader.Read();
                                break;
                            }
                            styles.Push(reader.LocalName switch
                            {
                                "span" => reader.GetAttribute("style-name", OdsNs.Text) ?? styles.Peek(),
                                "a" when asWritten => Link + styles.Peek()?.TrimStart(Link),
                                _ => styles.Peek(),
                            });
                            if (reader.LocalName == "a" && depthOfLink == 0)
                                depthOfLink = reader.Depth;
                            ends.Push(reader.Depth);
                            reader.Read();
                            break;
                    }
                    break;
                case XmlNodeType.EndElement:
                    if (ends.Count > 0 && ends.Peek() == reader.Depth)
                    {
                        ends.Pop();
                        styles.Pop();
                        if (depthOfLink == reader.Depth)
                            depthOfLink = 0;
                    }
                    reader.Read();
                    break;
                default:
                    reader.Read();
                    break;
            }
        }
        if (reader.NodeType == XmlNodeType.EndElement)
            reader.Read();
        Collapse(characters, paragraph);
        paragraph.Linked = !outside && paragraph.Links.Count > 0;
        return paragraph;
    }

    /// <summary>White space of the markup as blanks, those at the ends taken away, a run of them as one; then the runs by style.</summary>
    static void Collapse(List<(char C, bool Kept, string? Style)> characters, OdsParagraph paragraph)
    {
        for (var i = 0; i < characters.Count; i++)
        {
            if (!characters[i].Kept && characters[i].C is '\t' or '\r' or '\n')
                characters[i] = (' ', false, characters[i].Style);
        }
        var (start, end) = (0, characters.Count);
        while (start < end && characters[start] is { Kept: false, C: ' ' })
            start++;
        while (end > start && characters[end - 1] is { Kept: false, C: ' ' })
            end--;
        var run = new StringBuilder();
        string? style = null;
        var previousBlank = false;
        for (var i = start; i < end; i++)
        {
            var (c, kept, own) = characters[i];
            var blank = !kept && c == ' ';
            if (blank && previousBlank)
                continue;
            previousBlank = blank;
            if (run.Length > 0 && own != style)
            {
                paragraph.Runs.Add((run.ToString(), style));
                run.Clear();
            }
            style = own;
            run.Append(c);
        }
        if (run.Length > 0)
            paragraph.Runs.Add((run.ToString(), style));
    }
}

/// <summary>The texts the cells share (xl/sharedStrings.xml): each text once, a text with formatted runs as its markup.</summary>
sealed class XlsxStrings
{
    readonly Dictionary<string, int> indexes = new(StringComparer.Ordinal);
    readonly List<string> items = [];
    int uses;

    public int Count => items.Count;

    /// <summary>The index of a plain text.</summary>
    public int Plain(string text) => Index("<si>" + Text(text) + "</si>");

    /// <summary>The index of a text written as runs (the markup of the runs inside si).</summary>
    public int Rich(string runs) => Index("<si>" + runs + "</si>");

    int Index(string item)
    {
        uses++;
        if (indexes.TryGetValue(item, out var index))
            return index;
        items.Add(item);
        return indexes[item] = items.Count - 1;
    }

    /// <summary>A text element, its blanks kept where it begins or ends with one or holds line breaks.</summary>
    public static string Text(string text)
    {
        var escaped = Escape(text);
        var preserve = text.Length > 0 && (char.IsWhiteSpace(text[0]) || char.IsWhiteSpace(text[^1]) || text.Contains('\n') || text.Contains('\t'));
        return preserve ? "<t xml:space=\"preserve\">" + escaped + "</t>" : "<t>" + escaped + "</t>";
    }

    /// <summary>A text for markup: what XML cannot hold written as Excel writes it (_x0001_).</summary>
    public static string Escape(string text)
    {
        var result = new StringBuilder(text.Length);
        for (var i = 0; i < text.Length; i++)
        {
            var c = text[i];
            switch (c)
            {
                case '&': result.Append("&amp;"); break;
                case '<': result.Append("&lt;"); break;
                case '>': result.Append("&gt;"); break;
                case '\r': result.Append("_x000D_"); break;
                case '_' when i + 6 < text.Length && text[i + 1] == 'x' && text[i + 6] == '_' && IsHex(text.AsSpan(i + 2, 4)):
                    result.Append("_x005F_");
                    break;
                default:
                    if (c < 0x20 && c is not '\t' and not '\n' || c is '\uFFFE' or '\uFFFF')
                        result.Append("_x").Append(((int)c).ToString("X4", CultureInfo.InvariantCulture)).Append('_');
                    else if (char.IsHighSurrogate(c) && i + 1 < text.Length && char.IsLowSurrogate(text[i + 1]))
                    {
                        result.Append(c).Append(text[i + 1]);
                        i++;
                    }
                    else if (char.IsSurrogate(c))
                        result.Append('\uFFFD');
                    else
                        result.Append(c);
                    break;
            }
        }
        return result.ToString();

        static bool IsHex(ReadOnlySpan<char> text)
        {
            foreach (var c in text)
            {
                if (!char.IsAsciiHexDigit(c))
                    return false;
            }
            return true;
        }
    }

    public byte[] Part()
    {
        var xml = new StringBuilder(XmlOut.Declaration)
            .Append("<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"").Append(uses.ToString(CultureInfo.InvariantCulture))
            .Append("\" uniqueCount=\"").Append(items.Count.ToString(CultureInfo.InvariantCulture)).Append("\">");
        foreach (var item in items)
            xml.Append(item);
        xml.Append("</sst>");
        return Encoding.UTF8.GetBytes(xml.ToString());
    }
}
