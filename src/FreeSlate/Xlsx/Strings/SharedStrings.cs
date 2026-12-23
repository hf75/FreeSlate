using System.Runtime.CompilerServices;
using System.Text;
using System.Xml;

namespace FreeSlate.Xlsx.Strings;

/// <summary>
/// The workbook's table of texts (the shared strings part): cells of all sheets name their text by its place in the
/// table. A text is a string or a RichText; cells hold the table's own objects, so a text stays one object however many
/// cells show it. Saved, the table keeps its entries where they are (sheets that are not written anew still count on
/// them) and takes new texts at its end.
/// </summary>
sealed class SharedStrings
{
    readonly List<object> items = [];

    /// <summary>The place of each of the table's objects, made when the first sheet is written.</summary>
    Dictionary<object, int>? places;

    /// <summary>The places of texts by their characters: a new text that equals one of the table takes its place.</summary>
    Dictionary<string, int>? byText;

    /// <summary>The number of entries the part had when it was read.</summary>
    int loaded;

    /// <summary>The namespace of the part's elements, and whether the part writes them with a prefix.</summary>
    string space = "";
    bool prefixed;

    public int Count => items.Count;

    public object this[int index] => items[index];

    /// <summary>Whether texts were added since the part was read.</summary>
    public bool Changed => items.Count > loaded;

    public static SharedStrings Read(byte[]? bytes)
    {
        var strings = new SharedStrings();
        if (bytes == null)
            return strings;
        using var reader = XmlReader.Create(new MemoryStream(bytes, false), XmlOut.Document);
        reader.MoveToContent();
        (strings.space, strings.prefixed) = (reader.NamespaceURI, reader.Prefix.Length > 0);
        if (reader.IsEmptyElement)
            return strings;
        reader.Read();
        while (!reader.EOF && reader.Depth > 0)
        {
            if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "si")
                strings.items.Add(RichText.Read(reader));
            else if (reader.NodeType == XmlNodeType.Element)
                reader.Skip();
            else
                reader.Read();
        }
        strings.loaded = strings.items.Count;
        return strings;
    }

    /// <summary>The place of a text (a string or a RichText) in the table, added at its end where the table has none like it.</summary>
    public int Place(object text)
    {
        if (places == null)
        {
            places = new Dictionary<object, int>(items.Count, ReferenceEqualityComparer.Instance);
            byText = new Dictionary<string, int>(items.Count, StringComparer.Ordinal);
            for (var i = 0; i < items.Count; i++)
            {
                places.TryAdd(items[i], i);
                if (items[i] is string plain)
                    byText.TryAdd(plain, i);
            }
        }
        if (places.TryGetValue(text, out var place))
            return place;
        if (text is string characters && byText!.TryGetValue(characters, out place))
            return place;
        place = items.Count;
        items.Add(text);
        places[text] = place;
        if (text is string added)
            byText![added] = place;
        return place;
    }

    /// <summary>
    /// The part with the texts added since it was read: its bytes as they were up to the end of the table, the new
    /// entries before the closing tag, and the counts of the root taken away (they are optional, and would be wrong).
    /// A workbook without the part gets one in the namespace of the workbook's own elements.
    /// </summary>
    public byte[] Write(byte[]? original, string mainNamespace)
    {
        var output = new XmlOut();
        var (head, tail) = Split(original, mainNamespace);
        output.Raw(head);
        // Where the part writes its elements with a prefix, the new entries name their namespace themselves.
        var start = original != null && prefixed ? "<si xmlns=\"" + XmlOut.Escape(space, attribute: true) + "\">" : "<si>";
        for (var i = loaded; i < items.Count; i++)
        {
            output.Raw(start);
            if (items[i] is RichText rich)
                output.Raw(rich.Markup);
            else
                WriteText(output, (string)items[i]);
            output.Raw("</si>");
        }
        output.Raw(tail);
        return output.ToArray();
    }

    internal static void WriteText(XmlOut output, string text)
    {
        var encoded = XString.Encode(text);
        output.Raw(HasBlanks(encoded) ? "<t xml:space=\"preserve\">" : "<t>").Text(encoded).Raw("</t>");
    }

    /// <summary>Whether a text has blanks at its ends, line breaks or tabs, which are kept only where the markup says so.</summary>
    internal static bool HasBlanks(string encoded) => encoded.Length > 0 && (char.IsWhiteSpace(encoded[0]) || char.IsWhiteSpace(encoded[^1])
        || encoded.AsSpan().IndexOfAny('\n', '\t') >= 0 || encoded.Contains("  ", StringComparison.Ordinal));

    /// <summary>The part's bytes before and after the place new entries go; a part of its own where there was none.</summary>
    static (string Head, string Tail) Split(byte[]? original, string mainNamespace)
    {
        var Empty = XmlOut.Declaration + "<sst xmlns=\"" + XmlOut.Escape(mainNamespace, attribute: true) + "\">";
        if (original == null)
            return (Empty, "</sst>");
        var text = XmlOut.Decode(original);
        var root = RootStart(text, out var rootEnd, out var selfClosing, out var name);
        if (root < 0)
            return (Empty, "</sst>");
        var start = StripCounts(text[root..rootEnd]);
        if (selfClosing)
            return (string.Concat(text.AsSpan(0, root), start.AsSpan(0, start.Length - 2), ">"), $"</{name}>" + text[rootEnd..]);
        var close = text.LastIndexOf("</" + name, StringComparison.Ordinal);
        if (close < 0)
            return (Empty, "</sst>");
        return (string.Concat(text.AsSpan(0, root), start, text.AsSpan(rootEnd, close - rootEnd)), text[close..]);
    }

    /// <summary>The root's start tag: where it begins and ends, its name as written, and whether it closes itself.</summary>
    static int RootStart(string text, out int end, out bool selfClosing, out string name)
    {
        (end, selfClosing, name) = (0, false, "");
        var at = 0;
        while (true)
        {
            at = text.IndexOf('<', at);
            if (at < 0 || at + 1 >= text.Length)
                return -1;
            if (text[at + 1] is '?' or '!')
            {
                at = text.IndexOf('>', at) + 1;
                if (at == 0)
                    return -1;
                continue;
            }
            break;
        }
        end = text.IndexOf('>', at) + 1;
        if (end == 0)
            return -1;
        selfClosing = text[end - 2] == '/';
        var nameEnd = at + 1;
        while (nameEnd < end && !char.IsWhiteSpace(text[nameEnd]) && text[nameEnd] is not ('>' or '/'))
            nameEnd++;
        name = text[(at + 1)..nameEnd];
        return at;
    }

    static string StripCounts(string start)
    {
        foreach (var attribute in (ReadOnlySpan<string>)[" count=\"", " uniqueCount=\""])
        {
            var at = start.IndexOf(attribute, StringComparison.Ordinal);
            if (at < 0)
                continue;
            var close = start.IndexOf('"', at + attribute.Length);
            if (close > 0)
                start = start.Remove(at, close + 1 - at);
        }
        return start;
    }
}
