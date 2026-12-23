using System.Net;
using System.Text;

namespace FreeSlate.Xlsx.Queries;

/// <summary>An element of a web page, or a piece of its text.</summary>
sealed class PageNode
{
    /// <summary>The element's name in small letters; empty for a text.</summary>
    public required string Name { get; init; }

    public string Text { get; init; } = "";

    public Dictionary<string, string>? Attributes { get; init; }

    public List<PageNode> Children { get; } = [];

    public PageNode? Parent { get; private set; }

    public int Depth { get; private set; }

    public string? this[string attribute] => Attributes?.GetValueOrDefault(attribute);

    public void Add(PageNode child, int at = -1)
    {
        (child.Parent, child.Depth) = (this, Depth + 1);
        Children.Insert(at < 0 ? Children.Count : at, child);
    }
}

/// <summary>
/// The fonts a page has by the set of its characters, as Excel's settings for pages have them to begin with (asked; the
/// settings are the user's and stand in no file): the size of its text, null for that of the workbook's cells, which pages in
/// the sets of the west, the east of Europe and Greece have in spite of the setting (measured), and the font of text whose
/// letters are all as wide, with its size.
/// </summary>
readonly record struct PageFonts(double? Size, string Fixed, double FixedSize)
{
    public static PageFonts Of(string set) => set switch
    {
        "utf-8" or "utf8" or "utf-16" or "unicode" => new(10, "Arial Unicode MS", 10),
        "gb2312" or "gbk" or "gb18030" or "x-gbk" or "hz-gb-2312" => new(12, "SimSun", 12),
        "big5" or "big5-hkscs" => new(12, "MingLiU", 12),
        "shift_jis" or "shift-jis" or "x-sjis" or "sjis" or "windows-31j" or "euc-jp" or "iso-2022-jp" => new(11, "MS Gothic", 11),
        "euc-kr" or "ks_c_5601-1987" or "ks_c_5601" or "iso-2022-kr" => new(11, "DotumChe", 11),
        "iso-8859-15" => new(null, "Arial Unicode MS", 10),
        "windows-874" or "tis-620" or "iso-8859-11" => new(null, "Tahoma", 10),
        _ => new(null, "Courier New", 10),
    };
}

/// <summary>
/// Reads the text of a web page into its elements. Pages are written by hand and by bad programs: an element whose end nobody
/// wrote ends where one begins that cannot stand in it (a cell at the next cell, a paragraph at the next block), an end
/// without a beginning counts for nothing, and nothing ends a cell but its row and its table.
/// </summary>
static class PageReader
{
    /// <summary>How deep elements lie within each other at most; what lies deeper is taken for a sibling.</summary>
    const int MostDepth = 200;

    static readonly HashSet<string> Empty = ["area", "base", "basefont", "bgsound", "br", "col", "embed", "frame", "hr", "img", "input", "keygen", "link", "meta", "param", "source", "track", "wbr"];

    /// <summary>Elements that hold a text and no elements.</summary>
    static readonly HashSet<string> Raw = ["script", "style", "textarea", "title", "xmp", "noembed", "noframes"];

    /// <summary>Elements that begin a line of their own, which ends a paragraph before them.</summary>
    static readonly HashSet<string> Blocks =
    [
        "address", "article", "aside", "blockquote", "center", "dd", "details", "dir", "div", "dl", "dt", "fieldset", "figcaption", "figure", "footer", "form", "h1", "h2", "h3", "h4", "h5", "h6",
        "header", "hr", "li", "main", "menu", "nav", "ol", "p", "pre", "section", "summary", "table", "ul",
    ];

    static readonly HashSet<string> Cells = ["td", "th", "caption", "colgroup"], Rows = [.. Cells, "tr"], Bodies = [.. Rows, "tbody", "thead", "tfoot"];

    /// <summary>The parts of tables, which end with the table alone.</summary>
    static readonly HashSet<string> Parts = [.. Bodies, "table"];

    static readonly HashSet<string> Table = ["table"], Row = ["tr", "table"], Paragraph = ["p"], Item = ["li"], Items = ["ul", "ol", "menu", "dir", .. Parts], Term = ["dt", "dd"],
        Terms = ["dl", .. Parts], Option = ["option"], Options = ["select"];

    public static PageNode Read(string text, CancellationToken cancel)
    {
        var root = new PageNode { Name = "page" };
        var current = root;
        var (at, from) = (0, 0);
        while (at < text.Length)
        {
            var open = text.IndexOf('<', at);
            if (open < 0 || open + 1 >= text.Length)
                break;
            var sign = text[open + 1];
            if (!char.IsAsciiLetter(sign) && sign is not ('/' or '!' or '?'))
            {
                at = open + 1;
                continue;
            }
            cancel.ThrowIfCancellationRequested();
            Write(current, text[from..open]);
            if (text.AsSpan(open).StartsWith("<!--"))
                at = Behind(text, "-->", open + 4);
            else if (sign is '!' or '?')
                at = Behind(text, ">", open);
            else if (sign == '/')
            {
                at = Behind(text, ">", open);
                current = End(current, Name(text, open + 2));
            }
            else
            {
                var name = Name(text, open + 1);
                at = open + 1 + name.Length;
                var element = new PageNode { Name = name, Attributes = ReadAttributes(text, ref at, out var closed) };
                if (Begin(current, name) is { } parent)
                {
                    if (name is "td" or "th" && parent.Name != "tr")
                    {
                        var row = new PageNode { Name = "tr" };
                        parent.Add(row);
                        parent = row;
                    }
                    parent.Add(element);
                    current = parent;
                }
                if (Raw.Contains(name))
                {
                    var end = text.IndexOf("</" + name, at, StringComparison.OrdinalIgnoreCase);
                    end = end < 0 ? text.Length : end;
                    // The first line break behind the beginning is none of the text's.
                    element.Add(new PageNode { Name = "", Text = name is "script" or "style" ? text[at..end] : Decoded(text[at..end]) });
                    at = end >= text.Length ? end : Behind(text, ">", end);
                }
                else if (!Empty.Contains(name) && !(closed && name.Contains(':')) && element is { Parent: not null, Depth: < MostDepth })
                    current = element;
            }
            from = at;
        }
        Write(current, text[from..]);
        return root;
    }

    static int Behind(string text, string sign, int from) => from >= text.Length || text.IndexOf(sign, from, StringComparison.Ordinal) is not (>= 0 and var at) ? text.Length : at + sign.Length;

    static string Name(string text, int from)
    {
        var to = from;
        while (to < text.Length && !char.IsWhiteSpace(text[to]) && text[to] is not ('/' or '>'))
            to++;
        return text[from..to].ToLowerInvariant();
    }

    /// <summary>The attributes of an element, up to the end of its beginning.</summary>
    static Dictionary<string, string>? ReadAttributes(string text, ref int at, out bool closed)
    {
        var read = (Dictionary<string, string>?)null;
        closed = false;
        while (at < text.Length)
        {
            var sign = text[at];
            if (sign == '>')
            {
                at++;
                break;
            }
            if (sign == '/' || char.IsWhiteSpace(sign))
            {
                // Only elements of other languages (o:p) are closed so; for those of pages the slash means nothing.
                closed = sign == '/';
                at++;
                continue;
            }
            var from = at++;
            while (at < text.Length && !char.IsWhiteSpace(text[at]) && text[at] is not ('=' or '>' or '/'))
                at++;
            var name = text[from..at].ToLowerInvariant();
            var next = at;
            while (next < text.Length && char.IsWhiteSpace(text[next]))
                next++;
            var value = "";
            if (next < text.Length && text[next] == '=')
            {
                at = next + 1;
                while (at < text.Length && char.IsWhiteSpace(text[at]))
                    at++;
                if (at < text.Length && text[at] is '"' or '\'')
                {
                    var end = text.IndexOf(text[at], at + 1);
                    value = text[(at + 1)..(end < 0 ? text.Length : end)];
                    at = end < 0 ? text.Length : end + 1;
                }
                else
                {
                    from = at;
                    while (at < text.Length && !char.IsWhiteSpace(text[at]) && text[at] != '>')
                        at++;
                    value = text[from..at];
                }
            }
            closed = false;
            (read ??= new Dictionary<string, string>(StringComparer.Ordinal)).TryAdd(name, Decoded(value));
        }
        return read;
    }

    /// <summary>The characters names and numbers stand for (&amp;auml;, &amp;#228;); numbers from 128 to 159 are characters of the code page 1252, as pages mean them.</summary>
    static string Decoded(string text)
    {
        if (!text.Contains('&'))
            return text;
        var made = WebUtility.HtmlDecode(text);
        if (!made.AsSpan().ContainsAnyInRange('\u0080', '\u009F'))
            return made;
        return string.Concat(made.Select(c => c is >= '\u0080' and <= '\u009F' ? Windows1252.Decode([(byte)c]) : c.ToString()));
    }

    /// <summary>Puts a text where it stands. One between the cells of a table belongs before the table.</summary>
    static void Write(PageNode current, string text)
    {
        if (text.Length == 0)
            return;
        if (Parts.Contains(current.Name) && current.Name is not ("td" or "th" or "caption"))
        {
            if (string.IsNullOrWhiteSpace(text))
                return;
            var table = current;
            while (table.Name != "table" && table.Parent != null)
                table = table.Parent;
            if (table.Parent is not { } around)
                return;
            // The table that is read is the last there is so far.
            around.Add(new PageNode { Name = "", Text = Decoded(text) }, around.Children.Count - 1);
            return;
        }
        current.Add(new PageNode { Name = "", Text = Decoded(text) });
    }

    /// <summary>The element one that begins now lies in; null where it has no place: a cell outside of tables.</summary>
    static PageNode? Begin(PageNode current, string name)
    {
        switch (name)
        {
            case "tr" or "td" or "th" or "tbody" or "thead" or "tfoot" or "caption" or "colgroup" or "col":
                var table = current;
                while (table.Name != "table")
                {
                    if (table.Parent == null)
                        return null;
                    table = table.Parent;
                }
                return name switch
                {
                    "td" or "th" => Out(current, Cells, Row),
                    "col" => current,
                    "tr" => Out(current, Rows, Table),
                    _ => Out(current, Bodies, Table),
                };
            case "table" when Parts.Contains(current.Name) && current.Name is not ("td" or "th" or "caption"):
                // A table right in another, in none of its cells, ends that one.
                return Out(current, Table, Cells);
            case "option" or "optgroup":
                return Out(current, Option, Options);
        }
        if (!Blocks.Contains(name))
            return current;
        current = Out(current, Paragraph, Parts);
        return name switch
        {
            "li" => Out(current, Item, Items),
            "dt" or "dd" => Out(current, Term, Terms),
            _ => current,
        };
    }

    /// <summary>Leaves elements of some names, up to one of others: what the outermost of them lies in.</summary>
    static PageNode Out(PageNode current, HashSet<string> names, HashSet<string> within)
    {
        PageNode? found = null;
        for (var node = current; node.Parent != null; node = node.Parent)
        {
            if (names.Contains(node.Name))
                found = node;
            if (within.Contains(node.Name))
                break;
        }
        return found?.Parent ?? current;
    }

    /// <summary>What goes on behind the end of an element: what that lies in.</summary>
    static PageNode End(PageNode current, string name)
    {
        var heading = name is ['h', >= '1' and <= '6'];
        for (var node = current; node.Parent != null; node = node.Parent)
        {
            if (node.Name == name || heading && node.Name is ['h', >= '1' and <= '6'])
                return node.Parent;
            if (node.Name == "table" || node.Name is "td" or "th" or "caption" && !Parts.Contains(name))
                return current;
        }
        return current;
    }

    // ---------------------------------------------------------------- the characters

    /// <summary>How far from its beginning a page names the set of its characters.</summary>
    const int Head = 4096;

    /// <summary>
    /// The text of a page. The marks at its beginning count, then the set it names itself. A page that names none is read by
    /// the code page 1252, unless its bytes are such as only UTF-8 has: what a server says of them is not known here.
    /// </summary>
    public static string Decode(byte[] bytes, out PageFonts fonts)
    {
        var from = bytes.AsSpan();
        fonts = PageFonts.Of("utf-8");
        if (from.StartsWith((ReadOnlySpan<byte>)[0xEF, 0xBB, 0xBF]))
            return Encoding.UTF8.GetString(from[3..]);
        if (from.StartsWith((ReadOnlySpan<byte>)[0xFF, 0xFE]))
            return Encoding.Unicode.GetString(from[2..]);
        if (from.StartsWith((ReadOnlySpan<byte>)[0xFE, 0xFF]))
            return Encoding.BigEndianUnicode.GetString(from[2..]);
        var head = Encoding.Latin1.GetString(from[..Math.Min(from.Length, Head)]);
        var set = "";
        if (head.IndexOf("charset", StringComparison.OrdinalIgnoreCase) is >= 0 and var named)
        {
            var rest = head.AsSpan(named + "charset".Length).TrimStart(" =\"'");
            var length = rest.IndexOfAny(" \"'>;/");
            set = (length < 0 ? rest : rest[..length]).ToString().ToLowerInvariant();
        }
        fonts = PageFonts.Of(set);
        if (set is "utf-8" or "utf8" || set.Length == 0 && Encoded(from))
            return Encoding.UTF8.GetString(from);
        // What calls itself Latin 1 is the code page 1252 in all browsers.
        if (set is "" or "iso-8859-1" or "windows-1252" or "us-ascii" or "latin1")
            return Windows1252.Decode(from);
        try
        {
            return CodePagesEncodingProvider.Instance.GetEncoding(set)?.GetString(from) ?? Windows1252.Decode(from);
        }
        catch (ArgumentException)
        {
            return Windows1252.Decode(from);
        }
    }

    /// <summary>Whether bytes beyond ASCII are there and all of them are such as UTF-8 has.</summary>
    static bool Encoded(ReadOnlySpan<byte> bytes) => bytes.ContainsAnyInRange((byte)0x80, (byte)0xFF) && System.Text.Unicode.Utf8.IsValid(bytes);
}
