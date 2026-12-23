using System.Globalization;
using System.Text;

namespace FreeSlate.Mashup.Html;

/// <summary>
/// The texts of a page as they are shown: Web.Page has them from Internet Explorer, for which white space is one blank and
/// none at the beginning of a line (measured, questions/m/sources-page.txt).
/// </summary>
sealed class ShownPage
{
    readonly Dictionary<HtmlText, string> texts = [];

    public ShownPage(HtmlElement root)
    {
        Root = root;
        var isAtStart = true;
        HtmlNode node = root;
        while (true)
        {
            if (Enter(node, ref isAtStart) && node is HtmlElement { Children.Count: > 0 } element)
            {
                node = element.Children[0];
                continue;
            }
            while (true)
            {
                if (node is HtmlElement left && IsBlock(left))
                    isAtStart = true;
                if (node == root)
                    return;
                if (node.Next is { } next)
                {
                    node = next;
                    break;
                }
                node = node.Parent!;
            }
        }
    }

    public HtmlElement Root { get; }

    /// <summary>A text as it is shown; null for one that is not.</summary>
    public string? Of(HtmlText text) => texts.GetValueOrDefault(text);

    /// <summary>Whether what is in a node is to be looked at.</summary>
    bool Enter(HtmlNode node, ref bool isAtStart)
    {
        if (node is HtmlText text)
        {
            var parent = text.Parent!;
            string shown;
            if (parent.Name is "pre" or "listing" or "xmp" or "plaintext" or "textarea" || IsKept(parent))
                shown = text.Text.Replace('\n', '\r');
            else
            {
                shown = Collapsed(text.Text, isAtStart || parent.Name is "option" or "button");
                if (parent.Name is "option" or "button")
                    shown = shown.TrimEnd(' ');
            }
            if (shown.Length > 0)
            {
                texts.Add(text, shown);
                isAtStart = shown[^1] == ' ';
            }
            return false;
        }
        var element = (HtmlElement)node;
        if (IsBlock(element) || element.Name == "br")
            isAtStart = true;
        else if (element.Name is "img" or "input" or "select" or "textarea" or "button" or "object" or "iframe")
            isAtStart = false;
        return !IsClosed(element);
    }

    static bool IsKept(HtmlElement? element)
    {
        for (; element != null; element = element.Parent)
        {
            if (element.Name == "pre")
                return true;
        }
        return false;
    }

    static string Collapsed(string text, bool isAtStart)
    {
        var made = new StringBuilder(text.Length);
        foreach (var c in text)
        {
            if (!HtmlTokens.IsWhite(c))
                made.Append(c);
            else if (made.Length > 0 ? made[^1] != ' ' : !isAtStart)
                made.Append(' ');
        }
        return made.ToString();
    }

    /// <summary>Elements that are empty to a reader, whatever stands in them.</summary>
    public static bool IsClosed(HtmlElement element) => element.Name is "script" or "style" or "noscript" or "title" or "template" or "noframes" or "iframe";

    static bool IsBlock(HtmlElement element) => element.Name is "html" or "head" or "body" or "address" or "article" or "aside" or "blockquote" or "caption" or "center" or "col" or "colgroup" or "dd"
        or "details" or "dir" or "div" or "dl" or "dt" or "fieldset" or "figcaption" or "figure" or "footer" or "form" or "h1" or "h2" or "h3" or "h4" or "h5" or "h6" or "header" or "hr" or "li"
        or "listing" or "main" or "menu" or "nav" or "ol" or "p" or "plaintext" or "pre" or "section" or "table" or "tbody" or "td" or "tfoot" or "th" or "thead" or "title" or "tr" or "ul" or "xmp";

    /// <summary>Whether an element is not to be seen.</summary>
    public static bool IsHidden(HtmlElement element)
    {
        if (element.Attribute("style") is not { } style)
            return false;
        foreach (var part in style.Split(';'))
        {
            var at = part.IndexOf(':');
            if (at > 0 && part.AsSpan(0, at).Trim().Equals("display", StringComparison.OrdinalIgnoreCase) && part.AsSpan(at + 1).Trim().Equals("none", StringComparison.OrdinalIgnoreCase))
                return true;
        }
        return false;
    }

    /// <summary>What is read in some nodes and all that is in them: a new line for a break, the words of a picture, nothing of fields and of what is hidden.</summary>
    public string Text(IEnumerable<HtmlNode> nodes)
    {
        var made = new StringBuilder();
        foreach (var node in nodes)
            Add(node);
        return made.ToString();

        void Add(HtmlNode top)
        {
            var node = top;
            while (true)
            {
                var isOpen = false;
                if (node is HtmlText text)
                    made.Append(Of(text));
                else if (node is HtmlElement element)
                {
                    if (element.Name == "br")
                        made.Append("\r\n");
                    else if (element.Name == "img")
                        made.Append(element.Attribute("alt"));
                    isOpen = element.Children.Count > 0 && element.Name != "select" && !IsClosed(element) && !IsHidden(element);
                }
                if (isOpen)
                {
                    node = ((HtmlElement)node).Children[0];
                    continue;
                }
                while (node != top && node.Next == null)
                    node = node.Parent!;
                if (node == top)
                    return;
                node = node.Next!;
            }
        }
    }

    // --- Where an element stands ---------------------------------------------------------------------------------------

    /// <summary>Four selectors that find an element, from the strictest to one that leaves most open.</summary>
    public static string[] Selectors(HtmlElement element)
    {
        var (names, places) = (new List<string>(), new List<string>());
        for (var one = element; one.Parent is { Parent: not null }; one = one.Parent)
        {
            names.Add(Named(one));
            places.Add(string.Create(CultureInfo.InvariantCulture, $":nth-of-type({one.Parent.Children.OfType<HtmlElement>().TakeWhile(e => e != one).Count(e => e.Name == one.Name) + 1})"));
        }
        if (names.Count == 0)
            return ["html"];
        names.Reverse();
        places.Reverse();
        return
        [
            "html > " + string.Join(" > ", names.Zip(places, (n, p) => n + p)),
            "html > " + string.Join(" > ", names) + places[^1],
            "html > " + string.Join(" > ", names),
            "html " + string.Join(' ', names),
        ];

        static string Named(HtmlElement element)
        {
            var name = element.Name.ToUpperInvariant();
            foreach (var part in (element.Attribute("class") ?? "").Split([' ', '\t', '\n', '\f', '\r'], StringSplitOptions.RemoveEmptyEntries))
                name += "." + part;
            return element.Attribute("id") is { Length: > 0 } id ? name + "#" + id : name;
        }
    }
}
