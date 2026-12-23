using System.Text;

namespace FreeSlate.Mashup.Html;

/// <summary>
/// Puts a page together from its tags, whatever is missing or wrong in them, by the rules of the HTML standard for the
/// construction of the tree (html.spec.whatwg.org, 13.2.6), which Excel follows, too (measured with some thirty pages with
/// tags left open, crossed or in the wrong place). Scripts are not run, so what stands in "noscript" is there.
/// </summary>
sealed class HtmlTree
{
    /// <summary>What a page may be deep: elements beyond stand beside each other. No page comes near, and none is to take forever.</summary>
    const int MostDeep = 512, MostFormatting = 64;

    enum Mode
    {
        Initial, BeforeHtml, BeforeHead, Head, HeadNoscript, AfterHead, Body, Text, Table, TableText, Caption, Columns, TableBody, Row, Cell, Select, SelectInTable, Template,
        AfterBody, Frames, AfterFrames,
    }

    readonly HtmlTokens tokens;
    readonly HtmlElement page = new("#page", []);

    /// <summary>The elements that are open, from the uppermost down.</summary>
    readonly List<HtmlElement> open = [];

    /// <summary>The elements for looks (b, i, a …) that go on until they are closed, through others; null marks where they stop.</summary>
    readonly List<HtmlElement?> formatting = [];

    /// <summary>What stands in a template, which is no part of the page.</summary>
    readonly Dictionary<HtmlElement, HtmlElement> hidden = [];
    readonly Stack<Mode> templates = [];
    readonly StringBuilder tableText = new();

    /// <summary>The piece that is looked at, as far as it is not done with.</summary>
    HtmlToken piece;
    Mode mode, back;
    HtmlElement? head, form;
    bool isQuirky = true, mayHaveFrames = true, isFostering, skipsBreak;

    HtmlTree(string text) => tokens = new HtmlTokens(text);

    /// <summary>The uppermost element (html) of a page; there always is one, with a head and a body or frames.</summary>
    public static HtmlElement Read(string text)
    {
        var tree = new HtmlTree(text);
        while (true)
        {
            tree.tokens.HasSections = tree.open.Count > 0 && tree.Current.Space != HtmlSpace.Html;
            var token = tree.tokens.Next();
            tree.Take(token);
            if (token.Kind == HtmlTokenKind.Done)
                return tree.page.Children.OfType<HtmlElement>().First();
        }
    }

    HtmlElement Current => open[^1];

    // --- Which rules a piece falls under -----------------------------------------------------------------------------

    void Take(HtmlToken token)
    {
        if (token.Kind == HtmlTokenKind.Doctype)
        {
            if (mode == Mode.Initial)
                (isQuirky, mode) = (IsOld(token.Name), Mode.BeforeHtml);
            return;
        }
        if (skipsBreak)
        {
            skipsBreak = false;
            if (token.Kind == HtmlTokenKind.Text && token.Name[0] == '\n')
            {
                if (token.Name.Length == 1)
                    return;
                token = token with { Name = token.Name[1..] };
            }
        }
        // Each step either is done with the piece or goes over to other rules, never back and forth.
        piece = token;
        for (var tries = 0; tries < 64; tries++)
        {
            if (IsForeign(piece) ? Foreign(piece) : Step(mode, piece))
                return;
        }
    }

    /// <summary>Whether a page says that it is written for browsers of old: no doctype, or one of the last century.</summary>
    static bool IsOld(string doctype)
    {
        var text = doctype.Trim();
        if (!text.StartsWith("html", StringComparison.OrdinalIgnoreCase) || text.Length > 4 && !HtmlTokens.IsWhite(text[4]))
            return true;
        var parts = text.Split('"', '\'');
        if (parts.Length < 2 || !parts[0].Contains("public", StringComparison.OrdinalIgnoreCase))
            return false;
        return Old.Any(o => parts[1].StartsWith(o, StringComparison.OrdinalIgnoreCase)) || parts.Length < 4 && Older.Any(o => parts[1].StartsWith(o, StringComparison.OrdinalIgnoreCase));
    }

    static readonly string[] Old =
    [
        "-//W3C//DTD HTML 4.0 ", "-//W3C//DTD HTML 3", "-//W3C//DTD HTML Experimental", "-//W3C//DTD W3 HTML", "-//W3O//", "-//IETF//", "-//Netscape Comm. Corp.//", "-//Microsoft//",
        "-//SoftQuad", "-//Sun Microsystems Corp.//", "-//WebTechs//", "-//O'Reilly and Associates", "-//SQ//", "-//AS//", "-//AdvaSoft Ltd//", "-//Metrius//", "-//Spyglass//", "+//Silmaril//",
        "-/W3C/DTD HTML 4.0 Transitional/EN",
    ];

    static readonly string[] Older = ["-//W3C//DTD HTML 4.01 Frameset//", "-//W3C//DTD HTML 4.01 Transitional//"];

    static bool IsBlank(string text)
    {
        foreach (var c in text)
        {
            if (!HtmlTokens.IsWhite(c))
                return false;
        }
        return true;
    }

    /// <summary>What a text begins with that is white space; the rest is left, also for the rules that come next.</summary>
    string Blank(ref HtmlToken token)
    {
        var count = 0;
        while (count < token.Name.Length && HtmlTokens.IsWhite(token.Name[count]))
            count++;
        var blank = token.Name[..count];
        piece = token = token with { Name = token.Name[count..] };
        return blank;
    }

    /// <summary>What a piece does under some rules; false where it is to be looked at again, by those that hold now.</summary>
    bool Step(Mode rules, HtmlToken token)
    {
        var (isText, isStart, isEnd) = (token.Kind == HtmlTokenKind.Text, token.Kind == HtmlTokenKind.Start, token.Kind == HtmlTokenKind.End);
        var name = token.Name;
        switch (rules)
        {
            case Mode.Initial:
                if (isText && Blank(ref token) != "" && token.Name.Length == 0)
                    return true;
                return Go(Mode.BeforeHtml);

            case Mode.BeforeHtml:
                if (isText && Blank(ref token) != "" && token.Name.Length == 0 || isEnd && name is not ("head" or "body" or "html" or "br"))
                    return true;
                Open(isStart && name == "html" ? token : Tag("html"), page);
                mode = Mode.BeforeHead;
                return isStart && name == "html";

            case Mode.BeforeHead:
                if (isText && Blank(ref token) != "" && token.Name.Length == 0 || isEnd && name is not ("head" or "body" or "html" or "br"))
                    return true;
                if (isStart && name == "html")
                    return Step(Mode.Body, token);
                head = Insert(isStart && name == "head" ? token : Tag("head"));
                mode = Mode.Head;
                return isStart && name == "head";

            case Mode.Head:
                if (isText)
                {
                    Write(Blank(ref token));
                    if (token.Name.Length == 0)
                        return true;
                }
                if (isStart)
                {
                    switch (name)
                    {
                        case "html":
                            return Step(Mode.Body, token);
                        case "base" or "basefont" or "bgsound" or "link" or "meta":
                            Insert(token);
                            open.RemoveAt(open.Count - 1);
                            return true;
                        case "title":
                            return Raw(token, true);
                        case "noframes" or "style" or "script":
                            return Raw(token, false);
                        case "noscript":
                            Insert(token);
                            mode = Mode.HeadNoscript;
                            return true;
                        case "template":
                            hidden[Insert(token)] = new HtmlElement("#hidden", []);
                            formatting.Add(null);
                            mayHaveFrames = false;
                            templates.Push(mode = Mode.Template);
                            return true;
                        case "head":
                            return true;
                    }
                }
                if (isEnd)
                {
                    if (name == "template")
                        return EndTemplate();
                    if (name is not ("head" or "body" or "html" or "br"))
                        return true;
                }
                open.RemoveAt(open.Count - 1);
                mode = Mode.AfterHead;
                return isEnd && name == "head";

            case Mode.HeadNoscript:
                if (isStart && name == "html")
                    return Step(Mode.Body, token);
                if (isText && IsBlank(token.Name) || isStart && name is "basefont" or "bgsound" or "link" or "meta" or "noframes" or "style")
                    return Step(Mode.Head, token);
                if (isStart && name is "head" or "noscript" || isEnd && name is not ("noscript" or "br"))
                    return true;
                open.RemoveAt(open.Count - 1);
                mode = Mode.Head;
                return isEnd && name == "noscript";

            case Mode.AfterHead:
                if (isText)
                {
                    Write(Blank(ref token));
                    if (token.Name.Length == 0)
                        return true;
                }
                if (isStart)
                {
                    switch (name)
                    {
                        case "html":
                            return Step(Mode.Body, token);
                        case "body":
                            Insert(token);
                            (mayHaveFrames, mode) = (false, Mode.Body);
                            return true;
                        case "frameset":
                            Insert(token);
                            mode = Mode.Frames;
                            return true;
                        case "base" or "basefont" or "bgsound" or "link" or "meta" or "noframes" or "script" or "style" or "template" or "title":
                            open.Add(head!);
                            Step(Mode.Head, token);
                            open.Remove(head!);
                            return true;
                        case "head":
                            return true;
                    }
                }
                if (isEnd && name == "template")
                    return Step(Mode.Head, token);
                if (isEnd && name is not ("body" or "html" or "br"))
                    return true;
                Insert(Tag("body"));
                mode = Mode.Body;
                return false;

            case Mode.Body:
                return isText ? BodyText(token.Name) : isStart ? BodyStart(token) : isEnd ? BodyEnd(token) : templates.Count == 0 || Step(Mode.Template, token);

            case Mode.Text:
                if (isText)
                {
                    Write(token.Name);
                    return true;
                }
                open.RemoveAt(open.Count - 1);
                mode = back;
                return isEnd;

            case Mode.Table:
                return InTable(token);

            case Mode.TableText:
                if (isText)
                {
                    tableText.Append(token.Name.Replace("\0", ""));
                    return true;
                }
                var text = tableText.ToString();
                tableText.Clear();
                mode = back;
                // Text between the cells stands before the table, white space alone where it was.
                if (IsBlank(text))
                    Write(text);
                else
                    Fostered(() => BodyText(text));
                return false;

            case Mode.Caption:
                if (isEnd && name == "caption" || isStart && name is "caption" or "col" or "colgroup" or "tbody" or "td" or "tfoot" or "th" or "thead" or "tr" || isEnd && name == "table")
                {
                    if (!InScope("caption", Scope.Table))
                        return true;
                    CloseImplied(null);
                    PopTo("caption");
                    Unformat();
                    mode = Mode.Table;
                    return isEnd && name == "caption";
                }
                if (isEnd && name is "body" or "col" or "colgroup" or "html" or "tbody" or "td" or "tfoot" or "th" or "thead" or "tr")
                    return true;
                return Step(Mode.Body, token);

            case Mode.Columns:
                if (isText)
                {
                    Write(Blank(ref token));
                    if (token.Name.Length == 0)
                        return true;
                }
                if (isStart && name == "html")
                    return Step(Mode.Body, token);
                if (isStart && name == "col")
                {
                    Insert(token);
                    open.RemoveAt(open.Count - 1);
                    return true;
                }
                if ((isStart || isEnd) && name == "template")
                    return Step(Mode.Head, token);
                if (token.Kind == HtmlTokenKind.Done)
                    return Step(Mode.Body, token);
                if (isEnd && name == "col" || Current.Name != "colgroup")
                    return true;
                open.RemoveAt(open.Count - 1);
                mode = Mode.Table;
                return isEnd && name == "colgroup";

            case Mode.TableBody:
                if (isStart && name is "tr" or "th" or "td")
                {
                    ClearTo("tbody", "tfoot", "thead");
                    Insert(name == "tr" ? token : Tag("tr"));
                    mode = Mode.Row;
                    return name == "tr";
                }
                if (isEnd && name is "tbody" or "tfoot" or "thead")
                {
                    if (!InScope(name, Scope.Table))
                        return true;
                }
                else if (isStart && name is "caption" or "col" or "colgroup" or "tbody" or "tfoot" or "thead" || isEnd && name == "table")
                {
                    if (!InScope("tbody", Scope.Table) && !InScope("thead", Scope.Table) && !InScope("tfoot", Scope.Table))
                        return true;
                }
                else
                    return isEnd && name is "body" or "caption" or "col" or "colgroup" or "html" or "td" or "th" or "tr" || InTable(token);
                ClearTo("tbody", "tfoot", "thead");
                open.RemoveAt(open.Count - 1);
                mode = Mode.Table;
                return isEnd && name != "table";

            case Mode.Row:
                if (isStart && name is "th" or "td")
                {
                    ClearTo("tr");
                    Insert(token);
                    mode = Mode.Cell;
                    formatting.Add(null);
                    return true;
                }
                if (isEnd && name is "tr" or "table" || isStart && name is "caption" or "col" or "colgroup" or "tbody" or "tfoot" or "thead" or "tr" || isEnd && name is "tbody" or "tfoot" or "thead")
                {
                    if (!InScope("tr", Scope.Table) || isEnd && name is "tbody" or "tfoot" or "thead" && !InScope(name, Scope.Table))
                        return true;
                    ClearTo("tr");
                    open.RemoveAt(open.Count - 1);
                    mode = Mode.TableBody;
                    return isEnd && name == "tr";
                }
                return isEnd && name is "body" or "caption" or "col" or "colgroup" or "html" or "td" or "th" || InTable(token);

            case Mode.Cell:
                if (isEnd && name is "td" or "th")
                {
                    if (!InScope(name, Scope.Table))
                        return true;
                    CloseImplied(null);
                    PopTo(name);
                    Unformat();
                    mode = Mode.Row;
                    return true;
                }
                if (isStart && name is "caption" or "col" or "colgroup" or "tbody" or "td" or "tfoot" or "th" or "thead" or "tr" || isEnd && name is "table" or "tbody" or "tfoot" or "thead" or "tr")
                {
                    if (isEnd ? !InScope(name, Scope.Table) : !InScope("td", Scope.Table) && !InScope("th", Scope.Table))
                        return true;
                    CloseImplied(null);
                    PopTo("td", "th");
                    Unformat();
                    mode = Mode.Row;
                    return false;
                }
                return isEnd && name is "body" or "caption" or "col" or "colgroup" or "html" || Step(Mode.Body, token);

            case Mode.Select:
                return InSelect(token);

            case Mode.SelectInTable:
                if ((isStart || isEnd) && name is "caption" or "table" or "tbody" or "tfoot" or "thead" or "tr" or "td" or "th")
                {
                    if (isEnd && !InScope(name, Scope.Table))
                        return true;
                    PopTo("select");
                    Reset();
                    return false;
                }
                return InSelect(token);

            case Mode.Template:
                if (isText)
                    return Step(Mode.Body, token);
                if (isStart)
                {
                    if (name is "base" or "basefont" or "bgsound" or "link" or "meta" or "noframes" or "script" or "style" or "template" or "title")
                        return Step(Mode.Head, token);
                    templates.Pop();
                    templates.Push(mode = name switch
                    {
                        "caption" or "colgroup" or "tbody" or "tfoot" or "thead" => Mode.Table,
                        "col" => Mode.Columns,
                        "tr" => Mode.TableBody,
                        "td" or "th" => Mode.Row,
                        _ => Mode.Body,
                    });
                    return false;
                }
                if (isEnd)
                    return name != "template" || EndTemplate();
                if (!open.Exists(e => hidden.ContainsKey(e)))
                    return true;
                EndTemplate();
                return false;

            case Mode.AfterBody:
                if (isText && IsBlank(token.Name) || isStart && name == "html")
                    return Step(Mode.Body, token);
                return isEnd && name == "html" || token.Kind == HtmlTokenKind.Done || Go(Mode.Body);

            case Mode.Frames:
                if (isText)
                    Write(string.Concat(token.Name.Where(HtmlTokens.IsWhite)));
                if (isStart && name == "html")
                    return Step(Mode.Body, token);
                if (isStart && name is "frameset" or "frame")
                {
                    Insert(token);
                    if (name == "frame")
                        open.RemoveAt(open.Count - 1);
                }
                if (isStart && name == "noframes")
                    return Step(Mode.Head, token);
                if (isEnd && name == "frameset" && open.Count > 1)
                {
                    open.RemoveAt(open.Count - 1);
                    if (Current.Name != "frameset")
                        mode = Mode.AfterFrames;
                }
                return true;

            default:
                if (isText)
                    Write(string.Concat(token.Name.Where(HtmlTokens.IsWhite)));
                return !isStart || name switch { "html" => Step(Mode.Body, token), "noframes" => Step(Mode.Head, token), _ => true };
        }
    }

    bool Go(Mode next)
    {
        mode = next;
        return false;
    }

    static HtmlToken Tag(string name) => new(HtmlTokenKind.Start, name, [], false);

    static bool IsHidden(HtmlToken input) =>
        input.Attributes.Exists(a => a.Name.Equals("type", StringComparison.OrdinalIgnoreCase) && a.Value.Equals("hidden", StringComparison.OrdinalIgnoreCase));

    // --- What stands in the body ---------------------------------------------------------------------------------------

    bool BodyText(string text)
    {
        text = text.Replace("\0", "");
        if (text.Length == 0)
            return true;
        Reformat();
        Write(text);
        mayHaveFrames &= IsBlank(text);
        return true;
    }

    bool BodyStart(HtmlToken token)
    {
        var name = token.Name;
        switch (name)
        {
            case "html":
                foreach (var (key, value) in templates.Count > 0 ? [] : token.Attributes)
                    open[0].AddAttribute(HtmlTokens.Small(key), value);
                return true;
            case "base" or "basefont" or "bgsound" or "link" or "meta" or "noframes" or "script" or "style" or "template" or "title":
                return Step(Mode.Head, token);
            case "body":
                if (open.Count > 1 && open[1].Name == "body" && templates.Count == 0)
                {
                    mayHaveFrames = false;
                    foreach (var (key, value) in token.Attributes)
                        open[1].AddAttribute(HtmlTokens.Small(key), value);
                }
                return true;
            case "frameset":
                if (open.Count > 1 && open[1].Name == "body" && mayHaveFrames)
                {
                    open[1].Parent?.Remove(open[1]);
                    open.RemoveRange(1, open.Count - 1);
                    Insert(token);
                    mode = Mode.Frames;
                }
                return true;
            case "address" or "article" or "aside" or "blockquote" or "center" or "details" or "dialog" or "dir" or "div" or "dl" or "fieldset" or "figcaption" or "figure" or "footer" or "header"
                or "hgroup" or "main" or "menu" or "nav" or "ol" or "p" or "search" or "section" or "summary" or "ul":
                CloseParagraph();
                Insert(token);
                return true;
            case "h1" or "h2" or "h3" or "h4" or "h5" or "h6":
                CloseParagraph();
                if (IsHeading(Current.Name))
                    open.RemoveAt(open.Count - 1);
                Insert(token);
                return true;
            case "pre" or "listing":
                CloseParagraph();
                Insert(token);
                (skipsBreak, mayHaveFrames) = (true, false);
                return true;
            case "form":
                if (form != null && templates.Count == 0)
                    return true;
                CloseParagraph();
                var made = Insert(token);
                if (templates.Count == 0)
                    form = made;
                return true;
            case "li" or "dd" or "dt":
                mayHaveFrames = false;
                for (var i = open.Count - 1; i >= 0; i--)
                {
                    if (name == "li" ? open[i].Name == "li" : open[i].Name is "dd" or "dt")
                    {
                        var last = open[i].Name;
                        CloseImplied(last);
                        PopTo(last);
                        break;
                    }
                    if (IsSpecial(open[i]) && open[i].Name is not ("address" or "div" or "p"))
                        break;
                }
                CloseParagraph();
                Insert(token);
                return true;
            case "plaintext":
                CloseParagraph();
                Insert(token);
                tokens.Raw("", false);
                return true;
            case "button":
                if (InScope("button", Scope.Usual))
                {
                    CloseImplied(null);
                    PopTo("button");
                }
                Reformat();
                Insert(token);
                mayHaveFrames = false;
                return true;
            case "a":
                if (formatting.FindLastIndex(e => e == null || e.Name == "a") is var at && at >= 0 && formatting[at] is { } link)
                {
                    Adopt("a");
                    formatting.Remove(link);
                    open.Remove(link);
                }
                Reformat();
                Format(Insert(token));
                return true;
            case "b" or "big" or "code" or "em" or "font" or "i" or "s" or "small" or "strike" or "strong" or "tt" or "u":
                Reformat();
                Format(Insert(token));
                return true;
            case "nobr":
                Reformat();
                if (InScope("nobr", Scope.Usual))
                {
                    Adopt("nobr");
                    Reformat();
                }
                Format(Insert(token));
                return true;
            case "applet" or "marquee" or "object":
                Reformat();
                Insert(token);
                formatting.Add(null);
                mayHaveFrames = false;
                return true;
            case "table":
                if (!isQuirky)
                    CloseParagraph();
                Insert(token);
                (mayHaveFrames, mode) = (false, Mode.Table);
                return true;
            case "image":
                return BodyStart(token with { Name = "img" });
            case "area" or "br" or "embed" or "img" or "keygen" or "wbr" or "input":
                Reformat();
                Insert(token);
                open.RemoveAt(open.Count - 1);
                mayHaveFrames &= name == "input" && IsHidden(token);
                return true;
            case "param" or "source" or "track":
                Insert(token);
                open.RemoveAt(open.Count - 1);
                return true;
            case "hr":
                CloseParagraph();
                Insert(token);
                open.RemoveAt(open.Count - 1);
                mayHaveFrames = false;
                return true;
            case "textarea":
                Raw(token, true);
                tokens.SkipBreak();
                mayHaveFrames = false;
                return true;
            case "xmp":
                CloseParagraph();
                Reformat();
                mayHaveFrames = false;
                return Raw(token, false);
            case "iframe":
                mayHaveFrames = false;
                return Raw(token, false);
            case "noembed":
                return Raw(token, false);
            case "select":
                Reformat();
                Insert(token);
                mayHaveFrames = false;
                mode = mode is Mode.Table or Mode.Caption or Mode.TableBody or Mode.Row or Mode.Cell ? Mode.SelectInTable : Mode.Select;
                return true;
            case "optgroup" or "option":
                if (Current.Name == "option")
                    open.RemoveAt(open.Count - 1);
                Reformat();
                Insert(token);
                return true;
            case "rb" or "rtc" or "rp" or "rt":
                if (InScope("ruby", Scope.Usual))
                    CloseImplied(name is "rp" or "rt" ? "rtc" : null);
                Insert(token);
                return true;
            case "math" or "svg":
                Reformat();
                Insert(token, name == "svg" ? HtmlSpace.Svg : HtmlSpace.Math);
                if (token.IsClosed)
                    open.RemoveAt(open.Count - 1);
                return true;
            case "caption" or "col" or "colgroup" or "frame" or "head" or "tbody" or "td" or "tfoot" or "th" or "thead" or "tr":
                return true;
            default:
                Reformat();
                Insert(token);
                return true;
        }
    }

    bool BodyEnd(HtmlToken token)
    {
        var name = token.Name;
        switch (name)
        {
            case "template":
                return EndTemplate();
            case "body" or "html":
                if (InScope("body", Scope.Usual))
                    mode = Mode.AfterBody;
                return name == "body" || mode != Mode.AfterBody;
            case "address" or "article" or "aside" or "blockquote" or "button" or "center" or "details" or "dialog" or "dir" or "div" or "dl" or "fieldset" or "figcaption" or "figure" or "footer"
                or "header" or "hgroup" or "listing" or "main" or "menu" or "nav" or "ol" or "pre" or "search" or "section" or "summary" or "ul":
                if (InScope(name, Scope.Usual))
                {
                    CloseImplied(null);
                    PopTo(name);
                }
                return true;
            case "form":
                if (templates.Count > 0)
                {
                    if (InScope("form", Scope.Usual))
                    {
                        CloseImplied(null);
                        PopTo("form");
                    }
                    return true;
                }
                var last = form;
                form = null;
                if (last != null && open.Contains(last) && InScope("form", Scope.Usual))
                {
                    CloseImplied(null);
                    open.Remove(last);
                }
                return true;
            case "p":
                if (!InScope("p", Scope.Button))
                    Insert(Tag("p"));
                CloseParagraph();
                return true;
            case "li" or "dd" or "dt":
                if (InScope(name, name == "li" ? Scope.List : Scope.Usual))
                {
                    CloseImplied(name);
                    PopTo(name);
                }
                return true;
            case "h1" or "h2" or "h3" or "h4" or "h5" or "h6":
                if (Headings.Any(h => InScope(h, Scope.Usual)))
                {
                    CloseImplied(null);
                    PopTo(Headings);
                }
                return true;
            case "a" or "b" or "big" or "code" or "em" or "font" or "i" or "nobr" or "s" or "small" or "strike" or "strong" or "tt" or "u":
                if (!Adopt(name))
                    EndOther(name);
                return true;
            case "applet" or "marquee" or "object":
                if (InScope(name, Scope.Usual))
                {
                    CloseImplied(null);
                    PopTo(name);
                    Unformat();
                }
                return true;
            case "br":
                return BodyStart(Tag("br"));
            default:
                EndOther(name);
                return true;
        }
    }

    void EndOther(string name)
    {
        for (var i = open.Count - 1; i >= 0; i--)
        {
            if (open[i].Name == name && open[i].Space == HtmlSpace.Html)
            {
                CloseImplied(name);
                if (i < open.Count)
                    open.RemoveRange(i, open.Count - i);
                return;
            }
            if (IsSpecial(open[i]))
                return;
        }
    }

    // --- Tables and lists to choose from ---------------------------------------------------------------------------------

    bool InTable(HtmlToken token)
    {
        var name = token.Name;
        switch (token.Kind)
        {
            case HtmlTokenKind.Text when Current.Name is "table" or "tbody" or "template" or "tfoot" or "thead" or "tr":
                (back, mode) = (mode, Mode.TableText);
                return false;
            case HtmlTokenKind.Start:
                switch (name)
                {
                    case "caption":
                        ClearTo("table");
                        formatting.Add(null);
                        Insert(token);
                        mode = Mode.Caption;
                        return true;
                    case "colgroup" or "col":
                        ClearTo("table");
                        Insert(name == "col" ? Tag("colgroup") : token);
                        mode = Mode.Columns;
                        return name != "col";
                    case "tbody" or "tfoot" or "thead" or "td" or "th" or "tr":
                        ClearTo("table");
                        var isBody = name is "tbody" or "tfoot" or "thead";
                        Insert(isBody ? token : Tag("tbody"));
                        mode = Mode.TableBody;
                        return isBody;
                    case "table":
                        if (!InScope("table", Scope.Table))
                            return true;
                        PopTo("table");
                        Reset();
                        return false;
                    case "style" or "script" or "template":
                        return Step(Mode.Head, token);
                    case "input" when IsHidden(token):
                        Insert(token);
                        open.RemoveAt(open.Count - 1);
                        return true;
                    case "form":
                        if (form == null && templates.Count == 0)
                        {
                            form = Insert(token);
                            open.RemoveAt(open.Count - 1);
                        }
                        return true;
                }
                break;
            case HtmlTokenKind.End:
                switch (name)
                {
                    case "table":
                        if (InScope("table", Scope.Table))
                        {
                            PopTo("table");
                            Reset();
                        }
                        return true;
                    case "body" or "caption" or "col" or "colgroup" or "html" or "tbody" or "td" or "tfoot" or "th" or "thead" or "tr":
                        return true;
                    case "template":
                        return EndTemplate();
                }
                break;
            case HtmlTokenKind.Done:
                return Step(Mode.Body, token);
        }
        // Everything else stands before the table.
        return Fostered(() => Step(Mode.Body, token));
    }

    bool Fostered(Func<bool> step)
    {
        isFostering = true;
        try
        {
            return step();
        }
        finally
        {
            isFostering = false;
        }
    }

    bool InSelect(HtmlToken token)
    {
        var name = token.Name;
        switch (token.Kind)
        {
            case HtmlTokenKind.Text:
                Write(token.Name.Replace("\0", ""));
                return true;
            case HtmlTokenKind.Start:
                switch (name)
                {
                    case "html":
                        return Step(Mode.Body, token);
                    case "option" or "optgroup" or "hr":
                        if (Current.Name == "option")
                            open.RemoveAt(open.Count - 1);
                        if (name != "option" && Current.Name == "optgroup")
                            open.RemoveAt(open.Count - 1);
                        Insert(token);
                        if (name == "hr")
                            open.RemoveAt(open.Count - 1);
                        return true;
                    case "select" or "input" or "keygen" or "textarea":
                        if (!InScope("select", Scope.Select))
                            return true;
                        PopTo("select");
                        Reset();
                        return name == "select";
                    case "script" or "template":
                        return Step(Mode.Head, token);
                }
                return true;
            case HtmlTokenKind.End:
                switch (name)
                {
                    case "optgroup":
                        if (Current.Name == "option" && open[^2].Name == "optgroup")
                            open.RemoveAt(open.Count - 1);
                        if (Current.Name == "optgroup")
                            open.RemoveAt(open.Count - 1);
                        return true;
                    case "option":
                        if (Current.Name == "option")
                            open.RemoveAt(open.Count - 1);
                        return true;
                    case "select":
                        if (InScope("select", Scope.Select))
                        {
                            PopTo("select");
                            Reset();
                        }
                        return true;
                    case "template":
                        return EndTemplate();
                }
                return true;
            default:
                return Step(Mode.Body, token);
        }
    }

    // --- Drawings and formulas ---------------------------------------------------------------------------------------------

    /// <summary>Whether a piece belongs to a drawing (svg) or a formula (math), whose elements have rules of their own.</summary>
    bool IsForeign(HtmlToken token)
    {
        if (open.Count == 0 || Current.Space == HtmlSpace.Html || token.Kind == HtmlTokenKind.Done)
            return false;
        var current = Current;
        if (current.Space == HtmlSpace.Math && current.Name is "mi" or "mo" or "mn" or "ms" or "mtext" && (token.Kind == HtmlTokenKind.Text || token.Kind == HtmlTokenKind.Start && token.Name is not ("mglyph" or "malignmark")))
            return false;
        return !(IsOpening(current) && token.Kind is HtmlTokenKind.Text or HtmlTokenKind.Start);
    }

    /// <summary>Whether an element of a drawing holds a piece of a page.</summary>
    static bool IsOpening(HtmlElement element) => element.Space == HtmlSpace.Svg && element.Name is "foreignObject" or "desc" or "title"
        || element.Space == HtmlSpace.Math && element.Name == "annotation-xml" && element.Attribute("encoding")?.ToLowerInvariant() is "text/html" or "application/xhtml+xml";

    bool Foreign(HtmlToken token)
    {
        switch (token.Kind)
        {
            case HtmlTokenKind.Text:
                Write(token.Name.Replace('\0', '\uFFFD'));
                mayHaveFrames &= IsBlank(token.Name);
                return true;
            case HtmlTokenKind.Start:
                if (Breaking.Contains(token.Name) || token.Name == "font" && token.Attributes.Exists(a => HtmlTokens.Small(a.Name) is "color" or "face" or "size"))
                    break;
                var space = Current.Space;
                Insert(space == HtmlSpace.Svg && Drawn.TryGetValue(token.Name, out var name) ? token with { Name = name } : token, space);
                if (token.IsClosed)
                    open.RemoveAt(open.Count - 1);
                return true;
            default:
                if (token.Name is "br" or "p")
                    break;
                for (var i = open.Count - 1; i > 0; i--)
                {
                    if (open[i].Space == HtmlSpace.Html)
                        return Step(mode, token);
                    if (open[i].Name.Equals(token.Name, StringComparison.OrdinalIgnoreCase))
                    {
                        open.RemoveRange(i, open.Count - i);
                        return true;
                    }
                }
                return true;
        }
        // An element that has no place in a drawing ends it.
        while (open.Count > 1 && Current.Space != HtmlSpace.Html && !IsOpening(Current) && !(Current.Space == HtmlSpace.Math && Current.Name is "mi" or "mo" or "mn" or "ms" or "mtext"))
            open.RemoveAt(open.Count - 1);
        return Step(mode, token);
    }

    static readonly HashSet<string> Breaking =
    [
        "b", "big", "blockquote", "body", "br", "center", "code", "dd", "div", "dl", "dt", "em", "embed", "h1", "h2", "h3", "h4", "h5", "h6", "head", "hr", "i", "img", "li", "listing", "menu", "meta",
        "nobr", "ol", "p", "pre", "ruby", "s", "small", "span", "strong", "strike", "sub", "sup", "table", "tt", "u", "ul", "var",
    ];

    /// <summary>The names of drawings that have capitals in them, by how a page's tags read.</summary>
    static readonly Dictionary<string, string> Drawn = new[]
    {
        "altGlyph", "altGlyphDef", "altGlyphItem", "animateColor", "animateMotion", "animateTransform", "clipPath", "feBlend", "feColorMatrix", "feComponentTransfer", "feComposite", "feConvolveMatrix",
        "feDiffuseLighting", "feDisplacementMap", "feDistantLight", "feDropShadow", "feFlood", "feFuncA", "feFuncB", "feFuncG", "feFuncR", "feGaussianBlur", "feImage", "feMerge", "feMergeNode",
        "feMorphology", "feOffset", "fePointLight", "feSpecularLighting", "feSpotLight", "feTile", "feTurbulence", "foreignObject", "glyphRef", "linearGradient", "radialGradient", "textPath",
    }.ToDictionary(n => n.ToLowerInvariant());

    // --- Elements that are open -------------------------------------------------------------------------------------------

    static readonly string[] Headings = ["h1", "h2", "h3", "h4", "h5", "h6"];

    static bool IsHeading(string name) => name is ['h', >= '1' and <= '6'];

    static readonly HashSet<string> Special =
    [
        "address", "applet", "area", "article", "aside", "base", "basefont", "bgsound", "blockquote", "body", "br", "button", "caption", "center", "col", "colgroup", "dd", "details", "dir", "div", "dl", "dt",
        "embed", "fieldset", "figcaption", "figure", "footer", "form", "frame", "frameset", "h1", "h2", "h3", "h4", "h5", "h6", "head", "header", "hgroup", "hr", "html", "iframe", "img", "input", "keygen",
        "li", "link", "listing", "main", "marquee", "menu", "meta", "nav", "noembed", "noframes", "noscript", "object", "ol", "p", "param", "plaintext", "pre", "script", "search", "section", "select",
        "source", "style", "summary", "table", "tbody", "td", "template", "textarea", "tfoot", "th", "thead", "title", "tr", "track", "ul", "wbr", "xmp",
    ];

    static bool IsSpecial(HtmlElement element) => element.Space switch
    {
        HtmlSpace.Html => Special.Contains(element.Name),
        HtmlSpace.Svg => element.Name is "foreignObject" or "desc" or "title",
        _ => element.Name is "mi" or "mo" or "mn" or "ms" or "mtext" or "annotation-xml",
    };

    enum Scope { Usual, List, Button, Table, Select }

    /// <summary>Whether an element is open, and nothing between that shuts it off.</summary>
    bool InScope(string name, Scope scope)
    {
        for (var i = open.Count - 1; i >= 0; i--)
        {
            var element = open[i];
            if (element.Name == name && element.Space == HtmlSpace.Html)
                return true;
            var stops = scope switch
            {
                Scope.Table => element.Name is "html" or "table" or "template",
                Scope.Select => element.Name is not ("optgroup" or "option"),
                _ => element.Space != HtmlSpace.Html ? IsSpecial(element)
                    : element.Name is "applet" or "caption" or "html" or "table" or "td" or "th" or "marquee" or "object" or "template"
                    || scope == Scope.List && element.Name is "ol" or "ul" || scope == Scope.Button && element.Name == "button",
            };
            if (stops)
                return false;
        }
        return false;
    }

    /// <summary>Closes the elements whose end tags may be left out, but for one.</summary>
    void CloseImplied(string? but)
    {
        while (Current.Name is "dd" or "dt" or "li" or "optgroup" or "option" or "p" or "rb" or "rp" or "rt" or "rtc" && Current.Name != but)
            open.RemoveAt(open.Count - 1);
    }

    void PopTo(params string[] names)
    {
        while (open.Count > 1)
        {
            var last = Current;
            open.RemoveAt(open.Count - 1);
            if (last.Space == HtmlSpace.Html && names.Contains(last.Name))
                return;
        }
    }

    /// <summary>Closes what is open within a part of a table.</summary>
    void ClearTo(params string[] names)
    {
        while (open.Count > 1 && !names.Contains(Current.Name) && Current.Name is not ("html" or "template"))
            open.RemoveAt(open.Count - 1);
    }

    void CloseParagraph()
    {
        if (!InScope("p", Scope.Button))
            return;
        CloseImplied("p");
        PopTo("p");
    }

    bool EndTemplate()
    {
        if (!open.Exists(hidden.ContainsKey))
            return true;
        while (open.Count > 1)
        {
            var last = Current;
            open.RemoveAt(open.Count - 1);
            if (hidden.ContainsKey(last))
                break;
        }
        Unformat();
        if (templates.Count > 0)
            templates.Pop();
        Reset();
        return true;
    }

    /// <summary>Finds the rules that hold by what is open.</summary>
    void Reset()
    {
        for (var i = open.Count - 1; i >= 0; i--)
        {
            switch (open[i].Name)
            {
                case "select":
                    mode = open.Take(i).Any(e => e.Name == "table") ? Mode.SelectInTable : Mode.Select;
                    return;
                case "td" or "th" when i > 0:
                    mode = Mode.Cell;
                    return;
                case "tr":
                    mode = Mode.Row;
                    return;
                case "tbody" or "thead" or "tfoot":
                    mode = Mode.TableBody;
                    return;
                case "caption":
                    mode = Mode.Caption;
                    return;
                case "colgroup":
                    mode = Mode.Columns;
                    return;
                case "table":
                    mode = Mode.Table;
                    return;
                case "template" when templates.Count > 0:
                    mode = templates.Peek();
                    return;
                case "head":
                    mode = Mode.Head;
                    return;
                case "body":
                    mode = Mode.Body;
                    return;
                case "frameset":
                    mode = Mode.Frames;
                    return;
                case "html":
                    mode = head == null ? Mode.BeforeHead : Mode.AfterHead;
                    return;
            }
        }
        mode = Mode.Body;
    }

    // --- Putting nodes in ----------------------------------------------------------------------------------------------------

    /// <summary>Where a new node goes: into the element that is open, or before the table it has no place in.</summary>
    (HtmlElement Parent, int Place) Where(HtmlElement? target = null)
    {
        target ??= Current;
        if (isFostering && target.Name is "table" or "tbody" or "tfoot" or "thead" or "tr")
        {
            var table = open.FindLastIndex(e => e.Name == "table");
            var template = open.FindLastIndex(hidden.ContainsKey);
            if (template > table)
                target = open[template];
            else if (table < 0)
                target = open[0];
            else if (open[table].Parent is { } parent)
                return (parent, open[table].Place);
            else
                target = open[Math.Max(0, table - 1)];
        }
        if (hidden.TryGetValue(target, out var inner))
            target = inner;
        return (target, target.Children.Count);
    }

    HtmlElement Insert(HtmlToken token, HtmlSpace space = HtmlSpace.Html)
    {
        var (parent, place) = Where();
        if (open.Count >= MostDeep)
        {
            parent = Current.Parent ?? parent;
            place = parent.Children.Count;
            open.RemoveAt(open.Count - 1);
        }
        var element = Made(token, space);
        parent.Insert(place, element);
        open.Add(element);
        return element;
    }

    void Open(HtmlToken token, HtmlElement parent)
    {
        var element = Made(token, HtmlSpace.Html);
        parent.Add(element);
        open.Add(element);
    }

    /// <summary>Attributes of a page have small letters; those of drawings stay as they are written (viewBox).</summary>
    static HtmlElement Made(HtmlToken token, HtmlSpace space) =>
        new(token.Name, space == HtmlSpace.Html ? [.. token.Attributes.Select(a => (HtmlTokens.Small(a.Name), a.Value))] : token.Attributes, space);

    void Write(string text)
    {
        if (text.Length == 0)
            return;
        var (parent, place) = Where();
        if (place > 0 && parent.Children[place - 1] is HtmlText before)
            before.Add(text);
        else
            parent.Insert(place, new HtmlText(text));
    }

    /// <summary>An element that holds nothing but text up to its end tag.</summary>
    bool Raw(HtmlToken token, bool decoded)
    {
        Insert(token);
        tokens.Raw(token.Name, decoded);
        (back, mode) = (mode, Mode.Text);
        return true;
    }

    // --- Elements for looks ------------------------------------------------------------------------------------------------------

    void Format(HtmlElement element)
    {
        // Of elements that are all the same three go on, no more.
        var (same, count) = (-1, 0);
        for (var i = formatting.Count - 1; i >= 0 && formatting[i] is { } other; i--)
        {
            if (other.Name == element.Name && other.Attributes.Count == element.Attributes.Count && other.Attributes.All(a => element.Attribute(a.Name) == a.Value) && ++count == 3)
                same = i;
        }
        if (same >= 0)
            formatting.RemoveAt(same);
        formatting.Add(element);
        if (formatting.Count > MostFormatting)
            formatting.RemoveAt(0);
    }

    /// <summary>Forgets those up to the mark a cell or an object set.</summary>
    void Unformat()
    {
        while (formatting.Count > 0)
        {
            var last = formatting[^1];
            formatting.RemoveAt(formatting.Count - 1);
            if (last == null)
                return;
        }
    }

    /// <summary>Opens those anew that were closed by the end of another element, though nobody closed them.</summary>
    void Reformat()
    {
        var from = formatting.Count;
        while (from > 0 && formatting[from - 1] is { } element && !open.Contains(element))
            from--;
        for (; from < formatting.Count; from++)
            formatting[from] = Insert(new HtmlToken(HtmlTokenKind.Start, formatting[from]!.Name, [.. formatting[from]!.Attributes], false));
    }

    /// <summary>
    /// Ends an element for looks where others that began in it are still open: these keep their looks, and what follows them
    /// has none of it ("adoption agency" in the standard). False where there is none of the name.
    /// </summary>
    bool Adopt(string name)
    {
        if (Current.Name == name && Current.Space == HtmlSpace.Html && !formatting.Contains(Current))
        {
            open.RemoveAt(open.Count - 1);
            return true;
        }
        for (var turns = 0; turns < 8; turns++)
        {
            var listed = formatting.FindLastIndex(e => e == null || e.Name == name);
            if (listed < 0 || formatting[listed] is not { } element)
                return turns > 0;
            var opened = open.IndexOf(element);
            if (opened < 0)
            {
                formatting.RemoveAt(listed);
                return true;
            }
            if (!InScopeOf(element))
                return true;
            var furthest = open.FindIndex(opened + 1, IsSpecial);
            if (furthest < 0)
            {
                open.RemoveRange(opened, open.Count - opened);
                formatting.RemoveAt(listed);
                return true;
            }
            var block = open[furthest];
            var above = open[opened - 1];
            var (bookmark, last) = (listed, block);
            var node = furthest;
            for (var inner = 1; ; inner++)
            {
                node--;
                var next = open[node];
                if (next == element)
                    break;
                var at = formatting.IndexOf(next);
                if (inner > 3 && at >= 0)
                {
                    formatting.RemoveAt(at);
                    if (at < bookmark)
                        bookmark--;
                    at = -1;
                }
                if (at < 0)
                {
                    open.RemoveAt(node);
                    continue;
                }
                var copy = new HtmlElement(next.Name, next.Attributes);
                (formatting[at], open[node]) = (copy, copy);
                if (last == block)
                    bookmark = at + 1;
                copy.Add(last);
                last = copy;
            }
            last.Parent?.Remove(last);
            // Within a table it goes before that, as everything that has no place there.
            isFostering = true;
            var (parent, place) = Where(above);
            isFostering = false;
            parent.Insert(place, last);
            var made = new HtmlElement(element.Name, element.Attributes);
            block.Give(made);
            block.Add(made);
            listed = formatting.IndexOf(element);
            formatting.RemoveAt(listed);
            formatting.Insert(Math.Clamp(listed < bookmark ? bookmark - 1 : bookmark, 0, formatting.Count), made);
            open.Remove(element);
            open.Insert(open.IndexOf(block) + 1, made);
        }
        return true;
    }

    bool InScopeOf(HtmlElement element)
    {
        for (var i = open.Count - 1; i >= 0 && open[i] != element; i--)
        {
            if (open[i].Space != HtmlSpace.Html ? IsSpecial(open[i]) : open[i].Name is "applet" or "caption" or "html" or "table" or "td" or "th" or "marquee" or "object" or "template")
                return false;
        }
        return true;
    }
}
