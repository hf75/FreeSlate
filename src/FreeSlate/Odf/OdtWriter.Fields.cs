using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate.Docx;

namespace FreeSlate.Odf;

// Fields: those OpenDocument has too in its words, all others as marks round what they show, with Word's code for whoever knows it.
sealed partial class OdtWriter
{
    const string Marked = "vnd.oasis.opendocument.field.";

    /// <summary>
    /// Our own word for the code of a field with fields in it, each within these brackets with what it shows behind the bar (other programs
    /// have the code with what those showed), and the signs themselves.
    /// </summary>
    internal const string NestedCode = "freeslate.nested";
    internal const char FieldOpens = '\u2983', FieldShows = '\u2999', FieldCloses = '\u2984';

    /// <summary>The number of a page so many pages on, as Word calculates it: "= { PAGE } + 1".</summary>
    [GeneratedRegex(@"^\s*=\s*\u2983\s*PAGE\s*(\\\*\s*\w+\s*)*(\u2999[^\u2984]*)?\u2984\s*(?<way>[+-])\s*(?<by>\d{1,3})\s*(\\\*\s*\w+\s*)*$", RegexOptions.IgnoreCase)]
    internal static partial Regex PageAway();

    /// <summary>The counters of the text's sequences, and the variables its fields show with their values.</summary>
    readonly SortedSet<string> sequences = new(StringComparer.Ordinal);
    readonly SortedDictionary<string, string> variables = new(StringComparer.Ordinal);
    int references;

    /// <summary>What stands before the text itself: the counters and variables its fields name.</summary>
    IEnumerable<XElement> Declarations()
    {
        // The programs know these whether anybody counts in them or not.
        var counters = sequences.Union(["Illustration", "Table", "Text", "Drawing", "Figure"], StringComparer.Ordinal).ToList();
        if (sequences.Count > 0)
            yield return new XElement(Text("sequence-decls"), counters.Select(name => new XElement(Text("sequence-decl"), new XAttribute(Text("display-outline-level"), 0), new XAttribute(Text("name"), name))));
        if (variables.Count > 0)
            yield return new XElement(Text("user-field-decls"), variables.Select(v => new XElement(Text("user-field-decl"), new XAttribute(OdfNs.Office + "value-type", "string"), new XAttribute(OdfNs.Office + "string-value", v.Value),
                new XAttribute(Text("name"), v.Key))));
    }

    /// <summary>The names of the bookmarks the text has from their beginning to their end, with the note each stands round.</summary>
    Dictionary<string, (bool Endnote, string Id)?> Bookmarks => bookmarks ??= ReadBookmarks();
    Dictionary<string, (bool Endnote, string Id)?>? bookmarks;

    Dictionary<string, (bool, string)?> ReadBookmarks()
    {
        var result = new Dictionary<string, (bool, string)?>(StringComparer.OrdinalIgnoreCase);
        var open = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var e in context.Document.Descendants().Where(e => e.Name.Namespace == W))
        {
            switch (e.Name.LocalName)
            {
                case "bookmarkStart" when e.Attr("id") is { } id && e.Attr("name") is { Length: > 0 } name:
                    open[id] = name;
                    break;
                case "bookmarkEnd" when e.Attr("id") is { } id && open.Remove(id, out var name):
                    result.TryAdd(name, null);
                    break;
                case "footnoteReference" or "endnoteReference" when e.Attr("id") is { } note:
                    foreach (var name in open.Values)
                        result.TryAdd(name, (e.Name.LocalName == "endnoteReference", note));
                    break;
            }
        }
        return result;
    }

    /// <summary>The words of a field's code: its kind, its arguments without their quotes, and its switches.</summary>
    internal static List<string> WordsOf(string code)
    {
        var words = new List<string>();
        var word = new StringBuilder();
        void End()
        {
            if (word.Length > 0)
                words.Add(word.ToString());
            word.Clear();
        }
        for (var i = 0; i < code.Length; i++)
        {
            var c = code[i];
            if (c is '"' or '\u201C' or '\u201D' or '\u201E')
            {
                End();
                for (i++; i < code.Length && code[i] is not ('"' or '\u201C' or '\u201D'); i++)
                {
                    if (code[i] == '\\' && i + 1 < code.Length && code[i + 1] is '\\' or '"')
                        i++;
                    word.Append(code[i]);
                }
                words.Add(word.ToString());
                word.Clear();
            }
            else if (char.IsWhiteSpace(c))
                End();
            else if (c == '\\' && i + 1 < code.Length && !char.IsWhiteSpace(code[i + 1]))
            {
                End();
                words.Add(code.Substring(i, 2));
                i++;
            }
            else
                word.Append(c);
        }
        End();
        return words;
    }

    /// <summary>A date's or a time's picture of Word as a data style; null for one without any part of either.</summary>
    string? DateStyle(string picture, string? language)
    {
        var parts = new List<XElement>();
        var between = new StringBuilder();
        void Flush()
        {
            if (between.Length > 0)
                parts.Add(new XElement(OdfNs.Number + "text", between.ToString()));
            between.Clear();
        }
        XElement Part(string name, bool whole, bool worded = false)
        {
            Flush();
            var part = new XElement(OdfNs.Number + name, whole ? new XAttribute(OdfNs.Number + "style", "long") : null, worded ? new XAttribute(OdfNs.Number + "textual", "true") : null);
            parts.Add(part);
            return part;
        }
        var (dated, timed) = (false, false);
        for (var i = 0; i < picture.Length;)
        {
            var c = picture[i];
            if (c == '\'')
            {
                var end = picture.IndexOf('\'', i + 1);
                between.Append(picture, i + 1, (end < 0 ? picture.Length : end) - i - 1);
                i = end < 0 ? picture.Length : end + 1;
                continue;
            }
            if (picture.AsSpan(i).StartsWith("am/pm", StringComparison.OrdinalIgnoreCase))
            {
                (_, timed) = (Part("am-pm", false), true);
                i += 5;
                continue;
            }
            var count = 1;
            while (i + count < picture.Length && picture[i + count] == c)
                count++;
            switch (c)
            {
                case 'd' or 'D':
                    Part(count > 2 ? "day-of-week" : "day", count is 2 or > 3);
                    dated = true;
                    break;
                case 'M':
                    Part("month", count is 2 or > 3, count > 2);
                    dated = true;
                    break;
                case 'y' or 'Y':
                    Part("year", count > 2);
                    dated = true;
                    break;
                case 'h' or 'H':
                    Part("hours", count > 1);
                    timed = true;
                    break;
                case 'm':
                    Part("minutes", count > 1);
                    timed = true;
                    break;
                case 's' or 'S':
                    Part("seconds", count > 1);
                    timed = true;
                    break;
                default:
                    between.Append(c, count);
                    break;
            }
            i += count;
        }
        Flush();
        if (!dated && !timed)
            return null;
        var style = new XElement(OdfNs.Number + (dated ? "date-style" : "time-style"));
        if (language?.Split('-') is [{ Length: 2 or 3 } spoken, ..] tags)
            style.Add(new XAttribute(OdfNs.Number + "language", spoken.ToLowerInvariant()), tags.Skip(1).FirstOrDefault(t => t.Length == 2) is { } country ? new XAttribute(OdfNs.Number + "country", country.ToUpperInvariant()) : null);
        style.Add(parts);
        return output.Styles.Data(style);
    }

    /// <summary>A date or a time that is worked out anew.</summary>
    XElement DateField(string name, string? picture, string? language, string shown, bool still = false) => new(Text(name), picture != null && DateStyle(picture, language) is { } style ? new XAttribute(Style("data-style-name"), style) : null,
        still ? new XAttribute(Text("fixed"), "true") : null, shown);

    sealed partial class Flow
    {
        /// <summary>A field that has begun.</summary>
        sealed class Field(XElement? begin, Field? around = null)
        {
            readonly Field? outer = around?.Outermost, inner = around?.Innermost;

            /// <summary>
            /// The outermost and the innermost of the fields whose code is being read, itself and those around it: null where all are at what
            /// they show. Each knows its own, as fields may lie in each other by the thousand, and every piece of text asks.
            /// </summary>
            public Field? Outermost => outer ?? (InResult ? null : this);
            public Field? Innermost => InResult ? inner : this;

            /// <summary>Its first sign, which holds what a field of a form is told.</summary>
            public XElement? Begin { get; } = begin;
            public StringBuilder Code { get; } = new();

            /// <summary>Its code with the fields in it (see <see cref="NestedCode"/>), and whether there are any.</summary>
            public StringBuilder Whole { get; } = new();
            public bool Nests { get; set; }

            /// <summary>The properties of its code's first letters.</summary>
            public XElement? Properties { get; set; }
            public bool InResult { get; set; }

            /// <summary>Where what it shows begins.</summary>
            public XElement? Marker { get; set; }

            /// <summary>What it has come to: a link, nothing but what it shows, or marks round that.</summary>
            public (string Href, string? Title, string? Frame, string? Letters)? Link { get; set; }
            public bool Passed { get; set; }
            public bool Started { get; set; }
            public bool Simple { get; init; }

            public List<string> Words => words ??= WordsOf(Code.ToString());
            List<string>? words;
            public string Type => Words is [var first, ..] ? first.StartsWith('=') ? "=" : first.ToUpperInvariant() : "";
            public bool Locked => Begin.Attr("fldLock") is "1" or "true" or "on";

            /// <summary>The word behind a switch.</summary>
            public string? Switch(string name) => Words.IndexOf(name) is >= 0 and var at && at + 1 < Words.Count ? Words[at + 1] : null;
            public bool Has(string name) => Words.Contains(name);

            /// <summary>Its first word that is no switch.</summary>
            public string? First => Words.Count > 1 && !Words[1].StartsWith('\\') ? Words[1] : null;
            public bool Merged => Words.Contains("MERGEFORMAT", StringComparer.OrdinalIgnoreCase);
        }

        readonly Stack<Field> fields = new();

        /// <summary>How far the text of a cell keeps from its lines at both sides.</summary>
        public (double Left, double Right) Rim { get; init; }

        /// <summary>Whether this is a cell that is calculated: the field within it is not told then.</summary>
        public bool Calculated { get; init; }

        /// <summary>Whether what is read now is the code of a field rather than what is seen.</summary>
        bool Instructing => fields.TryPeek(out var last) && last.Outermost != null;

        /// <summary>The field whose code is being read, with all that stands in it.</summary>
        Field Outer => fields.Peek().Outermost!;

        void BeginField(XElement? begin, Line line)
        {
            if (Instructing)
            {
                Outer.Whole.Append(FieldOpens);
                Outer.Nests = true;
            }
            fields.Push(new Field(begin, fields.TryPeek(out var around) ? around : null) { Simple = begin == null });
        }

        /// <summary>The code a field within the code of another works out belongs to that one's.</summary>
        void Gather(string text, XElement? properties)
        {
            var field = fields.Peek().Innermost!;
            field.Code.Append(text);
            Outer.Whole.Append(text);
            if (text.AsSpan().Trim().Length > 0)
                field.Properties ??= properties;
        }

        void BeginResult(Line line)
        {
            var field = fields.Peek();
            field.InResult = true;
            if (Instructing)
            {
                Outer.Whole.Append(FieldShows);
                return;
            }
            if (Calculated && field.Type == "=")
            {
                field.Passed = true;
                return;
            }
            switch (field.Type)
            {
                case "HYPERLINK":
                    string? target = null;
                    for (var i = 1; i < field.Words.Count; i++)
                    {
                        if (field.Words[i] is "\\l" or "\\o" or "\\t" or "\\s")
                            i++;
                        else if (!field.Words[i].StartsWith('\\'))
                            target ??= field.Words[i];
                    }
                    if ((field.Switch("\\l") ?? field.Switch("\\s")) is { } place)
                        target += "#" + place;
                    if (target == null)
                    {
                        field.Passed = true;
                        return;
                    }
                    field.Link = (Address(target), field.Switch("\\o"), field.Switch("\\t"), LinkStyle(Following(field.Begin)));
                    var (href, title, frame, letters) = field.Link.Value;
                    line.OpenLink(href, title, frame, letters);
                    return;
                case "INCLUDEPICTURE" or "INCLUDETEXT" or "EMBED" or "LINK" or "SHAPE" or "CONTROL" or "TOC" or "INDEX" or "BIBLIOGRAPHY" or "RD" or "":
                    field.Passed = true;
                    return;
            }
            line.Stand(field.Marker = new XElement("field"));
        }

        /// <summary>The runs a field shows, from its first sign on.</summary>
        static IEnumerable<XElement> Following(XElement? begin)
        {
            var depth = 0;
            var showing = false;
            foreach (var e in begin?.Ancestors(W + "p").FirstOrDefault()?.Descendants(W + "r").SkipWhile(r => !r.Descendants().Contains(begin)) ?? [])
            {
                foreach (var sign in e.Elements(W + "fldChar"))
                {
                    depth += sign.Attr("fldCharType") switch { "begin" => 1, "end" => -1, _ => 0 };
                    showing |= depth == 1 && sign.Attr("fldCharType") == "separate";
                }
                if (depth <= 0)
                    yield break;
                if (showing && depth == 1 && e.Elements(W + "t").Any())
                    yield return e;
            }
        }

        /// <summary>The links that are open where a paragraph begins go on in it.</summary>
        void Reopen(Line line)
        {
            foreach (var field in fields.Reverse())
            {
                if (field.Link is var (href, title, frame, letters))
                    line.OpenLink(href, title, frame, letters);
            }
        }

        void EndField(Line line, XElement? ended)
        {
            var field = fields.Pop();
            if (Instructing)
            {
                Outer.Whole.Append(FieldCloses);
                return;
            }
            if (field.Link != null)
            {
                line.CloseLink();
                return;
            }
            if (field.Passed)
                return;
            if (field.Started)
            {
                line.Put(null, new XElement(OdfNs.Field + "fieldmark-end"));
                return;
            }
            if (field.Type is "FORMCHECKBOX" or "FORMDROPDOWN" && field.Marker is { } shows && shows.Parent == line.Holder)
            {
                // They show what they are set to, whatever stands in the file for it.
                foreach (var node in shows.NodesAfterSelf().ToList())
                    node.Remove();
                shows.Remove();
                Alone(field, line, ended);
                return;
            }
            if (field.Marker is not { } marker)
            {
                Alone(field, line, ended);
                return;
            }
            var result = marker.NodesAfterSelf().ToList();
            // It looks as most of what it shows does, the letters without a span among them.
            var looks = new List<(string? Style, int Letters)>();
            var shown = new StringBuilder();
            bool Shows(string? look, string letters)
            {
                shown.Append(letters);
                var at = looks.FindIndex(l => l.Style == look);
                if (at < 0)
                    looks.Add((look, letters.Length));
                else
                    looks[at] = (look, looks[at].Letters + letters.Length);
                return true;
            }
            bool Simple(XNode node, string? look) => node switch
            {
                XText text => Shows(look, text.Value),
                XElement e when e.Name == Text("s") => Shows(look, new string(' ', OdfUnits.Whole((string?)e.Attribute(Text("c"))) ?? 1)),
                XElement e when e.Name == Text("tab") => Shows(look, "\t"),
                XElement e when e.Name == Text("line-break") => Shows(look, " "),
                XElement e when e.Name == Text("span") => e.Nodes().ToList().All(n => Simple(n, (string?)e.Attribute(Text("style-name")))),
                XElement e => Unseen(e),
                _ => false,
            };
            var said = marker.Parent == line.Holder && result.All(n => Simple(n, null)) ? ElementOf(field, shown.ToString(), writer.LooksOf(line.StyleId, field.Properties, tableRun).Format.Language) : null;
            var style = looks.Count > 0 ? looks.MaxBy(l => l.Letters).Style : null;
            if (said == null)
            {
                // The mark has the letters of the code, which what is worked out for it takes over.
                var letters = field.Simple ? null : line.SpanOf(writer.LooksOf(line.StyleId, field.Properties, tableRun).Said, field.Properties.Child("rStyle").Val());
                marker.ReplaceWith(letters != null ? new XElement(Text("span"), new XAttribute(Text("style-name"), letters), MarkOf(field)) : MarkOf(field));
                line.Put(null, new XElement(OdfNs.Field + "fieldmark-end"));
                return;
            }
            // Numbers of pages look like the code that asks for them, all else like what it was.
            if (field.Type is "PAGE" or "NUMPAGES" or "SECTIONPAGES" or "PAGEREF" && !field.Merged)
                style = field.Simple ? null : line.SpanOf(writer.LooksOf(line.StyleId, field.Properties, tableRun).Said, field.Properties.Child("rStyle").Val());
            var marks = result.SelectMany(n => n is XElement e ? e.DescendantsAndSelf().Where(Unseen) : []).Select(e => new XElement(e)).ToList();
            foreach (var node in result)
                node.Remove();
            marker.ReplaceWith(marks.Where(m => m.Name.LocalName != "change-end"), style != null ? new XElement(Text("span"), new XAttribute(Text("style-name"), style), said) : said, marks.Where(m => m.Name.LocalName == "change-end"));
            line.Spaced();
        }

        /// <summary>Whether an element only marks a place in the text.</summary>
        static bool Unseen(XElement e) => e.Name.Namespace == OdfNs.Text && e.Name.LocalName is "change-start" or "change-end" or "change" or "bookmark" or "bookmark-start" or "bookmark-end" || e.Name == OdfNs.Office + "annotation-end";

        /// <summary>The beginning of a field OpenDocument has no word for: what it shows stands behind it.</summary>
        static XElement MarkOf(Field field)
        {
            static XElement Param(string name, string value) => new(OdfNs.Field + "param", new XAttribute(OdfNs.Field + "name", name), new XAttribute(OdfNs.Field + "value", value));
            var form = field.Begin.Child("ffData");
            if (field.Type == "FORMTEXT")
            {
                return new XElement(OdfNs.Field + "fieldmark-start", new XAttribute(Text("name"), form.Child("name").Val() ?? ""), new XAttribute(OdfNs.Field + "type", Marked + "FORMTEXT"),
                    form.Child("helpText").Attr("val") is { } help ? Param("Description", help) : null, form.Child("name").Val() is { Length: > 0 } name ? Param("Name", name) : null,
                    form.Child("textInput").Child("type").Val() is { } type ? Param("Type", type) : null, form.Child("textInput").Child("maxLength").Val() is { } longest ? Param("MaxLength", longest) : null,
                    form.Child("textInput").Child("default").Val() is { } preset ? Param("Content", preset) : null, form.Child("textInput").Child("format").Val() is { } format ? Param("Format", format) : null);
            }
            return new XElement(OdfNs.Field + "fieldmark-start", new XAttribute(Text("name"), ""), new XAttribute(OdfNs.Field + "type", Marked + "UNHANDLED"), Param(Marked + "code", field.Code.ToString()),
                field.Nests ? Param(NestedCode, field.Whole.ToString()) : null);
        }

        /// <summary>A field that shows nothing the file has kept.</summary>
        void Alone(Field field, Line line, XElement? ended)
        {
            var properties = field.Properties ?? ended;
            var (format, said) = writer.LooksOf(line.StyleId, properties, tableRun);
            var style = line.SpanOf(said, properties.Child("rStyle").Val());
            static XElement Param(string name, string value) => new(OdfNs.Field + "param", new XAttribute(OdfNs.Field + "name", name), new XAttribute(OdfNs.Field + "value", value));
            var form = field.Begin.Child("ffData");
            XElement Fieldmark(string type, params object?[] content) => new(OdfNs.Field + "fieldmark", new XAttribute(Text("name"), form.Child("name").Val() ?? ""), new XAttribute(OdfNs.Field + "type", Marked + type), content);
            switch (field.Type)
            {
                case "FORMCHECKBOX":
                    var box = form.Child("checkBox");
                    var on = box.Child("checked") is { } set ? set.OnOff() ?? true : box.Child("default").Val() is "1" or "true" or "on";
                    line.Put(style, Fieldmark("FORMCHECKBOX", form.Child("name").Val() is { Length: > 0 } name ? Param("Name", name) : null, Param("Checkbox_Checked", on ? "true" : "false"),
                        box.Child("size").Val() is { } high ? Param("Checkbox_Size", high) : null));
                    return;
                case "FORMDROPDOWN":
                    var list = form.Child("ddList");
                    var chosen = list.Child("result").Val() ?? list.Child("default").Val() ?? "0";
                    line.Put(style, Fieldmark("FORMDROPDOWN", list?.Elements(W + "listEntry").Select(e => Param("Dropdown_ListEntry", e.Val() ?? "")), Param("Dropdown_Selected", chosen)));
                    return;
                case "MACROBUTTON" or "GOTOBUTTON":
                    // What is behind the macro's name is shown.
                    var words = field.Code.ToString().TrimStart();
                    for (var i = 0; i < 2; i++)
                        words = words[(words.IndexOf(' ', StringComparison.Ordinal) is >= 0 and var space ? space : words.Length)..].TrimStart();
                    line.Put(style, new XElement(Text("placeholder"), new XAttribute(Text("placeholder-type"), "text"), words.TrimEnd()));
                    return;
                case "LISTNUM" or "AUTONUM" or "AUTONUMLGL" or "AUTONUMOUT" when field.Begin != null && writer.Counted.GetValueOrDefault(field.Begin) is { Length: > 0 } number:
                    // Word counts these itself and saves nothing: other programs show the number as it stands here.
                    line.Put(style, MarkOf(field));
                    line.Say(number, style);
                    line.Put(null, new XElement(OdfNs.Field + "fieldmark-end"));
                    return;
                case "SYMBOL" when field.First is { } code && (code.StartsWith("0x", StringComparison.OrdinalIgnoreCase) ? int.TryParse(code[2..], NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var sign)
                    : int.TryParse(code, NumberStyles.None, CultureInfo.InvariantCulture, out sign)) && sign is > 31 and < 0xD800:
                    var symbol = format.Clone();
                    if (field.Switch("\\f") is { } font)
                        (symbol.Ascii, symbol.HAnsi, symbol.AsciiTheme, symbol.HAnsiTheme) = (font, font, null, null);
                    if (double.TryParse(field.Switch("\\s"), NumberStyles.Float, CultureInfo.InvariantCulture, out var size))
                        symbol.Size = size;
                    line.Say(((char)sign).ToString(), line.SpanOf(writer.Letters(symbol), properties.Child("rStyle").Val()));
                    return;
                case "XE" when field.First is { } entry:
                    var keys = Levels(entry);
                    if (keys.Count == 0)
                        break;
                    line.Note(new XElement(Text("alphabetical-index-mark"), new XAttribute(Text("string-value"), keys[^1]), keys.Count > 1 ? new XAttribute(Text("key1"), keys[0]) : null, keys.Count > 2 ? new XAttribute(Text("key2"), keys[1]) : null));
                    return;
                case "TC" when field.First is { } entry:
                    line.Note(new XElement(Text("toc-mark"), new XAttribute(Text("string-value"), entry), new XAttribute(Text("outline-level"), Math.Clamp(OdfUnits.Whole(field.Switch("\\l")) ?? 1, 1, 9))));
                    return;
            }
            if (field.Type.Length == 0)
                return;
            if (ElementOf(field, field.Type is "PAGE" or "NUMPAGES" ? "1" : "", format.Language) is { } said2 && FieldInline.IsPageField(field.Code.ToString()))
            {
                line.Put(style, said2);
                return;
            }
            line.Note(MarkOf(field));
            line.Note(new XElement(OdfNs.Field + "fieldmark-end"));
        }

        /// <summary>The levels of an index's entry, from the first word to the last.</summary>
        static List<string> Levels(string entry)
        {
            var result = new List<string>();
            var word = new StringBuilder();
            for (var i = 0; i < entry.Length; i++)
            {
                if (entry[i] == '\\' && i + 1 < entry.Length)
                    word.Append(entry[++i]);
                else if (entry[i] == ':')
                {
                    result.Add(word.ToString().Trim());
                    word.Clear();
                }
                else
                    word.Append(entry[i]);
            }
            result.Add(word.ToString().Trim());
            result.RemoveAll(w => w.Length == 0);
            return result;
        }

        /// <summary>A field in OpenDocument's words, with what it shows until somebody works it out; null for one it does not have.</summary>
        XElement? ElementOf(Field field, string shown, string? language)
        {
            // The last way to write numbers counts, but that which keeps a look.
            string? written = null;
            for (var i = 0; i + 1 < field.Words.Count; i++)
            {
                if (field.Words[i] == "\\*" && NumberText.FieldFormat(field.Words[i + 1]) is { } format)
                    written = FormatOf(format);
            }
            XAttribute? Written(string? otherwise = null) => (written ?? otherwise) is { } said ? new XAttribute(Style("num-format"), said) : null;
            XElement Dated(string name) => writer.DateField(name, field.Switch("\\@"), language, shown, field.Locked);
            XElement Plain(string name) => new(Text(name), field.Locked ? new XAttribute(Text("fixed"), "true") : null, shown);
            var first = field.First;
            if (field.Type == "CITATION" && shown.Length > 0)
                return writer.CitationOf(field.Begin, field.Code.ToString(), shown);
            if (field.Type is "=" or "IF" && Original(field.Begin, field.Code.ToString()) is { } original)
            {
                if (field.Type == "IF")
                {
                    return new XElement(Text("conditional-text"), new XAttribute(Text("condition"), original), new XAttribute(Text("string-value-if-true"), field.Words is [.., var then, _] ? then : ""),
                        new XAttribute(Text("string-value-if-false"), field.Words is [.., var otherwise] ? otherwise : ""), shown);
                }
                var worth = FieldFormula.Sum(shown, writer.context.Culture)?.Value ?? 0;
                return new XElement(Text((string?)field.Begin?.Attribute(Wml.Own + "as") ?? "expression"), new XAttribute(Text("formula"), original), new XAttribute(OdfNs.Office + "value-type", "float"), new XAttribute(OdfNs.Office + "value", OdfCalc.Text(worth)),
                    !writer.marking && OdfCalc.Look(shown, worth, writer.context.Culture, out _) is { } look ? new XAttribute(Style("data-style-name"), output.Styles.Data(look)) : null, shown);
            }
            if (field.Nests)
            {
                // Only the numbers of other pages have a word here.
                if (PageAway().Match(field.Whole.ToString()) is not { Success: true } away)
                    return null;
                var (by, back) = (int.Parse(away.Groups["by"].Value, CultureInfo.InvariantCulture), away.Groups["way"].Value == "-");
                return new XElement(Text("page-number"), new XAttribute(Text("select-page"), by != 1 ? "current" : back ? "previous" : "next"), by != 1 ? new XAttribute(Text("page-adjust"), back ? -by : by) : null, Written(), shown);
            }
            switch (field.Type)
            {
                case "PAGE":
                    return new XElement(Text("page-number"), new XAttribute(Text("select-page"), "current"), Written(), shown);
                case "NUMPAGES":
                    return new XElement(Text("page-count"), Written("1"), shown);
                case "NUMWORDS":
                    return new XElement(Text("word-count"), Written("1"), shown);
                case "NUMCHARS":
                    return new XElement(Text("character-count"), Written("1"), shown);
                case "DATE" or "TIME":
                    return Dated(field.Type.ToLowerInvariant());
                case "CREATEDATE":
                    return Dated("creation-date");
                case "SAVEDATE":
                    return Dated("modification-date");
                case "PRINTDATE":
                    return Dated("print-date");
                case "TITLE" or "SUBJECT" or "KEYWORDS" when first == null:
                    return Plain(field.Type.ToLowerInvariant());
                case "COMMENTS" when first == null:
                    return Plain("description");
                case "USERNAME" when first == null:
                    return Plain("author-name");
                case "USERINITIALS" when first == null:
                    return Plain("author-initials");
                case "AUTHOR" when first == null:
                    return Plain("initial-creator");
                case "LASTSAVEDBY":
                    return Plain("creator");
                case "REVNUM":
                    return Plain("editing-cycles");
                case "FILENAME":
                    return new XElement(Text("file-name"), new XAttribute(Text("display"), field.Has("\\p") ? "full" : "name-and-extension"), field.Locked ? new XAttribute(Text("fixed"), "true") : null, shown);
                case "TEMPLATE":
                    return new XElement(Text("template-name"), new XAttribute(Text("display"), field.Has("\\p") ? "full" : "name-and-extension"), shown);
                case "STYLEREF" when ((string?)field.Begin?.Attribute(Wml.Own + "chapter"))?.Split(' ') is [var under, var what, ..]:
                    return new XElement(Text("chapter"), new XAttribute(Text("display"), what), new XAttribute(Text("outline-level"), under), shown);
                case "STYLEREF" when first != null:
                    // The field may call the style by the name Word shows for it in another language, of which its id was made.
                    var said = Called(first, "paragraph") ?? Called(first, "character");
                    var level = first.Length == 1 && first[0] is >= '1' and <= '9' ? first[0] - '0'
                        : (first.StartsWith("Überschrift ", StringComparison.OrdinalIgnoreCase) ? "heading " + first[12..] : said?.Type == "paragraph" ? said.Name : null) is { } name
                            && name.StartsWith("heading ", StringComparison.OrdinalIgnoreCase) && OdfUnits.Whole(name[8..]) is >= 1 and <= 9 and var heading ? heading : 0;
                    StyleDefinition? Called(string shown, string type) => styles.IdByName(shown, type) is { } id ? styles.Find(id)
                        : styles.Find(shown) is { } exact && exact.Type == type ? exact : StyleSheet.IdOfShown(shown) is { } made && styles.Find(made) is { } like && like.Type == type ? like : null;
                    var numbered = field.Has("\\n") || field.Has("\\r") || field.Has("\\w") || field.Has("\\s");
                    if (level > 0 && !field.Has("\\l") && !field.Has("\\t"))
                        return new XElement(Text("chapter"), new XAttribute(Text("display"), numbered ? "number" : "name"), new XAttribute(Text("outline-level"), level), shown);
                    // What the standard's field of chapters cannot say: LibreOffice's own, which calls the style by the name people see.
                    if (field.Has("\\s") || field.Has("\\p"))
                        return null;
                    var styleName = level > 0 ? "heading " + level.ToString(CultureInfo.InvariantCulture) : said?.Name ?? first;
                    var nearest = styles.IdByName(styleName, "paragraph") is { } ofLines && writer.paragraphs.TryGetValue(ofLines, out var named) ? named.Name
                        : styles.IdByName(styleName, "character") is { } ofLetters && writer.letters.TryGetValue(ofLetters, out var marked) ? marked.Name : null;
                    return nearest == null ? null : new XElement(Loext("style-ref"),
                        new XAttribute(Text("reference-format"), field.Has("\\w") ? "number-all-superior" : field.Has("\\r") ? "number" : field.Has("\\n") ? "number-no-superior" : "text"),
                        new XAttribute(Text("ref-name"), OdfStyles.Decode(nearest)), field.Has("\\l") ? new XAttribute(Loext("reference-from-bottom"), "true") : null,
                        numbered && field.Has("\\t") ? new XAttribute(Loext("reference-hide-non-numerical"), "true") : null, shown);
                case "SEQ" when first != null && !field.Has("\\h"):
                    writer.sequences.Add(first);
                    var formula = field.Switch("\\r") is { } reset && OdfUnits.Whole(reset) is { } from ? from.ToString(CultureInfo.InvariantCulture) : field.Has("\\c") ? first : first + "+1";
                    return new XElement(Text("sequence"), new XAttribute(Text("ref-name"), "ref" + first + (writer.references++).ToString(CultureInfo.InvariantCulture)), new XAttribute(Text("name"), first),
                        new XAttribute(Text("formula"), "ooow:" + formula), Written("1"), shown);
                case "PAGEREF" when first != null && writer.Bookmarks.ContainsKey(first) && !field.Has("\\p"):
                    return new XElement(Text("bookmark-ref"), new XAttribute(Text("reference-format"), "page"), new XAttribute(Text("ref-name"), first), shown);
                case "NOTEREF" when first != null && writer.Bookmarks.GetValueOrDefault(first) is var (endnote, note) && !field.Has("\\p"):
                    return new XElement(Text("note-ref"), new XAttribute(Text("note-class"), endnote ? "endnote" : "footnote"), new XAttribute(Text("reference-format"), "text"), new XAttribute(Text("ref-name"), NoteName(endnote, note)), shown);
                case "REF" when first != null && writer.Bookmarks.ContainsKey(first) && !field.Has("\\f") && !field.Has("\\d"):
                    return Referring(field, first, shown);
                case "DOCVARIABLE" when first != null:
                    writer.variables.TryAdd(first, writer.context.Settings.Child("docVars")?.Elements(W + "docVar").FirstOrDefault(v => string.Equals(v.Attr("name"), first, StringComparison.OrdinalIgnoreCase)).Attr("val") ?? shown);
                    return new XElement(Text("user-field-get"), new XAttribute(Text("name"), first), shown);
                case "DOCPROPERTY" when first != null:
                    return first.ToUpperInvariant() switch
                    {
                        "TITLE" => Plain("title"), "SUBJECT" => Plain("subject"), "KEYWORDS" => Plain("keywords"), "COMMENTS" => Plain("description"), "AUTHOR" => Plain("initial-creator"), "LASTAUTHOR" => Plain("creator"),
                        _ => new XElement(Text("user-defined"), new XAttribute(Text("name"), first), shown),
                    };
                case "MERGEFIELD" when first != null && !field.Has("\\b") && !field.Has("\\f"):
                    return new XElement(Text("database-display"), new XAttribute(Text("table-name"), ""), new XAttribute(Text("table-type"), "table"), new XAttribute(Text("column-name"), first), new XAttribute(Text("database-name"), ""), shown);
                case "FILLIN":
                    return new XElement(Text("text-input"), new XAttribute(Text("description"), first ?? ""), shown);
                default:
                    // A bookmark's name alone refers to it.
                    return field.Words.Count > 0 && writer.Bookmarks.ContainsKey(field.Words[0]) ? Referring(field, field.Words[0], shown) : null;
            }
        }

        static XElement Referring(Field field, string name, string shown) => new(Text("bookmark-ref"), new XAttribute(Text("reference-format"),
            field.Has("\\r") ? "number" : field.Has("\\n") ? "number-no-superior" : field.Has("\\w") ? "number-all-superior" : field.Has("\\p") ? "direction" : "text"), new XAttribute(Text("ref-name"), name), shown);

        static string NoteName(bool endnote, string id) => (endnote ? "edn" : "ftn") + id;

        // Indexes.

        /// <summary>An index whose lines are being written.</summary>
        /// <param name="End">The sign that ends its field.</param>
        /// <param name="Around">What it stands in.</param>
        sealed record Index(XElement Element, XElement? End, XElement Around);
        Index? index;

        /// <summary>Opens the index whose field begins in the paragraphs, or ends the one whose field does before all they show.</summary>
        void OpenIndex(List<(XElement Paragraph, bool Hidden)> parts)
        {
            if (index is { End: { } end } && parts.Any(p => end.Ancestors().Contains(p.Paragraph)))
            {
                var seen = parts.SelectMany(p => p.Paragraph.Descendants(W + "r")).TakeWhile(r => !end.Ancestors().Contains(r)).Any(r => r.Elements().Any(e => e.Name.LocalName is "t" or "tab" or "drawing" or "pict" or "sym"));
                if (!seen)
                    CloseIndex(null);
            }
            if (index != null || Kind is FlowKind.Note or FlowKind.Comment || fields.Count > 0)
                return;
            foreach (var (paragraph, _) in parts)
            {
                foreach (var (field, last) in Parted(paragraph))
                {
                    if (field.Type == "INCLUDETEXT" && !Alone(field.Begin!, last))
                        continue;
                    var element = field.Type == "INCLUDETEXT" ? Included(field) : IndexOf(field);
                    index = new Index(element, last, Holder);
                    Put(element);
                    Holder = element.Element(Text("index-body")) ?? element;
                    return;
                }
            }
        }

        /// <summary>
        /// The fields that begin in a paragraph and show a part of the text of its own, in order, with the sign that ends each. One walk
        /// over what follows tells of all of them: a text may hold thousands, also in each other.
        /// </summary>
        List<(Field Field, XElement Last)> Parted(XElement paragraph)
        {
            var (begun, open, waiting) = (new List<(Field Field, XElement? Last)>(), new Stack<int>(), 0);
            void Read(XElement e, bool within)
            {
                if (e.Name == W + "instrText")
                {
                    if (open.TryPeek(out var k) && k >= 0 && !begun[k].Field.InResult)
                        begun[k].Field.Code.Append(e.Value);
                }
                else if (e.Name == W + "fldChar")
                {
                    switch (e.Attr("fldCharType"))
                    {
                        case "begin":
                            open.Push(within ? begun.Count : -1);
                            if (within)
                            {
                                begun.Add((new Field(e), null));
                                waiting++;
                            }
                            break;
                        case "separate" when open.TryPeek(out var k) && k >= 0 && !begun[k].Field.InResult:
                            begun[k].Field.InResult = true;
                            waiting -= Parted(begun[k].Field) ? 0 : 1;
                            break;
                        case "end":
                            if (open.TryPop(out var ended) && ended >= 0 && (!begun[ended].Field.InResult || Parted(begun[ended].Field)))
                            {
                                begun[ended] = (begun[ended].Field, e);
                                waiting--;
                            }
                            break;
                    }
                }
            }
            foreach (var e in paragraph.Descendants())
                Read(e, true);
            // Behind the paragraph only what may still be one of them is looked at.
            for (var next = paragraph.ElementsAfterSelf().GetEnumerator(); waiting > 0 && next.MoveNext();)
            {
                foreach (var e in next.Current.DescendantsAndSelf())
                    Read(e, false);
            }
            return [.. begun.Where(b => b.Last != null && b.Field.InResult && Parted(b.Field)).Select(b => (b.Field, b.Last!))];
        }

        /// <summary>Whether what a field shows is a part of the text of its own.</summary>
        bool Parted(Field field) => field.Type is "TOC" or "INDEX" or "BIBLIOGRAPHY" || !writer.marking && field.Type == "INCLUDETEXT" && field.First is { Length: > 0 };

        /// <summary>Whether a field holds whole paragraphs that stand beside each other: nothing before it in its first, nothing behind it in its last.</summary>
        static bool Alone(XElement begin, XElement end)
        {
            static XElement? Paragraph(XElement e) => e.Ancestors(W + "p").FirstOrDefault();
            static bool Shows(XElement e) => e.Name.LocalName is "t" or "tab" or "br" or "drawing" or "pict" or "object" or "sym" or "footnoteReference" or "endnoteReference";
            return Paragraph(begin) is { } first && Paragraph(end) is { } last && first.Parent == last.Parent
                && !first.Descendants().TakeWhile(e => e != begin).Any(Shows) && !last.Descendants().SkipWhile(e => e != end).Any(Shows);
        }

        /// <summary>The part of the text that comes from another file.</summary>
        XElement Included(Field field)
        {
            var path = field.First!;
            if (!path.Contains("://", StringComparison.Ordinal))
                path = path.Replace("%", "%25").Replace("#", "%23").Replace("?", "%3F");
            var place = field.Words.Count > 2 && !field.Words[2].StartsWith('\\') ? field.Words[2] : null;
            return new XElement(Text("section"), new XAttribute(Text("style-name"), output.Styles.Style("section", new XElement(Style("section-properties"), new XAttribute(Style("editable"), "false")))),
                new XAttribute(Text("name"), "Section" + (++writer.parts).ToString(CultureInfo.InvariantCulture)),
                new XElement(Text("section-source"), new XAttribute(OdfNs.XLink + "type", "simple"), new XAttribute(OdfNs.XLink + "href", Address(path)),
                    place != null ? new XAttribute(Text("section-name"), place) : null));
        }

        /// <summary>Ends the index whose field ends in a paragraph just written; whichever is open for none.</summary>
        void CloseIndex(XElement? paragraph)
        {
            if (index == null || paragraph != null && index.End?.Ancestors().Contains(paragraph) != true)
                return;
            var (element, _, around) = index;
            index = null;
            lists.Clear();
            Holder = around;
            // The part of the text that began within the index goes on after it.
            if (within is var (part, style, page, _) && part.Ancestors().Contains(element))
            {
                within = null;
                OpenPart(style, page);
            }
        }

        XElement IndexOf(Field field)
        {
            XElement Entry(string name, int level, string style, bool linked) => new(Text(name + "-entry-template"), name is "table-of-content" or "user-index" ? new XAttribute(Text("outline-level"), level) : null, new XAttribute(Text("style-name"), style),
                linked ? new XElement(Text("index-entry-link-start")) : null, name == "table-of-content" ? new XElement(Text("index-entry-chapter")) : null, new XElement(Text("index-entry-text")),
                new XElement(Text("index-entry-tab-stop"), new XAttribute(Style("type"), "right"), new XAttribute(Style("leader-char"), ".")), new XElement(Text("index-entry-page-number")), linked ? new XElement(Text("index-entry-link-end")) : null);
            string Named(string word, string otherwise) => styles.IdByName(word, "paragraph") is { } id && writer.paragraphs.TryGetValue(id, out var known) ? known.Name : otherwise;
            XElement Whole(string kind, string shown, XElement source) => new(Text(kind), new XAttribute(Text("protected"), "false"), new XAttribute(Text("name"), shown + (++writer.indexes).ToString(CultureInfo.InvariantCulture)), source, new XElement(Text("index-body")));
            var linked = field.Has("\\h");
            switch (field.Type)
            {
                case "INDEX":
                    return Whole("alphabetical-index", "Alphabetical Index", new XElement(Text("alphabetical-index-source"), new XAttribute(Text("alphabetical-separators"), field.Has("\\h") ? "true" : "false"),
                        new XAttribute(Text("combine-entries"), "true"), new XAttribute(Text("combine-entries-with-pp"), "false"), new XAttribute(Text("ignore-case"), "true"),
                        Enumerable.Range(1, 3).Select(l => new XElement(Text("alphabetical-index-entry-template"), new XAttribute(Text("outline-level"), l), new XAttribute(Text("style-name"), Named("index " + l, "Index_20_" + l)),
                            new XElement(Text("index-entry-text")), new XElement(Text("index-entry-span"), ", "), new XElement(Text("index-entry-page-number"))))));
                case "BIBLIOGRAPHY":
                    return Whole("bibliography", "Bibliography", new XElement(Text("bibliography-source")));
            }
            if ((field.Switch("\\c") ?? field.Switch("\\a")) is { } counted)
            {
                var word = counted.Equals("Table", StringComparison.OrdinalIgnoreCase) || counted.Equals("Tabelle", StringComparison.OrdinalIgnoreCase) ? "table" : "illustration";
                return Whole(word + "-index", word == "table" ? "Index of Tables" : "Illustration Index", new XElement(Text(word + "-index-source"), new XAttribute(Text("caption-sequence-name"), counted),
                    new XAttribute(Text("caption-sequence-format"), "text"), Entry(word + "-index", 1, Named("table of figures", "Illustration_20_Index_20_1"), linked)));
            }
            var levels = 9;
            var outlined = field.Has("\\o") || field.Has("\\u");
            if (field.Switch("\\o") is { } range && OdfUnits.Whole(range[(range.LastIndexOf('-') + 1)..]) is >= 1 and <= 9 and var deepest)
                levels = deepest;
            // Styles named one by one, each with the level it stands at.
            var others = field.Switch("\\t")?.Split(field.Switch("\\t")!.Contains(';', StringComparison.Ordinal) ? ';' : ',') ?? [];
            var named = others.Chunk(2).Where(p => p.Length == 2 && OdfUnits.Whole(p[1].Trim()) is >= 1 and <= 9 && styles.IdByName(p[0].Trim(), "paragraph") is { } id && writer.paragraphs.ContainsKey(id))
                .GroupBy(p => OdfUnits.Whole(p[1].Trim())!.Value, p => writer.paragraphs[styles.IdByName(p[0].Trim(), "paragraph")!].Name).OrderBy(g => g.Key).ToList();
            return Whole("table-of-content", "Table of Contents", new XElement(Text("table-of-content-source"), new XAttribute(Text("outline-level"), levels), outlined ? null : new XAttribute(Text("use-outline-level"), "false"),
                new XAttribute(Text("use-index-marks"), field.Has("\\f") ? "true" : "false"), named.Count > 0 ? new XAttribute(Text("use-index-source-styles"), "true") : null,
                Enumerable.Range(1, 9).Select(l => Entry("table-of-content", l, Named("toc " + l, "Contents_20_" + l), linked)),
                named.Select(g => new XElement(Text("index-source-styles"), new XAttribute(Text("outline-level"), g.Key), g.Select(n => new XElement(Text("index-source-style"), new XAttribute(Text("style-name"), n)))))));
        }
    }

    int indexes;
}
