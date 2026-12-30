using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate.Docx;

namespace FreeSlate.Odf;

/// <summary>What the text says by itself: page numbers, dates, references, indexes, forms, as Word's fields and content controls.</summary>
sealed partial class OdfWords
{
    /// <summary>A date as a data style shows it, as Word writes the picture of one ("dd.MM.yyyy"); null where Word has no word for a part of it.</summary>
    static string? DatePicture(XElement? style)
    {
        if (style == null)
            return null;
        var result = new StringBuilder();
        var half = style.Elements(OdfNs.Number + "am-pm").Any();
        foreach (var part in style.Elements())
        {
            if (part.Name.Namespace != OdfNs.Number)
                continue;
            var full = (string?)part.Attribute(OdfNs.Number + "style") == "long";
            switch (part.Name.LocalName)
            {
                case "day":
                    result.Append(full ? "dd" : "d");
                    break;
                case "month":
                    result.Append((string?)part.Attribute(OdfNs.Number + "textual") == "true" ? full ? "MMMM" : "MMM" : full ? "MM" : "M");
                    break;
                case "year":
                    result.Append(full ? "yyyy" : "yy");
                    break;
                case "day-of-week":
                    result.Append(full ? "dddd" : "ddd");
                    break;
                case "hours":
                    result.Append(half ? full ? "hh" : "h" : full ? "HH" : "H");
                    break;
                case "minutes":
                    result.Append(full ? "mm" : "m");
                    break;
                case "seconds":
                    result.Append(full ? "ss" : "s");
                    break;
                case "am-pm":
                    result.Append("am/pm");
                    break;
                case "text":
                    var said = part.Value.Length == 0 ? "" : part.Value;
                    result.Append(said.Any(char.IsLetter) ? "'" + said.Replace("'", "", StringComparison.Ordinal) + "'" : said.Replace("\"", "", StringComparison.Ordinal));
                    break;
                default:
                    return null;
            }
        }
        return result.Length > 0 ? result.ToString() : null;
    }

    /// <summary>The switch of a field that writes its number in another way.</summary>
    static string Written(string? format) => format switch
    {
        "a" => " \\* alphabetic", "A" => " \\* ALPHABETIC", "i" => " \\* roman", "I" => " \\* ROMAN", "1" => " \\* Arabic",
        "One" or "One, Two, Three, ..." => " \\* CardText", "1st" or "1st, 2nd, 3rd, ..." => " \\* Ordinal", "First" or "First, Second, Third, ..." => " \\* OrdText",
        _ => "",
    };

    /// <summary>
    /// The code of Word's field for a formula, and the formula as the file has it, which goes beside the code; null for one Word has no
    /// words for. Our own files say the code as well.
    /// </summary>
    (string Code, string? Said)? FormulaOf(XElement element, XName name, XElement? style)
    {
        if ((string?)element.Attribute(name) is not { Length: > 0 } said)
            return null;
        if (document.Ours && (string?)element.Attribute(Wml.Own + "code") is { Length: > 0 } code)
            return (code, null);
        var culture = CultureInfo.CurrentCulture;
        if (OdfCalc.Read(said, table => calculated.TryGetValue(table, out var aim) ? MarkName(aim) : null) is not { } term)
            return null;
        // A share is a hundred times what it is in Word's pictures.
        var share = style?.Name == OdfNs.Number + "percentage-style";
        if (share)
            term = new FieldFormula.Pair("*", term, new FieldFormula.Literal(new FieldFormula.Amount(100)));
        return ("=" + OdfCalc.Word(term, culture) + (OdfCalc.Picture(style, culture) is { } picture ? " \\# \"" + picture + "\"" : ""), said);
    }

    /// <summary>A condition that compares a field of a database ("[data.table.field]") or of the document with a word or a figure.</summary>
    [GeneratedRegex("""^\s*(?:ooow:)?\s*\(?\s*(?:\[[^\]]*?([^\].]+)\]|([\p{L}_][\p{L}\p{N}_]*))\s*(==|!=|<=|>=|<|>|\bEQ\b|\bNEQ\b|\bLEQ\b|\bGEQ\b|\bL\b|\bG\b)\s*(?:"([^"]*)"|(-?[0-9]+(?:[.,][0-9]+)?))\s*\)?\s*$""", RegexOptions.IgnoreCase)]
    private static partial Regex Comparison();

    static string Quoted(string text) => "\"" + text.Replace("\\", "\\\\", StringComparison.Ordinal).Replace("\"", "\\\"", StringComparison.Ordinal) + "\"";

    sealed partial class Story
    {
        /// <summary>The fields of a form or of Word's that have begun and not ended.</summary>
        readonly Stack<bool> begun = new();

        sealed partial class Line
        {
            /// <summary>A field: what works it out, and what it shows until somebody does.</summary>
            void Coded(string code, Tone tone, Action show, string? chapter = null, string? formula = null, string? kind = null)
            {
                Put(new XElement(W + "fldChar", new XAttribute(W + "fldCharType", "begin"), chapter != null ? new XAttribute(Wml.Own + "chapter", chapter) : null,
                    formula != null ? (object[])[new XAttribute(Wml.Own + "formula", formula), new XAttribute(Wml.Own + "code", code), new XAttribute(Wml.Own + "as", kind!)] : null), tone);
                Put(Instruction(" " + code + " "), tone);
                Put(new XElement(W + "fldChar", new XAttribute(W + "fldCharType", "separate")), tone);
                show();
                Put(new XElement(W + "fldChar", new XAttribute(W + "fldCharType", "end")), tone);
                space = false;
            }

            /// <summary>The page number so many pages on.</summary>
            void OtherPage(int by, string format, Tone tone, Action show)
            {
                void Char(string type) => Put(new XElement(W + "fldChar", new XAttribute(W + "fldCharType", type)), tone);
                Char("begin");
                Put(Instruction(" = "), tone);
                Char("begin");
                Put(Instruction(" PAGE "), tone);
                Char("separate");
                Put(Spelled("1"), tone);
                Char("end");
                Put(Instruction((by < 0 ? " - " : " + ") + Math.Abs(by).ToString(CultureInfo.InvariantCulture) + format + " "), tone);
                Char("separate");
                show();
                Char("end");
                space = false;
            }

            void Field(XElement element, Tone tone)
            {
                string? Said(string name) => (string?)element.Attribute(Text(name));
                var still = Said("fixed") == "true";
                var told = Told(element, tone);
                void Show()
                {
                    if (told == null)
                        Inline(element, tone);
                    else
                        Write(told, tone);
                }
                string When(string code) => (PictureOf(element) ?? (words.byOffice || words.document.Ours ? null : code == "TIME" ? "HH:mm:ss" : UsualDate(CultureOf(tone), code == "DATE"))) is { } picture
                    ? code + " \\@ \"" + picture + "\"" : code;
                string? code = null;
                switch (element.Name.LocalName)
                {
                    case "page-number":
                        var by = (OdfUnits.Whole(Said("page-adjust")) ?? 0) + Said("select-page") switch { "previous" => -1, "next" => 1, _ => 0 };
                        var format = Written((string?)element.Attribute(Style("num-format")));
                        // The usual numbers need no word for how they are written.
                        if (format == " \\* Arabic" && FormatOf(words.PageLook(words.sections[^1].Master)[Style("num-format")] ?? "1").Format is "decimal" or "none")
                            format = "";
                        if (by != 0)
                        {
                            OtherPage(by, format, tone, Show);
                            return;
                        }
                        code = "PAGE" + format;
                        break;
                    case "page-count":
                        code = "NUMPAGES" + (Written((string?)element.Attribute(Style("num-format"))) is var pagesAs && pagesAs != " \\* Arabic" ? pagesAs : "");
                        break;
                    case "word-count":
                        code = "NUMWORDS";
                        break;
                    case "character-count":
                        code = "NUMCHARS";
                        break;
                    case "date" or "time" when !still && Said("date-adjust") == null && Said("time-adjust") == null:
                        code = When(element.Name.LocalName == "date" ? "DATE" : "TIME");
                        break;
                    case "title" or "subject" or "keywords" when !still:
                        code = element.Name.LocalName.ToUpperInvariant();
                        break;
                    case "description" when !still:
                        code = "COMMENTS";
                        break;
                    case "author-name" when !still:
                        code = "USERNAME";
                        break;
                    case "author-initials" when !still:
                        code = "USERINITIALS";
                        break;
                    case "initial-creator" when !still:
                        code = "AUTHOR";
                        break;
                    case "creator" when !still:
                        code = "LASTSAVEDBY";
                        break;
                    case "creation-date" or "creation-time" when !still:
                        code = When("CREATEDATE");
                        break;
                    case "modification-date" or "modification-time" when !still:
                        code = When("SAVEDATE");
                        break;
                    case "print-date" or "print-time" when !still:
                        code = When("PRINTDATE");
                        break;
                    case "editing-cycles" when !still:
                        code = "REVNUM";
                        break;
                    case "file-name" when !still:
                        code = Said("display") is "full" or "path" ? "FILENAME \\p" : "FILENAME";
                        break;
                    case "template-name":
                        code = "TEMPLATE";
                        break;
                    case "chapter":
                        Chapter(element, tone);
                        return;
                    case "style-ref":
                        code = StyleReference(element);
                        break;
                    case "sequence":
                        Sequence(element, tone, Show);
                        return;
                    case "sequence-ref" or "bookmark-ref" or "reference-ref" or "note-ref":
                        code = Reference(element);
                        break;
                    case "user-field-get" when Said("name") is { Length: > 0 } name:
                        if (Said("display") == "none")
                            return;
                        code = "DOCVARIABLE " + Quoted(name);
                        break;
                    case "user-defined" when Said("name") is { Length: > 0 } property && !still:
                        code = "DOCPROPERTY " + Quoted(property);
                        break;
                    case "variable-set":
                        if (Said("display") == "none")
                            return;
                        break;
                    case "database-display" when (Said("column-name")) is { Length: > 0 } column:
                        code = "MERGEFIELD " + (column.Any(c => !char.IsLetterOrDigit(c) && c != '_') ? Quoted(column) : column);
                        break;
                    case "database-next" or "database-row-select":
                        return;
                    case "table-formula" or "expression" when words.FormulaOf(element, Text("formula"), words.styles.Data((string?)element.Attribute(Style("data-style-name")), place.Master)) is var (calculation, written):
                        Coded(calculation, tone, Show, formula: written, kind: written != null ? element.Name.LocalName : null);
                        return;
                    case "conditional-text" when Said("condition") is { Length: > 0 } condition:
                        Conditional(element, condition, tone, Show);
                        return;
                    case "placeholder":
                        code = "MACROBUTTON None " + element.Value;
                        Put(new XElement(W + "fldChar", new XAttribute(W + "fldCharType", "begin")), tone);
                        Put(Instruction(" " + code + " "), tone);
                        Put(new XElement(W + "fldChar", new XAttribute(W + "fldCharType", "end")), tone);
                        space = false;
                        return;
                    case "text-input":
                        code = "FILLIN " + Quoted(Said("description") ?? "");
                        break;
                    case "drop-down":
                        DropDown(element, tone);
                        return;
                    case "bibliography-mark":
                        Cite(element, tone);
                        return;
                    case "alphabetical-index-mark" or "alphabetical-index-mark-start":
                        Entry("XE", element, "alphabetical-index-mark-end", tone);
                        return;
                    case "toc-mark" or "toc-mark-start":
                        Entry("TC", element, "toc-mark-end", tone);
                        return;
                    case "user-index-mark" or "user-index-mark-start":
                        Entry("TC", element, "user-index-mark-end", tone);
                        return;
                    case "alphabetical-index-mark-end" or "toc-mark-end" or "user-index-mark-end" or "hidden-paragraph":
                        return;
                    case "hidden-text":
                        if (Said("is-hidden") == "true")
                            return;
                        if (element.IsEmpty || element.Value.Length == 0)
                            Write(Said("string-value") ?? "", tone);
                        break;
                }
                if (code == null)
                    Show();
                else
                    Coded(code, tone, Show);
            }

            /// <summary>
            /// A text that depends on a condition: Word's IF field, where the condition compares a field of a database or of the document with
            /// a word or a figure; what it shows for any other. What it asks shows a value that has the condition come to what the file says.
            /// </summary>
            void Conditional(XElement element, string condition, Tone tone, Action show)
            {
                var compared = Comparison().Match(condition);
                if (!compared.Success)
                {
                    show();
                    return;
                }
                string Either(string name) => (string?)element.Attribute(Text(name)) ?? "";
                var (then, otherwise) = (Either("string-value-if-true"), Either("string-value-if-false"));
                var sign = compared.Groups[3].Value.ToUpperInvariant() switch { "==" or "EQ" => "=", "!=" or "NEQ" => "<>", "L" => "<", "G" => ">", "LEQ" => "<=", "GEQ" => ">=", var other => other };
                var (word, figure) = (compared.Groups[4].Value, compared.Groups[5].Value);
                var holds = element.Value == then && then != otherwise;
                var number = double.TryParse(figure.Replace(',', '.'), NumberStyles.Float, CultureInfo.InvariantCulture, out var known) ? known : 0;
                var like = figure.Length > 0 ? figure : word;
                // Something the condition holds for, or does not.
                var value = (sign is "=" or "<=" or ">=") == holds ? like : figure.Length > 0 ? (number + (sign is "<" or ">=" ? -1 : 1)).ToString(CultureInfo.CurrentCulture) : like.Length > 0 ? "" : "-";
                var name = compared.Groups[1].Success ? compared.Groups[1].Value : compared.Groups[2].Value;
                var asked = compared.Groups[1].Success ? "MERGEFIELD " + Quoted(name) : words.variables.ContainsKey(name) ? "DOCVARIABLE " + Quoted(name) : null;
                if (words.variables.TryGetValue(name, out var set) && !compared.Groups[1].Success)
                    value = set;
                var rest = " " + sign + " " + (figure.Length > 0 ? figure : Quoted(word)) + " " + Quoted(then) + " " + Quoted(otherwise) + " ";
                XElement Char(string type) => new(W + "fldChar", new XAttribute(W + "fldCharType", type));
                var begin = Char("begin");
                begin.Add(new XAttribute(Wml.Own + "formula", condition), new XAttribute(Wml.Own + "code", ("IF " + value + rest).Trim()));
                // Word has no variables of its own in the text; what depends on one stays as it is.
                if (asked == null)
                    begin.Add(new XAttribute(W + "fldLock", 1));
                Put(begin, tone);
                Put(Instruction(" IF "), tone);
                if (asked != null)
                {
                    Put(Char("begin"), tone);
                    Put(Instruction(" " + asked + " "), tone);
                    Put(Char("separate"), tone);
                    Put(Spelled(value), tone);
                    Put(Char("end"), tone);
                }
                else
                    Put(Instruction(value.Length == 0 || value.Any(char.IsWhiteSpace) ? Quoted(value) : value), tone);
                Put(Instruction(rest), tone);
                Put(Char("separate"), tone);
                show();
                Put(Char("end"), tone);
                space = false;
            }

            /// <summary>
            /// What a field about the document itself shows: what the document says of itself, whatever the text had when it was saved
            /// (measured with LibreOffice); null for every other field.
            /// </summary>
            string? Told(XElement element, Tone tone)
            {
                var document = words.document;
                if (words.byOffice || document.Ours || (string?)element.Attribute(Text("fixed")) == "true")
                    return null;
                var kind = element.Name.LocalName;
                string When(XName name, XElement? own = null)
                {
                    if (!DateTime.TryParse(own?.Value ?? document.Property(name), CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out var at))
                        return "";
                    var culture = CultureOf(tone);
                    return Docx.Layout.FieldEvaluator.Dated(at, PictureOf(element) ?? (kind.EndsWith("time", StringComparison.Ordinal) ? "HH:mm" : UsualDate(culture, false)), culture);
                }
                switch (kind)
                {
                    case "title" or "subject" or "description" or "creator":
                        return document.Property(OdfNs.Dc + kind) ?? "";
                    case "initial-creator" or "printed-by" or "editing-cycles":
                        return document.Property(OdfNs.Meta + kind) ?? "";
                    case "keywords":
                        return string.Join(", ", document.Meta?.Elements(OdfNs.Meta + "keyword").Select(k => k.Value) ?? []);
                    case "creation-date" or "creation-time":
                        return When(OdfNs.Meta + "creation-date");
                    case "modification-date" or "modification-time":
                        return When(OdfNs.Dc + "date");
                    case "print-date" or "print-time":
                        return When(OdfNs.Meta + "print-date");
                    case "editing-duration":
                        return OdfUnits.Seconds(document.Property(OdfNs.Meta + kind)) is >= 0 and < 1e10 and var seconds
                            ? string.Create(CultureInfo.InvariantCulture, $"{(long)seconds / 3600:00}:{(long)seconds / 60 % 60:00}") + (PictureOf(element)?.Contains('s') == false ? "" : string.Create(CultureInfo.InvariantCulture, $":{(long)seconds % 60:00}")) : "";
                    case "user-defined":
                        var said = document.Meta?.Elements(OdfNs.Meta + "user-defined").FirstOrDefault(m => (string?)m.Attribute(OdfNs.Meta + "name") == (string?)element.Attribute(Text("name")));
                        return (string?)said?.Attribute(OdfNs.Meta + "value-type") == "date" ? When(OdfNs.Dc + "date", said) : said?.Value ?? "";
                    default:
                        return null;
                }
            }

            /// <summary>The picture of a date's or time's own format.</summary>
            string? PictureOf(XElement element) => DatePicture(words.styles.Data((string?)element.Attribute(Style("data-style-name")), place.Master));

            static CultureInfo CultureOf(Tone tone) => Docx.Layout.FieldEvaluator.LanguageCulture(tone.Look[Fo("language")] is { Length: > 0 } language and not ("none" or "zxx")
                ? language + (tone.Look[Fo("country")] is { Length: > 0 } country and not "none" ? "-" + country : "") : "en-US") ?? CultureInfo.InvariantCulture;

            /// <summary>The picture of a date without a format of its own: day and month in two digits, today's year in two as well.</summary>
            static string UsualDate(CultureInfo culture, bool today)
            {
                var result = new StringBuilder();
                var pattern = culture.DateTimeFormat.ShortDatePattern;
                for (var i = 0; i < pattern.Length;)
                {
                    var end = i;
                    while (end < pattern.Length && pattern[end] == pattern[i])
                        end++;
                    result.Append(pattern[i] switch { 'd' when end - i < 2 => "dd", 'M' when end - i < 2 => "MM", 'y' => today ? "yy" : "yyyy", _ => pattern[i..end] });
                    i = end;
                }
                return result.ToString();
            }

            /// <summary>
            /// The heading a place belongs to. Word finds headings by their style: the one most headings of the level have is named; how the
            /// layout is to find it stands beside.
            /// </summary>
            void Chapter(XElement element, Tone tone)
            {
                var level = Math.Clamp(OdfUnits.Whole((string?)element.Attribute(Text("outline-level"))) ?? 1, 1, 9);
                var display = (string?)element.Attribute(Text("display")) ?? "name";
                var office = words.byOffice || words.document.Ours;
                var name = office ? level.ToString(CultureInfo.InvariantCulture) : words.HeadingOf(level);
                if (name == null || office && display is not ("name" or "number" or "plain-number"))
                {
                    if (office)
                        Inline(element, tone);
                    return;
                }
                var last = place.Part.Contains("footer", StringComparison.Ordinal) ? " last" : "";
                string? How(string what) => office ? null : level.ToString(CultureInfo.InvariantCulture) + " " + what + last;
                var shown = element.Value;
                var parted = display.EndsWith("number-and-name", StringComparison.Ordinal) ? shown.IndexOf(' ') is >= 0 and var gap ? gap : 0 : shown.Length;
                if (display.Contains("number", StringComparison.Ordinal))
                    Coded("STYLEREF " + name + " \\n", tone, () => Write(shown[..parted], tone), How(display.StartsWith("plain", StringComparison.Ordinal) ? "plain-number" : "number"));
                if (!display.EndsWith("name", StringComparison.Ordinal))
                    return;
                if (display != "name")
                    Write(" ", tone);
                Coded("STYLEREF " + name, tone, () => Write(display == "name" ? shown : shown[parted..].Trim(), tone), How("name"));
            }

            void Sequence(XElement element, Tone tone, Action show)
            {
                var name = (string?)element.Attribute(Text("name")) ?? "";
                var said = new string([.. name.Select(c => char.IsLetterOrDigit(c) || c == '_' ? c : '_')]);
                var refers = (string?)element.Attribute(Text("ref-name"));
                // References may mean the number with the word before it, too.
                var all = refers != null && words.asked.Contains("all:" + refers) ? ++words.marks : 0;
                if (all > 0)
                    root.AddFirst(new XElement(W + "bookmarkStart", new XAttribute(W + "id", all), new XAttribute(W + "name", words.MarkName("all:" + refers)), new XAttribute(OdfMarks.Called, "all:" + refers)));
                if (refers != null)
                    Begin("seq:" + refers);
                Coded("SEQ " + said + Written((string?)element.Attribute(Style("num-format")) ?? "1"), tone, show);
                if (refers != null)
                    End("seq:" + refers);
                if (all > 0)
                    holder.Add(new XElement(W + "bookmarkEnd", new XAttribute(W + "id", all)));
            }

            string? Reference(XElement element)
            {
                if ((string?)element.Attribute(Text("ref-name")) is not { Length: > 0 } name)
                    return null;
                var kind = element.Name.LocalName;
                var format = (string?)element.Attribute(Text("reference-format"));
                var mark = kind switch { "sequence-ref" => (format is "category-and-value" ? "all:" : "seq:") + name, "reference-ref" => "ref:" + name, "note-ref" => "note:" + name, _ => name };
                var known = words.MarkName(mark);
                // Whatever it asks for, one that has nothing to refer to says so (measured with LibreOffice: every kind and format).
                if (!words.byOffice && !words.document.Ours && !words.Marked.Contains(mark))
                    return "REF " + known + " \\h";
                return format switch
                {
                    "direction" => (kind == "note-ref" ? "NOTEREF " : "REF ") + known + " \\p \\h",
                    "number" => "REF " + known + " \\r \\h",
                    "number-no-superior" => "REF " + known + " \\n \\h",
                    "number-all-superior" => "REF " + known + " \\w \\h",
                    "chapter" => null,
                    "value" or "category-and-value" when kind == "sequence-ref" => "REF " + known + " \\h",
                    "text" or "caption" when kind == "sequence-ref" => null,
                    "text" => (kind == "note-ref" ? "NOTEREF " : "REF ") + known + " \\h",
                    // The page is what they show that say nothing or what there is not for their kind.
                    _ => "PAGEREF " + known + " \\h",
                };
            }

            /// <summary>A reference to the nearest paragraph or letters of a style, which it calls by the name people see.</summary>
            string? StyleReference(XElement element)
            {
                var switches = (string?)element.Attribute(Text("reference-format")) switch
                {
                    "text" => "",
                    "number" => " \\r",
                    "number-no-superior" => " \\n",
                    "number-all-superior" => " \\w",
                    _ => null,
                };
                var shown = (string?)element.Attribute(Text("ref-name"));
                // LibreOffice calls its own headings as its surface does: files saved with a German one say so.
                if (shown is { Length: 13 } && shown.StartsWith("Überschrift ", StringComparison.Ordinal))
                    shown = "Heading " + shown[^1];
                // Older files of ours name it as the file does.
                var own = (string?)element.Attribute(OdfNs.Loext + "style-name");
                var named = words.paragraphs.Values.Concat(words.letters.Values).FirstOrDefault(s => s.Source is { } source && (shown != null ? source.Display == shown : source.Name == own));
                if (switches == null || named == null && (shown == null || words.document.Ours))
                    return null;
                return "STYLEREF " + (named == null ? Quoted(shown!) : CodeOf(named.Name)) + switches
                    + ((string?)element.Attribute(OdfNs.Loext + "reference-from-bottom") == "true" ? " \\l" : "")
                    + ((string?)element.Attribute(OdfNs.Loext + "reference-hide-non-numerical") == "true" ? " \\t" : "");
            }

            /// <summary>An entry of an index, which nobody sees in the text.</summary>
            void Entry(string code, XElement mark, string ends, Tone tone)
            {
                var text = (string?)mark.Attribute(Text("string-value"));
                if (text == null)
                {
                    var id = (string?)mark.Attribute(Text("id"));
                    var said = new StringBuilder();
                    foreach (var node in mark.NodesAfterSelf().TakeWhile(n => n is not XElement e || e.Name != Text(ends) || (string?)e.Attribute(Text("id")) != id))
                        said.Append(node is XText letters ? letters.Value : node is XElement within ? within.Value : "");
                    text = said.ToString();
                }
                if (text.Trim().Length == 0)
                    return;
                var path = code == "XE" ? string.Join(':', new[] { (string?)mark.Attribute(Text("key1")), (string?)mark.Attribute(Text("key2")), text }.Where(k => !string.IsNullOrEmpty(k)).Select(k => k!.Replace(":", "\\:", StringComparison.Ordinal))) : text;
                Put(new XElement(W + "fldChar", new XAttribute(W + "fldCharType", "begin")), tone);
                Put(Instruction($" {code} \"{path.Replace("\"", "\\\"", StringComparison.Ordinal)}\"" + (code == "TC" ? " \\l " + (OdfUnits.Whole((string?)mark.Attribute(Text("outline-level"))) ?? 1).ToString(CultureInfo.InvariantCulture) : (string?)mark.Attribute(Text("main-entry")) == "true" ? " \\b" : "") + " "), tone);
                Put(new XElement(W + "fldChar", new XAttribute(W + "fldCharType", "end")), tone);
            }

            // Forms.

            void FieldMark(XElement element, Tone tone)
            {
                var type = (string?)element.Attribute(OdfNs.Field + "type") ?? "";
                type = type[(type.LastIndexOf('.') + 1)..];
                string? Param(string name) => (string?)element.Elements(OdfNs.Field + "param").FirstOrDefault(p => (string?)p.Attribute(OdfNs.Field + "name") is { } said && said.EndsWith(name, StringComparison.OrdinalIgnoreCase))?.Attribute(OdfNs.Field + "value");
                var name = (string?)element.Attribute(Text("name")) ?? "";
                XElement Data(params object?[] content) => new(W + "ffData", Said("name", name.Length > 20 ? name[..20] : name), new XElement(W + "enabled"), Said("calcOnExit", "0"), content);
                void Char(string kind, XElement? data = null) => Put(new XElement(W + "fldChar", new XAttribute(W + "fldCharType", kind), data), tone);
                switch (element.Name.LocalName)
                {
                    case "fieldmark" when type == "FORMCHECKBOX":
                        Char("begin", Data(new XElement(W + "checkBox", OdfUnits.Whole(Param("Checkbox_Size")) is > 0 and var high ? Said("size", high.ToString(CultureInfo.InvariantCulture)) : new XElement(W + "sizeAuto"), Said("default", Param("Checkbox_Checked") == "true" ? "1" : "0"))));
                        Put(Instruction(" FORMCHECKBOX "), tone);
                        Char("end");
                        space = false;
                        break;
                    case "fieldmark" when type == "FORMDROPDOWN":
                        var entries = element.Elements(OdfNs.Field + "param").Where(p => (string?)p.Attribute(OdfNs.Field + "name") == "Dropdown_ListEntry").Select(p => (string?)p.Attribute(OdfNs.Field + "value") ?? "").ToList();
                        Char("begin", Data(new XElement(W + "ddList", Said("result", (OdfUnits.Whole(Param("Dropdown_Selected")) ?? 0).ToString(CultureInfo.InvariantCulture)), entries.Take(25).Select(e => Said("listEntry", e)))));
                        Put(Instruction(" FORMDROPDOWN "), tone);
                        Char("end");
                        space = false;
                        break;
                    case "fieldmark-start":
                        var code = type switch { "FORMTEXT" => "FORMTEXT", "UNHANDLED" => Param("field.code")?.Trim(), "FORMDATE" or "" => null, _ => type };
                        story.begun.Push(!string.IsNullOrEmpty(code));
                        if (string.IsNullOrEmpty(code))
                            break;
                        Char("begin", type == "FORMTEXT" ? Data(new XElement(W + "textInput")) : null);
                        // Fields in its code stand in our own word for that, as long as nobody has changed the one others know.
                        if (Param(OdtWriter.NestedCode) is { } nested && Unfolded(nested, coded: true, out var flat) is { } parts && flat.Trim() == code)
                            parts.ForEach(p => Put(p, tone));
                        else
                            Put(Instruction(" " + code + " "), tone);
                        Char("separate");
                        break;
                    case "fieldmark-end":
                        if (story.begun.Count > 0 && story.begun.Pop())
                            Char("end");
                        break;
                    case "fieldmark-separator":
                        break;
                    default:
                        Inline(element, tone);
                        break;
                }
            }

            /// <summary>A content control: a text to fill in, a box to check, a list to choose from, a date.</summary>
            void Control(XElement element, Tone tone)
            {
                string? Said(string name) => (string?)element.Attribute(OdfNs.Loext + name);
                bool Is(string name) => Said(name) == "true";
                var items = element.Elements(OdfNs.Loext + "list-item").Select(i => new XElement(W + "listItem", (string?)i.Attribute(OdfNs.Loext + "display-text") is { Length: > 0 } shown ? new XAttribute(W + "displayText", shown) : null, new XAttribute(W + "value", (string?)i.Attribute(OdfNs.Loext + "value") ?? ""))).ToList();
                var w14 = Wml.W14;
                XElement? kind = Is("checkbox") ? new XElement(w14 + "checkbox", new XElement(w14 + "checked", new XAttribute(w14 + "val", Is("checked") ? 1 : 0)), State("checkedState", Said("checked-state") ?? "☒"), State("uncheckedState", Said("unchecked-state") ?? "☐"))
                    : Is("combobox") ? new XElement(W + "comboBox", items) : Is("dropdown") || items.Count > 0 ? new XElement(W + "dropDownList", items) : Is("picture") ? new XElement(W + "picture")
                    : Is("date") ? new XElement(W + "date", OdfProperties.Date(Said("current-date")) is { } date ? new XAttribute(W + "fullDate", date + "Z") : null, FreeSlate.Odf.OdfWords.Said("dateFormat", Said("date-format") ?? "dd.MM.yyyy"),
                        FreeSlate.Odf.OdfWords.Said("lid", Said("date-rfc-language-tag") ?? "en-US"), FreeSlate.Odf.OdfWords.Said("storeMappedDataAs", "dateTime"), FreeSlate.Odf.OdfWords.Said("calendar", "gregorian"))
                    : Is("plain-text") ? new XElement(W + "text") : null;
                XElement State(string name, string sign) => new(w14 + name, new XAttribute(w14 + "val", char.ConvertToUtf32(sign, 0).ToString("X4", CultureInfo.InvariantCulture)), new XAttribute(w14 + "font", "MS Gothic"));
                Sdt(element, tone, kind, Said("alias"), Said("tag"), Said("id"), Is("showing-place-holder"), Said("lock"));
            }

            void Sdt(XElement element, Tone tone, XElement? kind, string? alias, string? tag, string? id, bool empty, string? guard)
            {
                var content = new XElement(W + "sdtContent");
                var before = holder;
                holder = content;
                Inline(element, tone);
                holder = before;
                if (!content.HasElements)
                    return;
                holder.Add(new XElement(W + "sdt", new XElement(W + "sdtPr", alias != null ? Said("alias", alias) : null, tag != null ? Said("tag", tag) : null, OdfUnits.Whole(id) is { } number ? Said("id", number.ToString(CultureInfo.InvariantCulture)) : null,
                    guard is "sdtLocked" or "contentLocked" or "sdtContentLocked" ? Said("lock", guard) : null, empty ? new XElement(W + "showingPlcHdr") : null, kind), content));
                space = false;
            }

            void DropDown(XElement element, Tone tone)
            {
                var labels = element.Elements(Text("label")).ToList();
                var items = labels.Select(l => (string?)l.Attribute(Text("value")) ?? "").Where(v => v.Length > 0).Distinct().Select(v => new XElement(W + "listItem", new XAttribute(W + "displayText", v), new XAttribute(W + "value", v)));
                var shown = new XElement(element);
                shown.Elements(Text("label")).Remove();
                Sdt(shown, tone, new XElement(W + "dropDownList", items), (string?)element.Attribute(Text("name")), null, null, false, null);
            }
        }

        // Indexes.

        /// <summary>A table of contents, of pictures, an index: its title, and its lines within the field that makes them.</summary>
        void Index(XElement index, Place place)
        {
            if (index.Element(Text("index-body")) is not { } body)
                return;
            Part(index, place, inner =>
            {
                Walk(body.Elements(Text("index-title")), inner);
                Within(Code(index), inner, () => Walk(body.Elements().Where(e => e.Name != Text("index-title")), inner));
            });
        }

        /// <summary>Makes what is read the result of a field, from its first paragraph to its last.</summary>
        void Within(string? code, Place place, Action read)
        {
            var at = Result.Count;
            read();
            var lines = Result.Skip(at).Where(r => r.Name == W + "p").ToList();
            if (lines.Count == 0 || code == null || place.Hidden)
                return;
            static XElement Char(string type) => new(W + "r", new XElement(W + "fldChar", new XAttribute(W + "fldCharType", type)));
            XElement[] begin = [Char("begin"), new XElement(W + "r", new XElement(W + "instrText", new XAttribute(OdfNs.Xml + "space", "preserve"), " " + code + " ")), Char("separate")];
            if (lines[0].Element(W + "pPr") is { } properties)
                properties.AddAfterSelf(begin);
            else
                lines[0].AddFirst(begin);
            lines[^1].Add(Char("end"));
        }

        /// <summary>The field that names the file a part of the text comes from; null for one that is the text's own, or taken from another place of it.</summary>
        static string? Included(XElement section)
        {
            if (section.Element(Text("section-source")) is not { } source || (string?)source.Attribute(OdfNs.XLink + "href") is not { Length: > 0 } href || href[0] == '#')
                return null;
            // What lies beside the document is named from its package.
            var path = href.StartsWith("file:///", StringComparison.OrdinalIgnoreCase) ? Uri.UnescapeDataString(href[8..]).Replace('/', '\\')
                : href.StartsWith("file://", StringComparison.OrdinalIgnoreCase) ? Uri.UnescapeDataString(href[5..]).Replace('/', '\\')
                : href.Contains("://", StringComparison.Ordinal) ? href : Uri.UnescapeDataString(href.StartsWith("../", StringComparison.Ordinal) ? href[3..] : href);
            var place = (string?)source.Attribute(Text("section-name"));
            return path.Contains('"', StringComparison.Ordinal) ? null : "INCLUDETEXT \"" + path.Replace("\\", "\\\\") + "\""
                + (place is { Length: > 0 } && !place.Contains('"', StringComparison.Ordinal) ? place.Contains(' ', StringComparison.Ordinal) ? " \"" + place + "\"" : " " + place : "");
        }

        string? Code(XElement index)
        {
            var source = index.Elements().FirstOrDefault(e => e.Name.LocalName.EndsWith("-source", StringComparison.Ordinal));
            string? Said(string name) => (string?)source?.Attribute(Text(name));
            switch (index.Name.LocalName)
            {
                case "table-of-content":
                    var levels = Math.Clamp(OdfUnits.Whole(Said("outline-level")) ?? 9, 1, 9).ToString(CultureInfo.InvariantCulture);
                    var others = source == null || Said("use-index-source-styles") != "true" ? [] : source.Elements(Text("index-source-styles")).SelectMany(l => l.Elements(Text("index-source-style"))
                        .Select(s => (Name: (string?)s.Attribute(Text("style-name")) is { } name && words.paragraphs.TryGetValue(name, out var named) ? named.Name : null, Level: OdfUnits.Whole((string?)l.Attribute(Text("outline-level"))) ?? 1))).Where(s => s.Name != null).ToList();
                    return "TOC" + (Said("use-outline-level") == "false" ? "" : " \\o \"1-" + levels + "\"") + (others.Count > 0 ? " \\t \"" + string.Join(';', others.Select(o => o.Name + ";" + o.Level.ToString(CultureInfo.InvariantCulture))) + "\"" : "")
                        + (Said("use-index-marks") == "false" ? "" : " \\f") + " \\h";
                case "illustration-index" or "table-index":
                    return Said("use-caption") == "false" ? null : "TOC \\h \\c \"" + new string([.. (Said("caption-sequence-name") ?? (index.Name.LocalName == "table-index" ? "Table" : "Illustration")).Select(c => char.IsLetterOrDigit(c) || c == '_' ? c : '_')]) + "\"";
                case "alphabetical-index":
                    return "INDEX \\e \"\t\"" + (Said("alphabetical-separators") == "true" ? " \\h \"A\"" : "") + ((string?)index.Attribute(Text("style-name")) is { } name1 && styles.Find("section", name1) is { } style && OdfUnits.Whole((string?)styles.Look(style, "section").Child(Style("columns"))?.Attribute(Fo("column-count"))) is > 1 and var columns ? " \\c \"" + columns.ToString(CultureInfo.InvariantCulture) + "\"" : "");
                case "user-index":
                    return "TOC \\f \\h";
                case "bibliography":
                    return "BIBLIOGRAPHY";
                default:
                    return null;
            }
        }
    }

    /// <summary>
    /// How Word's fields name the headings of a level: by the number of a level of its own headings, else by the style most of them
    /// have, those of a level above where it has none; null where the text has no headings.
    /// </summary>
    string? HeadingOf(int level)
    {
        headings ??= [.. document.Body.Descendants(Text("h")).GroupBy(h => Math.Clamp(OdfUnits.Whole((string?)h.Attribute(Text("outline-level"))) ?? 1, 1, 9))
            .Select(g => (Level: g.Key, Name: g.Select(h => styles.Chain(styles.Find("paragraph", (string?)h.Attribute(Text("style-name")))).FirstOrDefault(s => !s.Automatic) is { } common
                && paragraphs.TryGetValue(common.Name, out var named) ? named.Name : null).Where(n => n != null).GroupBy(n => n).OrderByDescending(n => n.Count()).FirstOrDefault()?.Key))
            .Where(h => h.Name != null).Select(h => (h.Level, Name: h.Name!)).OrderBy(h => h.Level)];
        return headings.LastOrDefault(h => h.Level <= level).Name is { } name ? CodeOf(name) : null;
    }

    /// <summary>How Word's fields call a style: Word's own headings by their level, which every language has, others by their name.</summary>
    static string CodeOf(string name) => name.StartsWith("heading ", StringComparison.OrdinalIgnoreCase) && OdfUnits.Whole(name[8..]) is >= 1 and <= 9 ? name[8..] : Quoted(name);

    List<(int Level, string Name)>? headings;

    /// <summary>The marks references ask for beyond those the text has.</summary>
    readonly HashSet<string> asked = new(StringComparer.Ordinal);

    /// <summary>What references can mean in the file: its marks, bookmarks, numbered captions and notes, called as in Reference.</summary>
    HashSet<string> Marked => marked ??= [.. document.Roots.SelectMany(r => r.Descendants()).SelectMany(e => e.Name.Namespace != OdfNs.Text ? [] : e.Name.LocalName switch
    {
        "reference-mark" or "reference-mark-start" => ["ref:" + (string?)e.Attribute(Text("name"))],
        "bookmark" or "bookmark-start" => [(string?)e.Attribute(Text("name")) ?? ""],
        "sequence" when (string?)e.Attribute(Text("ref-name")) is { } name => new[] { "seq:" + name, "all:" + name },
        "note" => ["note:" + (string?)e.Attribute(Text("id"))],
        _ => [],
    })];
    HashSet<string>? marked;
}
