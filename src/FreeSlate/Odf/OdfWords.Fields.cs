using System.Globalization;
using System.Text;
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

    static string Quoted(string text) => "\"" + text.Replace("\\", "\\\\", StringComparison.Ordinal).Replace("\"", "\\\"", StringComparison.Ordinal) + "\"";

    sealed partial class Story
    {
        /// <summary>The fields of a form or of Word's that have begun and not ended.</summary>
        readonly Stack<bool> begun = new();

        sealed partial class Line
        {
            /// <summary>A field: what works it out, and what it shows until somebody does.</summary>
            void Coded(string code, Tone tone, Action show)
            {
                Put(new XElement(W + "fldChar", new XAttribute(W + "fldCharType", "begin")), tone);
                Put(Instruction(" " + code + " "), tone);
                Put(new XElement(W + "fldChar", new XAttribute(W + "fldCharType", "separate")), tone);
                show();
                Put(new XElement(W + "fldChar", new XAttribute(W + "fldCharType", "end")), tone);
                space = false;
            }

            static XElement Instruction(string code) => new(W + "instrText", new XAttribute(OdfNs.Xml + "space", "preserve"), code);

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
                void Show() => Inline(element, tone);
                string When(string code) => DatePicture(words.styles.Data((string?)element.Attribute(Style("data-style-name")), place.Master)) is { } picture ? code + " \\@ \"" + picture + "\"" : code;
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
                        var level = Math.Clamp(OdfUnits.Whole(Said("outline-level")) ?? 1, 1, 9).ToString(CultureInfo.InvariantCulture);
                        code = Said("display") switch { "name" or null => "STYLEREF " + level, "number" or "plain-number" => "STYLEREF " + level + " \\n", _ => null };
                        break;
                    case "style-ref":
                        code = words.paragraphs.TryGetValue((string?)element.Attribute(OdfNs.Loext + "style-name") ?? Said("style-name") ?? "", out var searched) ? "STYLEREF " + Quoted(searched.Name) : null;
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

            void Sequence(XElement element, Tone tone, Action show)
            {
                var name = (string?)element.Attribute(Text("name")) ?? "";
                var said = new string([.. name.Select(c => char.IsLetterOrDigit(c) || c == '_' ? c : '_')]);
                var refers = (string?)element.Attribute(Text("ref-name"));
                // References may mean the number with the word before it.
                if (refers != null && words.asked.Contains("all:" + refers))
                {
                    var id = ++words.marks;
                    root.AddFirst(new XElement(W + "bookmarkStart", new XAttribute(W + "id", id), new XAttribute(W + "name", words.MarkName("all:" + refers))));
                    Coded("SEQ " + said + Written((string?)element.Attribute(Style("num-format")) ?? "1"), tone, show);
                    holder.Add(new XElement(W + "bookmarkEnd", new XAttribute(W + "id", id)));
                    return;
                }
                if (refers != null)
                    Begin("seq:" + refers);
                Coded("SEQ " + said + Written((string?)element.Attribute(Style("num-format")) ?? "1"), tone, show);
                if (refers != null)
                    End("seq:" + refers);
            }

            string? Reference(XElement element)
            {
                if ((string?)element.Attribute(Text("ref-name")) is not { Length: > 0 } name)
                    return null;
                var kind = element.Name.LocalName;
                var format = (string?)element.Attribute(Text("reference-format"));
                var mark = kind switch { "sequence-ref" => (format is "category-and-value" ? "all:" : "seq:") + name, "reference-ref" => "ref:" + name, "note-ref" => "note:" + name, _ => name };
                var known = words.MarkName(mark);
                return format switch
                {
                    "page" => "PAGEREF " + known + " \\h",
                    "direction" => (kind == "note-ref" ? "NOTEREF " : "REF ") + known + " \\p \\h",
                    "text" or "value" or null when kind == "note-ref" => "NOTEREF " + known + " \\h",
                    "text" or null when kind != "sequence-ref" => "REF " + known + " \\h",
                    "value" or "category-and-value" when kind == "sequence-ref" => "REF " + known + " \\h",
                    "number" => "REF " + known + " \\r \\h",
                    "number-no-superior" => "REF " + known + " \\n \\h",
                    "number-all-superior" => "REF " + known + " \\w \\h",
                    _ => null,
                };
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
                var at = Result.Count;
                Walk(body.Elements().Where(e => e.Name != Text("index-title")), inner);
                var lines = Result.Skip(at).Where(r => r.Name == W + "p").ToList();
                if (lines.Count == 0 || Code(index) is not { } code)
                    return;
                static XElement Char(string type) => new(W + "r", new XElement(W + "fldChar", new XAttribute(W + "fldCharType", type)));
                XElement[] begin = [Char("begin"), new XElement(W + "r", new XElement(W + "instrText", new XAttribute(OdfNs.Xml + "space", "preserve"), " " + code + " ")), Char("separate")];
                if (lines[0].Element(W + "pPr") is { } properties)
                    properties.AddAfterSelf(begin);
                else
                    lines[0].AddFirst(begin);
                lines[^1].Add(Char("end"));
            });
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

    /// <summary>The marks references ask for beyond those the text has.</summary>
    readonly HashSet<string> asked = new(StringComparer.Ordinal);
}
