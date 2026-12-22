using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Xlsx.Formats;

namespace FreeSlate.Xlsx.Styles;

// What a workbook's formats gain: number formats and cell formats are added at the end of their lists, and the styles
// part is saved as the text it was with the new elements put in. Nothing else of the part changes.
public sealed partial class Stylesheet
{
    readonly List<(int Id, string Code)> addedNumberFormats = [];
    readonly List<XElement> addedCellFormats = [];

    /// <summary>Whether the workbook gained formats: saving writes the styles part.</summary>
    internal bool Changed => addedNumberFormats.Count + addedCellFormats.Count + addedDifferentialFormats.Count > 0;

    /// <summary>
    /// The number of a number format with a code, in the notation of files: the built-in number where the code is that
    /// of a built-in format (as Excel does where it is given such a code), the number the workbook has for the code, or
    /// a new one.
    /// </summary>
    internal int EnsureNumberFormat(string code)
    {
        var builtIn = Formats.NumberFormat.BuiltInId(code);
        if (builtIn >= 0 && !numberFormats.ContainsKey(builtIn))
            return builtIn;
        foreach (var (id, known) in numberFormats)
        {
            if (known == code)
                return id;
        }
        var next = 164;
        foreach (var id in numberFormats.Keys)
            next = Math.Max(next, id + 1);
        numberFormats[next] = code;
        numberFormatOrder.Add(code);
        replacedCodes = null;
        addedNumberFormats.Add((next, code));
        return next;
    }

    /// <summary>The place of the cell format that is another one with a number format in place of its own; added where the workbook has none such.</summary>
    internal int EnsureCellFormat(int index, int numberFormatId) => EnsureCellFormat(index, numberFormatId, null);

    /// <summary>
    /// The place of the cell format that is another one with a number format and, where given, the mark of a text typed
    /// with an apostrophe in place of its own; added where the workbook has none such.
    /// </summary>
    internal int EnsureCellFormat(int index, int numberFormatId, bool? quotePrefix) => EnsureCellFormat(index, numberFormatId, quotePrefix, null, null);

    /// <summary>
    /// The place of the cell format that is another one with a number format and, where given, the mark of a text typed
    /// with an apostrophe, an alignment and a protection in place of its own; added where the workbook has none such.
    /// </summary>
    internal int EnsureCellFormat(int index, int numberFormatId, bool? quotePrefix, CellAlignment? alignment, CellProtection? protection)
    {
        // A workbook without cell formats gets the one every workbook begins with.
        if (cellFormats.Count == 0)
        {
            cellFormats.Add(Fallback);
            cellFormatMarkup.Add(null);
        }
        if ((uint)index >= (uint)cellFormats.Count)
            index = 0;
        var from = cellFormats[index];
        var quoted = quotePrefix ?? from.QuotePrefix;
        var aligned = alignment ?? from.Alignment;
        var protect = protection ?? from.Protection;
        var (realigned, reprotected) = (!Same(aligned, from.Alignment), !Same(protect, from.Protection));
        if (from.NumberFormatId == numberFormatId && from.QuotePrefix == quoted && !realigned && !reprotected)
            return index;
        var (applyAlignment, applyProtection) = (from.ApplyAlignment || realigned, from.ApplyProtection || reprotected);
        for (var i = 0; i < cellFormats.Count; i++)
        {
            var other = cellFormats[i];
            if (other.NumberFormatId == numberFormatId && other.FontId == from.FontId && other.FillId == from.FillId && other.BorderId == from.BorderId
                && other.NamedFormatIndex == from.NamedFormatIndex && other.QuotePrefix == quoted && other.PivotButton == from.PivotButton
                && Same(other.Alignment, aligned) && Same(other.Protection, protect)
                && other.ApplyFont == from.ApplyFont && other.ApplyFill == from.ApplyFill && other.ApplyBorder == from.ApplyBorder
                && other.ApplyAlignment == applyAlignment && other.ApplyProtection == applyProtection)
                return i;
        }
        // The new format is the old one's markup with the number format in place of its own.
        var markup = cellFormatMarkup[index] is { } old ? new XElement(old) : new XElement(XName.Get("xf", ""),
            new XAttribute("numFmtId", 0), new XAttribute("fontId", 0), new XAttribute("fillId", 0), new XAttribute("borderId", 0), new XAttribute("xfId", 0));
        markup.SetAttributeValue("numFmtId", numberFormatId.ToString(CultureInfo.InvariantCulture));
        if (from.NumberFormatId != numberFormatId)
            markup.SetAttributeValue("applyNumberFormat", "1");
        if (quoted != from.QuotePrefix)
            markup.SetAttributeValue("quotePrefix", quoted ? "1" : null);
        // The alignment and the protection are elements of the format, in this order before any extension.
        var space = markup.Name.Namespace;
        if (realigned)
        {
            markup.Elements().Where(e => e.Name.LocalName == "alignment").Remove();
            if (Written(aligned, space) is { } element)
                markup.AddFirst(element);
            markup.SetAttributeValue("applyAlignment", "1");
        }
        if (reprotected)
        {
            markup.Elements().Where(e => e.Name.LocalName == "protection").Remove();
            if (!protect.Locked || protect.Hidden)
            {
                var element = new XElement(space + "protection", protect.Locked ? null : new XAttribute("locked", "0"), protect.Hidden ? new XAttribute("hidden", "1") : null);
                if (markup.Elements().FirstOrDefault(e => e.Name.LocalName == "alignment") is { } before)
                    before.AddAfterSelf(element);
                else
                    markup.AddFirst(element);
            }
            markup.SetAttributeValue("applyProtection", "1");
        }
        cellFormats.Add(new CellFormat(this)
        {
            NumberFormatId = numberFormatId,
            FontId = from.FontId, FillId = from.FillId, BorderId = from.BorderId,
            Font = from.Font, Fill = from.Fill, Border = from.Border, Alignment = aligned, Protection = protect,
            NamedFormatIndex = from.NamedFormatIndex, QuotePrefix = quoted, PivotButton = from.PivotButton,
            ApplyNumberFormat = from.ApplyNumberFormat || from.NumberFormatId != numberFormatId, ApplyFont = from.ApplyFont, ApplyFill = from.ApplyFill, ApplyBorder = from.ApplyBorder,
            ApplyAlignment = applyAlignment, ApplyProtection = applyProtection,
        });
        cellFormatMarkup.Add(markup);
        addedCellFormats.Add(markup);
        return cellFormats.Count - 1;
    }

    static bool Same(CellAlignment a, CellAlignment b) =>
        a.Horizontal == b.Horizontal && a.Vertical == b.Vertical && a.WrapText == b.WrapText && a.ShrinkToFit == b.ShrinkToFit && a.Indent == b.Indent
        && a.TextRotation == b.TextRotation && a.ReadingOrder == b.ReadingOrder && a.JustifyLastLine == b.JustifyLastLine;

    static bool Same(CellProtection a, CellProtection b) => a.Locked == b.Locked && a.Hidden == b.Hidden;

    static readonly string[] HorizontalNames = ["general", "left", "center", "right", "fill", "justify", "centerContinuous", "distributed"];
    static readonly string[] VerticalNames = ["top", "center", "bottom", "justify", "distributed"];

    /// <summary>The alignment element of a cell format, with what differs from the default; null where nothing does.</summary>
    static XElement? Written(CellAlignment alignment, XNamespace space)
    {
        var element = new XElement(space + "alignment");
        if (alignment.Horizontal != HorizontalAlignment.General)
            element.SetAttributeValue("horizontal", HorizontalNames[(int)alignment.Horizontal]);
        if (alignment.Vertical != VerticalAlignment.Bottom)
            element.SetAttributeValue("vertical", VerticalNames[(int)alignment.Vertical]);
        if (alignment.TextRotation != 0)
            element.SetAttributeValue("textRotation", alignment.TextRotation.ToString(CultureInfo.InvariantCulture));
        if (alignment.WrapText)
            element.SetAttributeValue("wrapText", "1");
        if (alignment.Indent != 0)
            element.SetAttributeValue("indent", alignment.Indent.ToString(CultureInfo.InvariantCulture));
        if (alignment.JustifyLastLine)
            element.SetAttributeValue("justifyLastLine", "1");
        if (alignment.ShrinkToFit)
            element.SetAttributeValue("shrinkToFit", "1");
        if (alignment.ReadingOrder != 0)
            element.SetAttributeValue("readingOrder", alignment.ReadingOrder.ToString(CultureInfo.InvariantCulture));
        return element.HasAttributes ? element : null;
    }

    /// <summary>
    /// The styles part with the added formats: the part's text as it was, the new elements at the end of their lists
    /// and the lists' counts raised. A workbook without a styles part gets the smallest one Excel takes.
    /// </summary>
    internal byte[] Write(byte[]? original, string mainNamespace)
    {
        var text = original == null
            ? XmlOut.Declaration + $"<styleSheet xmlns=\"{mainNamespace}\"><fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/><family val=\"2\"/></font></fonts>"
              + "<fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills>"
              + "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>"
              + "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>"
              + "<cellXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/></cellXfs>"
              + "<cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles></styleSheet>"
            : XmlOut.Decode(original);
        var root = Markup.Root(text);
        if (root == null)
            return original ?? Encoding.UTF8.GetBytes(text);
        var prefix = root.Value.Prefix;
        if (addedCellFormats.Count > 0)
        {
            var items = new StringBuilder();
            foreach (var format in addedCellFormats)
                items.Append(Element(format, prefix, mainNamespace));
            text = Markup.Append(text, "cellXfs", prefix, items.ToString(), addedCellFormats.Count, after: ["cellStyleXfs", "borders", "fills", "fonts", "numFmts"]);
        }
        if (addedDifferentialFormats.Count > 0)
            text = Markup.Append(text, "dxfs", prefix, AddedDifferentialFormats(prefix), addedDifferentialFormats.Count, after: ["cellStyles", "cellXfs", "cellStyleXfs", "borders", "fills", "fonts", "numFmts"]);
        if (addedNumberFormats.Count > 0)
        {
            var items = new StringBuilder();
            foreach (var (id, code) in addedNumberFormats)
                items.Append('<').Append(prefix).Append("numFmt numFmtId=\"").Append(id.ToString(CultureInfo.InvariantCulture)).Append("\" formatCode=\"")
                    .Append(XmlOut.Escape(code, attribute: true)).Append("\"/>");
            text = Markup.Append(text, "numFmts", prefix, items.ToString(), addedNumberFormats.Count, after: []);
        }
        return Encoding.UTF8.GetBytes(text);
    }

    /// <summary>A cell format's element as text, named with the part's prefix; what stands inside it keeps its own names.</summary>
    static string Element(XElement format, string prefix, string mainNamespace)
    {
        var text = new StringBuilder();
        text.Append('<').Append(prefix).Append("xf");
        foreach (var attribute in format.Attributes())
        {
            if (!attribute.IsNamespaceDeclaration && attribute.Name.Namespace == XNamespace.None)
                text.Append(' ').Append(attribute.Name.LocalName).Append("=\"").Append(XmlOut.Escape(attribute.Value, attribute: true)).Append('"');
        }
        if (!format.HasElements)
            return text.Append("/>").ToString();
        text.Append('>');
        foreach (var child in format.Elements())
        {
            var inner = child.ToString(SaveOptions.DisableFormatting);
            // Without a prefix the part's namespace is in force already.
            text.Append(prefix.Length == 0 ? inner.Replace($" xmlns=\"{mainNamespace}\"", "", StringComparison.Ordinal) : inner);
        }
        return text.Append("</").Append(prefix).Append("xf>").ToString();
    }

    /// <summary>Finds the lists of a styles part in its text and puts new elements at their ends.</summary>
    static class Markup
    {
        public readonly record struct Tag(int Start, int End, string Prefix, string Name, bool Closing, bool Empty);

        /// <summary>The tags of a part's text from a place on, one after the other; comments, instructions and literal text are passed over.</summary>
        static IEnumerable<Tag> Tags(string text, int from)
        {
            var i = from;
            while ((i = text.IndexOf('<', i)) >= 0)
            {
                if (string.CompareOrdinal(text, i, "<!--", 0, 4) == 0)
                {
                    i = text.IndexOf("-->", i + 4, StringComparison.Ordinal) is var end and >= 0 ? end + 3 : text.Length;
                    continue;
                }
                if (string.CompareOrdinal(text, i, "<![CDATA[", 0, 9) == 0)
                {
                    i = text.IndexOf("]]>", i + 9, StringComparison.Ordinal) is var end and >= 0 ? end + 3 : text.Length;
                    continue;
                }
                if (i + 1 < text.Length && text[i + 1] is '?' or '!')
                {
                    i = text.IndexOf('>', i + 2) is var end and >= 0 ? end + 1 : text.Length;
                    continue;
                }
                // The tag's end: the first > outside an attribute's quotes.
                var close = i + 1;
                var quote = '\0';
                for (; close < text.Length; close++)
                {
                    var c = text[close];
                    if (quote != '\0')
                    {
                        if (c == quote)
                            quote = '\0';
                    }
                    else if (c is '"' or '\'')
                        quote = c;
                    else if (c == '>')
                        break;
                }
                if (close >= text.Length)
                    yield break;
                var closing = text[i + 1] == '/';
                var nameStart = i + (closing ? 2 : 1);
                var nameEnd = nameStart;
                while (nameEnd < close && text[nameEnd] is not (' ' or '\t' or '\r' or '\n' or '/' or '>'))
                    nameEnd++;
                var name = text[nameStart..nameEnd];
                var colon = name.IndexOf(':');
                yield return new Tag(i, close + 1, colon < 0 ? "" : name[..(colon + 1)], colon < 0 ? name : name[(colon + 1)..], closing, !closing && text[close - 1] == '/');
                i = close + 1;
            }
        }

        /// <summary>The root's opening tag.</summary>
        public static Tag? Root(string text)
        {
            foreach (var tag in Tags(text, 0))
                return tag.Closing ? null : tag;
            return null;
        }

        /// <summary>
        /// Puts elements at the end of a list of the root (one of its children by name) and raises the list's count;
        /// a root without the list gets it behind the last of the lists that come before it, or as its first child.
        /// </summary>
        public static string Append(string text, string list, string prefix, string items, int count, string[] after)
        {
            if (Root(text) is not { } root || root.Empty)
                return text;
            var depth = 0;
            Tag? open = null;
            var behind = root.End;
            foreach (var tag in Tags(text, root.End))
            {
                if (tag.Closing)
                {
                    depth--;
                    if (depth < 0)
                        break;
                    if (depth == 0)
                    {
                        if (open != null && tag.Name == list)
                            return Raise(text[..tag.Start], open.Value, count) + items + text[tag.Start..];
                        if (Array.IndexOf(after, tag.Name) >= 0)
                            behind = Math.Max(behind, tag.End);
                    }
                    continue;
                }
                if (depth == 0)
                {
                    if (tag.Name == list)
                    {
                        if (tag.Empty)
                        {
                            // An empty list: opened, filled and closed.
                            var start = Raise(text[..tag.End], tag, count);
                            start = start[..^2].TrimEnd() + ">";
                            return start + items + "</" + tag.Prefix + list + ">" + text[tag.End..];
                        }
                        open = tag;
                    }
                    else if (tag.Empty && Array.IndexOf(after, tag.Name) >= 0)
                        behind = Math.Max(behind, tag.End);
                }
                if (!tag.Empty)
                    depth++;
            }
            return text[..behind] + "<" + prefix + list + " count=\"" + count.ToString(CultureInfo.InvariantCulture) + "\">" + items + "</" + prefix + list + ">" + text[behind..];
        }

        /// <summary>The text up to a list's content with the count of the list's opening tag raised by a number.</summary>
        static string Raise(string head, Tag open, int by)
        {
            var tag = head[open.Start..open.End];
            var at = tag.IndexOf(" count=\"", StringComparison.Ordinal);
            if (at < 0)
                return head;
            var from = at + 8;
            var to = tag.IndexOf('"', from);
            if (to < 0 || !int.TryParse(tag.AsSpan(from, to - from), NumberStyles.None, CultureInfo.InvariantCulture, out var old))
                return head;
            return head[..(open.Start + from)] + (old + by).ToString(CultureInfo.InvariantCulture) + head[(open.Start + to)..];
        }
    }
}
