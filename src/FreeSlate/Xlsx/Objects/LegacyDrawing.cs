using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Objects;

/// <summary>
/// The VML drawing a sheet names as its legacyDrawing: notes, form controls, ActiveX controls, embedded objects and
/// signature lines, as Excel 2007 kept them and every Excel since writes them beside the newer markup. The part is text in
/// the manner of an old HTML page rather than XML (a line break in it stands as &lt;br&gt;), so it is kept as text, and a
/// shape that changes is the only one written anew.
/// </summary>
sealed partial class LegacyDrawing
{
    internal static readonly XNamespace V = "urn:schemas-microsoft-com:vml", O = "urn:schemas-microsoft-com:office:office", X = "urn:schemas-microsoft-com:office:excel";

    const string RelationshipTypes = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    /// <summary>
    /// What the elements of shapes are named: a drop-down list whose field can be typed into is a rectangle, and the box of a note is one, one with round corners or an ellipse where it got that
    /// outline (measured).
    /// </summary>
    static readonly string[] Kinds = ["shape", "rect", "roundrect", "oval"];

    /// <summary>
    /// Shapes from the one furthest behind on, by what their styles say of it (z-index), in the order of the file where they say the same. A number less than nothing counts from the other end: -2 are
    /// two that lie before it (measured with notes).
    /// </summary>
    internal static List<T> InOrder<T>(IEnumerable<T> shapes, Func<T, string?> level)
    {
        var all = shapes.Select(s => (Shape: s, At: int.TryParse(level(s), NumberStyles.AllowLeadingSign | NumberStyles.AllowLeadingWhite | NumberStyles.AllowTrailingWhite, CultureInfo.InvariantCulture, out var at) ? at : 0)).ToList();
        var order = all.Where(s => s.At >= 0).OrderBy(s => s.At).Select(s => s.Shape).ToList();
        foreach (var (shape, at) in all.Where(s => s.At < 0))
            order.Insert((int)Math.Max(0, (long)order.Count + at), shape);
        return order;
    }

    /// <summary>The shapes a block of ids has: Excel gives each sheet's drawing blocks of its own.</summary>
    internal const int Block = 1024;

    readonly Workbook book;

    /// <summary>The text before the first shape, between the shapes and after the last.</summary>
    readonly List<string> between = [];
    readonly List<LegacyShape> shapes = [];
    readonly string names;

    internal static LegacyDrawing Read(Workbook book, string part, string text) => new(book, part, text);

    /// <summary>The text of a VML drawing in the names all but few of its writers use.</summary>
    internal static string TextOf(Opc.OpcPackage package, string part) => Common(Encoding.UTF8.GetString(package.ReadBytes(part)));

    /// <summary>
    /// The text of a VML drawing with v, o and x before the names of its three namespaces, as Excel writes them. Other programs
    /// may call them otherwise, and those built with the Open XML SDK do ("xvml:ClientData").
    /// </summary>
    internal static string Common(string text)
    {
        foreach (var (prefix, space) in new[] { ("v", V), ("o", O), ("x", X) })
        {
            if (text.Contains("xmlns:" + prefix + "=", StringComparison.Ordinal)
                || Regex.Match(text, @"xmlns:([\w.-]+)\s*=\s*[""']" + Regex.Escape(space.NamespaceName) + @"[""']", RegexOptions.CultureInvariant) is not { Success: true } given)
                continue;
            var other = Regex.Escape(given.Groups[1].Value);
            text = Regex.Replace(text, @"(?<=</?|<[^<>]*\s)" + other + @":(?=\w)|(?<=\sxmlns:)" + other + @"(?=\s*=)", m => m.Value.EndsWith(':') ? prefix + ":" : prefix, RegexOptions.CultureInvariant);
        }
        return text;
    }

    LegacyDrawing(Workbook book, string part, string text)
    {
        (this.book, Part) = (book, part);
        names = NamesOf(text);
        var at = 0;
        var groups = new Stack<XElement>();
        for (var (from, kind) = Find(text, 0); from >= 0; (from, kind) = Find(text, at))
        {
            var (end, closed) = Tag(text, from);
            if (end < 0)
                break;
            if (!closed)
            {
                var close = "</v:" + kind + ">";
                end = text.IndexOf(close, end, StringComparison.Ordinal);
                if (end < 0)
                    break;
                end += close.Length;
            }
            foreach (var group in GroupTag().EnumerateMatches(text.AsSpan(at, from - at)))
            {
                var tag = text.Substring(at + group.Index, group.Length);
                if (tag[1] != '/')
                    groups.Push(Parse(tag.TrimEnd('>', '/') + "/>") ?? new XElement(V + "group"));
                else
                    groups.TryPop(out _);
            }
            between.Add(text[at..from]);
            shapes.Add(new LegacyShape(this, text[from..end]) { Groups = [.. groups] });
            at = end;
        }
        between.Add(text[at..]);

        // A shape's element, not one whose name begins alike (v:shapetype).
        static (int From, string Kind) Find(string text, int from)
        {
            const string open = "<v:";
            while ((from = text.IndexOf(open, from, StringComparison.Ordinal)) >= 0)
            {
                foreach (var kind in Kinds)
                {
                    var end = from + open.Length + kind.Length;
                    if (end < text.Length && string.CompareOrdinal(text, from + open.Length, kind, 0, kind.Length) == 0 && text[end] is ' ' or '\r' or '\n' or '\t' or '>' or '/')
                        return (from, kind);
                }
                from += open.Length;
            }
            return (-1, "");
        }

        // Where a tag ends, past its quoted values, and whether it closes itself.
        static (int End, bool Closed) Tag(string text, int from)
        {
            var quote = '\0';
            for (var i = from; i < text.Length; i++)
            {
                var c = text[i];
                if (quote != '\0')
                    quote = c == quote ? '\0' : quote;
                else if (c is '"' or '\'')
                    quote = c;
                else if (c == '>')
                    return (i + 1, text[i - 1] == '/');
            }
            return (-1, false);
        }
    }

    public string Part { get; }

    public IReadOnlyList<LegacyShape> Shapes => shapes;

    /// <summary>The part of a sheet's VML drawing; null for a sheet without one (that of the pictures in its headers is another).</summary>
    public static string? PartOf(Worksheet sheet) => Relationship(sheet) is { } relationship ? relationship.Target : null;

    /// <summary>The relationship of a sheet to its VML drawing.</summary>
    public static Opc.Relationship? Relationship(Worksheet sheet)
    {
        if (sheet.Part == null)
            return null;
        sheet.Load();
        if (sheet.Sections.Find(s => s.Name == "legacyDrawing" && s.Markup != null) is not { } section || Id().Match(section.Markup!) is not { Success: true } id)
            return null;
        var package = sheet.Workbook.Package;
        return package.Relationship(sheet.Part, id.Groups[1].Value) is { External: false } relationship && package.Exists(relationship.Target) ? relationship : null;
    }

    [GeneratedRegex(@"\w+:id\s*=\s*[""']([^""']*)[""']")]
    private static partial Regex Id();

    /// <summary>A sheet's VML drawing; null for a sheet without one.</summary>
    public static LegacyDrawing? Of(Worksheet sheet) => PartOf(sheet) is { } part ? sheet.Workbook.Legacy.Read(part) : null;

    /// <summary>A block of shape ids for a drawing of its own: one past those of the workbook's other drawings.</summary>
    internal static int FreeBlock(Workbook book) => 1 + book.Package.PartNames.Where(n => n.EndsWith(".vml", StringComparison.OrdinalIgnoreCase))
        .SelectMany(n => Blocks(TextOf(book.Package, n))).DefaultIfEmpty(0).Max();

    /// <summary>A sheet's VML drawing, made where the sheet has none.</summary>
    public static LegacyDrawing Make(Worksheet sheet)
    {
        if (Of(sheet) is { } made)
            return made;
        var package = sheet.Workbook.Package;
        var block = FreeBlock(sheet.Workbook);
        var part = SheetParts.Free(package, "/xl/drawings/vmlDrawing", ".vml");
        var markup = $"<xml xmlns:v=\"{V}\"\r\n xmlns:o=\"{O}\"\r\n xmlns:x=\"{X}\">\r\n <o:shapelayout v:ext=\"edit\">\r\n  <o:idmap v:ext=\"edit\" data=\"{block.ToString(CultureInfo.InvariantCulture)}\"/>\r\n </o:shapelayout></xml>";
        var id = SheetParts.Add(package, sheet.Part!, part, Encoding.UTF8.GetBytes(markup), RelationshipTypes + "/vmlDrawing", "application/vnd.openxmlformats-officedocument.vmlDrawing");
        var section = new XElement(XNamespace.Get(sheet.MainNamespace) + "legacyDrawing", new XAttribute(XNamespace.Xmlns + "r", RelationshipTypes), new XAttribute(XName.Get("id", RelationshipTypes), id));
        RangeEditor.Insert(sheet, "legacyDrawing", section.ToString(SaveOptions.DisableFormatting));
        sheet.MarkupChanged();
        sheet.Touch();
        return Of(sheet)!;
    }

    [GeneratedRegex(@"<v:group\b[^>]*>|</v:group>")]
    private static partial Regex GroupTag();

    [GeneratedRegex(@"<o:idmap\b[^>]*\bdata\s*=\s*[""']([\d,\s]*)[""']")]
    internal static partial Regex IdMap();

    internal static IEnumerable<int> Blocks(string text) =>
        IdMap().Match(text) is { Success: true } map ? map.Groups[1].Value.Split(',').Select(b => int.TryParse(b.Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out var block) && block < int.MaxValue / Block - 1 ? block : 0).Where(b => b > 0) : [];

    /// <summary>The id a new shape gets: one more than the last of the drawing's, in its block or a new one.</summary>
    public int NextId()
    {
        var blocks = between.Take(1).SelectMany(Blocks).ToList();
        var first = blocks.Count > 0 ? blocks[^1] * Block : Block;
        return Math.Max(first, shapes.Select(s => s.Id).DefaultIfEmpty(0).Max()) + 1;
    }

    /// <summary>The level (z-index) that lies over all shapes there are: the number of the new shape in its block of ids, or more.</summary>
    public int NextLevel(int id) => Math.Max(id % Block, shapes.Select(s => int.TryParse(s.Style("z-index"), NumberStyles.None, CultureInfo.InvariantCulture, out var level) && level < int.MaxValue ? level + 1 : 0).DefaultIfEmpty(0).Max());

    /// <summary>Puts a shape over all others, with the type it names where the drawing does not hold it yet.</summary>
    public LegacyShape Add(string markup, string typeId, string type)
    {
        AddType(typeId, type);
        var last = between[^1];
        var end = last.LastIndexOf("</xml>", StringComparison.OrdinalIgnoreCase);
        if (end < 0)
            end = last.Length;
        between[^1] = last[..end];
        between.Add(last[end..]);
        var shape = new LegacyShape(this, markup);
        shapes.Add(shape);
        return shape;
    }

    /// <summary>Puts in a type for the drawing's shapes to name, where it does not hold it yet: before the shapes, after the layout.</summary>
    public void AddType(string id, string type)
    {
        if (between.Exists(b => b.Contains($"id=\"{id}\"", StringComparison.Ordinal)))
            return;
        var at = between[0].IndexOf("</o:shapelayout>", StringComparison.Ordinal) is >= 0 and var layout ? layout + "</o:shapelayout>".Length : shapes.Count > 0 ? between[0].Length : Math.Max(0, between[0].LastIndexOf("</xml>", StringComparison.OrdinalIgnoreCase));
        between[0] = between[0].Insert(at, type);
    }

    /// <summary>The markup of a type the drawing's shapes name; null for one it does not hold.</summary>
    public string? TypeMarkup(string id)
    {
        foreach (var text in between)
        {
            if (text.IndexOf($"id=\"{id}\"", StringComparison.Ordinal) is not (>= 0 and var at) || text.LastIndexOf("<v:shapetype", at, StringComparison.Ordinal) is not (>= 0 and var from))
                continue;
            const string end = "</v:shapetype>";
            return text.IndexOf(end, at, StringComparison.Ordinal) is >= 0 and var to ? text[from..(to + end.Length)] : null;
        }
        return null;
    }

    readonly Dictionary<string, XElement> types = new(StringComparer.Ordinal);

    /// <summary>The type a shape names, which says what the shape does not; null where it names none the drawing holds.</summary>
    public XElement? TypeOf(XElement shape)
    {
        if ((string?)shape.Attribute("type") is not ['#', .. var id])
            return null;
        if (!types.TryGetValue(id, out var type) && TypeMarkup(id) is { } markup && Parse(markup, isType: true) is { } read)
            types[id] = type = read;
        return type;
    }

    /// <summary>Takes a shape out.</summary>
    public void Remove(LegacyShape shape)
    {
        var at = shapes.IndexOf(shape);
        if (at < 0)
            return;
        shapes.RemoveAt(at);
        between[at] = between[at].TrimEnd() + between[at + 1];
        between.RemoveAt(at + 1);
    }

    /// <summary>Gives the package what the drawing says now.</summary>
    public void Write()
    {
        var text = new StringBuilder(between[0]);
        for (var i = 0; i < shapes.Count; i++)
            text.Append(shapes[i].Markup).Append(between[i + 1]);
        book.Legacy.Write(this, Encoding.UTF8.GetBytes(text.ToString()));
    }

    // ---------------------------------------------------------------- the markup of a shape

    /// <summary>The namespaces the drawing's root declares, as attributes; those every VML drawing uses where it says nothing.</summary>
    static string NamesOf(string text)
    {
        var root = text.IndexOf("<xml", StringComparison.OrdinalIgnoreCase);
        var end = root < 0 ? -1 : text.IndexOf('>', root);
        var declared = end < 0 ? [] : Declared().Matches(text[root..end]).Select(m => (Prefix: m.Groups[1].Value, Uri: m.Groups[2].Value)).Where(d => d.Prefix.Length > 0).DistinctBy(d => d.Prefix).ToList();
        foreach (var (prefix, space) in new[] { ("v", V), ("o", O), ("x", X), ("r", (XNamespace)RelationshipTypes) })
        {
            if (!declared.Exists(d => d.Prefix == prefix))
                declared.Add((prefix, space.NamespaceName));
        }
        return string.Concat(declared.Select(d => $" xmlns:{d.Prefix}=\"{d.Uri}\""));
    }

    [GeneratedRegex(@"\bxmlns(?::(\w+))?\s*=\s*[""']([^""'<>&]*)[""']")]
    private static partial Regex Declared();

    [GeneratedRegex(@"<br\s*/?>", RegexOptions.IgnoreCase)]
    private static partial Regex Break();

    /// <summary>The markup of a shape, or the tag of a group, as an element; null where it cannot be read.</summary>
    internal XElement? Parse(string markup, bool isType = false)
    {
        try
        {
            var element = XElement.Parse("<xml" + names + ">" + Break().Replace(markup, "<br/>").Replace("&nbsp;", "&#160;", StringComparison.Ordinal) + "</xml>", LoadOptions.PreserveWhitespace);
            return element.Elements().Count() == 1 && element.Elements().First() is { } shape && shape.Name.Namespace == V && (isType ? shape.Name.LocalName == "shapetype" : shape.Name.LocalName == "group" || Kinds.Contains(shape.Name.LocalName)) ? shape : null;
        }
        catch (XmlException)
        {
            return null;
        }
    }

    /// <summary>An element as the drawing writes it, by the prefixes its root declares.</summary>
    internal static string Text(XElement element)
    {
        var text = new StringBuilder();
        Append(text, element);
        return text.ToString();
    }

    static void Append(StringBuilder text, XElement element)
    {
        var name = Name(element, element.Name);
        text.Append('<').Append(name);
        foreach (var attribute in element.Attributes().Where(a => !a.IsNamespaceDeclaration))
            text.Append(' ').Append(Name(element, attribute.Name)).Append("=\"").Append(Escaped(attribute.Value, true)).Append('"');
        if (!element.Nodes().Any())
        {
            text.Append(element.Name == "br" ? ">" : "/>");
            return;
        }
        text.Append('>');
        foreach (var node in element.Nodes())
        {
            if (node is XElement child)
                Append(text, child);
            else if (node is XText words)
                text.Append(Escaped(words.Value, false));
        }
        text.Append("</").Append(name).Append('>');
    }

    static string Name(XElement at, XName name) => name.Namespace == XNamespace.None ? name.LocalName : at.GetPrefixOfNamespace(name.Namespace) + ":" + name.LocalName;

    internal static string Escaped(string text, bool attribute)
    {
        text = text.Replace("&", "&amp;", StringComparison.Ordinal).Replace("<", "&lt;", StringComparison.Ordinal).Replace(">", "&gt;", StringComparison.Ordinal).Replace("\u00A0", "&nbsp;", StringComparison.Ordinal);
        return attribute ? text.Replace("\"", "&quot;", StringComparison.Ordinal) : text;
    }
}

/// <summary>The VML drawings of a workbook as they were read, each kept as long as the package has the bytes it was read from (see IO.PartCache).</summary>
sealed class LegacyDrawings(Workbook book)
{
    readonly Dictionary<string, (byte[] Bytes, LegacyDrawing Drawing)> kept = new(StringComparer.OrdinalIgnoreCase);
    readonly Dictionary<string, int> noted = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>The first of the ids new notes get. Those of notes that were taken away are not given again while the workbook is open (measured by their names: after "Comment 3" was deleted the next is "Comment 4").</summary>
    public int NoteIds(string part, int count = 1)
    {
        var first = Math.Max(Read(part).NextId(), noted.GetValueOrDefault(part) + 1);
        noted[part] = first + count - 1;
        return first;
    }

    public LegacyDrawing Read(string part)
    {
        var bytes = book.Package.ReadBytes(part, keep: true);
        if (kept.TryGetValue(part, out var known) && ReferenceEquals(known.Bytes, bytes))
            return known.Drawing;
        var drawing = LegacyDrawing.Read(book, part, LegacyDrawing.Common(Encoding.UTF8.GetString(bytes)));
        kept[part] = (bytes, drawing);
        return drawing;
    }

    public void Write(LegacyDrawing drawing, byte[] bytes)
    {
        book.Parts.Renewed();
        book.Package.Replace(drawing.Part, bytes);
        kept[drawing.Part] = (bytes, drawing);
    }
}

/// <summary>A shape of a VML drawing: its id, its style, and what Excel keeps of its object in x:ClientData.</summary>
sealed partial class LegacyShape
{
    readonly LegacyDrawing drawing;
    readonly string markup;
    XElement? element;
    bool read, changed;

    internal LegacyShape(LegacyDrawing drawing, string markup)
    {
        (this.drawing, this.markup) = (drawing, markup);
        if (Number().Match(markup) is { Success: true } id && int.TryParse(id.Groups[1].Value, NumberStyles.None, CultureInfo.InvariantCulture, out var number))
            Id = number;
        Type = Kind().Match(markup) is { Success: true } kind ? kind.Groups[1].Value : "";
    }

    [GeneratedRegex(@"\b(?:id|o:spid)\s*=\s*[""']_x0000_[si](\d+)[""']")]
    private static partial Regex Number();

    [GeneratedRegex(@"<x:ClientData\b[^>]*\bObjectType\s*=\s*[""'](\w+)[""']")]
    private static partial Regex Kind();

    /// <summary>The number the shape is known by in the sheet's other parts; 0 for one without.</summary>
    public int Id { get; }

    /// <summary>What the shape is (x:ClientData's ObjectType): Note, Button, Pict and so on; empty for one that says nothing.</summary>
    public string Type { get; }

    public LegacyDrawing Drawing => drawing;

    /// <summary>The groups the shape stands in, the innermost first: their elements without what they hold.</summary>
    public IReadOnlyList<XElement> Groups { get; init; } = [];

    /// <summary>
    /// Where a shape of a group lies, in points from the corner of the sheet: Excel 2007 kept groups of controls in this drawing alone, their members without an
    /// anchor, in the group's own units. Null for a shape that stands alone, and where a group does not say its own place.
    /// </summary>
    public (double Left, double Top, double Width, double Height)? InGroup
    {
        get
        {
            if (Groups.Count == 0 || Element is not { } shape || Box(shape, "left", "top") is not { } place)
                return null;
            for (var i = 0; i < Groups.Count; i++)
            {
                var outermost = i == Groups.Count - 1;
                if (Box(Groups[i], outermost ? "margin-left" : "left", outermost ? "margin-top" : "top") is not { } box || Pair(Groups[i], "coordsize", 1000) is not (> 0 and var across, > 0 and var down))
                    return null;
                var (x, y) = Pair(Groups[i], "coordorigin", 0);
                var (wide, high) = (box.Width / across, box.Height / down);
                place = (box.Left + (place.Left - x) * wide, box.Top + (place.Top - y) * high, place.Width * wide, place.Height * high);
            }
            return place;
        }
    }

    /// <summary>Puts a shape of a group to another place, in points from the corner of the sheet, in the units of its group.</summary>
    public void PutInGroup(double left, double top, double width, double height)
    {
        for (var i = Groups.Count - 1; i >= 0; i--)
        {
            var outermost = i == Groups.Count - 1;
            if (Box(Groups[i], outermost ? "margin-left" : "left", outermost ? "margin-top" : "top") is not { Width: > 0, Height: > 0 } box)
                return;
            var ((across, down), (x, y)) = (Pair(Groups[i], "coordsize", 1000), Pair(Groups[i], "coordorigin", 0));
            (left, top, width, height) = (x + (left - box.Left) * across / box.Width, y + (top - box.Top) * down / box.Height, width * across / box.Width, height * down / box.Height);
        }
        foreach (var (name, value) in new[] { ("left", left), ("top", top), ("width", width), ("height", height) })
            Style(name, Math.Round(value).ToString(CultureInfo.InvariantCulture));
    }

    static (double Left, double Top, double Width, double Height)? Box(XElement of, string left, string top) =>
        Length(of, left) is { } x && Length(of, top) is { } y && Length(of, "width") is { } width && Length(of, "height") is { } height ? (x, y, width, height) : null;

    static (double X, double Y) Pair(XElement of, string name, double usual)
    {
        var parts = ((string?)of.Attribute(name) ?? "").Split(',');
        double Part(int i) => i < parts.Length && double.TryParse(parts[i].Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : usual;
        return (Part(0), Part(1));
    }

    /// <summary>A length of an element's style: in points where it has a unit, as the number it is where it has none.</summary>
    static double? Length(XElement of, string name)
    {
        if (StyleOf(of, name) is not { } text)
            return null;
        var unit = text.Length > 2 ? text[^2..].ToLowerInvariant() switch { "pt" => 1, "in" => 72, "cm" => 72 / 2.54, "mm" => 72 / 25.4, "pc" => 12, "px" => 0.75, _ => 0 } : 0;
        return double.TryParse(unit == 0 ? text : text[..^2], NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number * (unit == 0 ? 1 : unit) : null;
    }

    /// <summary>The shape's element, null where its markup cannot be read. Who changes it calls Changed.</summary>
    public XElement? Element
    {
        get
        {
            if (!read)
                (element, read) = (drawing.Parse(markup), true);
            return element;
        }
    }

    public void Changed() => changed = true;

    public string Markup => changed && element != null ? LegacyDrawing.Text(element) : markup;

    /// <summary>The name of the object, which the id of its shape is where Excel 2007 gave it one; null for one without.</summary>
    public string? Name => (string?)Element?.Attribute("id") is { Length: > 0 } id && !id.StartsWith("_x0000_", StringComparison.Ordinal) ? XmlConvert.DecodeName(id) : null;

    public XElement? Client => Element?.Elements(LegacyDrawing.X + "ClientData").FirstOrDefault();

    /// <summary>What x:ClientData says of something: its text, empty for an element that says it by standing there; null for nothing.</summary>
    public string? Field(string name) => Client?.Elements(LegacyDrawing.X + name).FirstOrDefault()?.Value.Trim();

    /// <summary>What x:ClientData says yes or no to.</summary>
    public bool Flag(string name, bool usual) => Field(name) is { } text ? !text.StartsWith("f", StringComparison.OrdinalIgnoreCase) && text != "0" : usual;

    /// <summary>The elements of x:ClientData in the order the format gives them ([MS-OI29500], vml-spreadsheetDrawing.xsd).</summary>
    static readonly string[] Order =
    [
        "MoveWithCells", "SizeWithCells", "Anchor", "Locked", "DefaultSize", "PrintObject", "Disabled", "AutoFill", "AutoLine", "AutoPict", "FmlaMacro", "TextHAlign", "TextVAlign", "LockText",
        "JustLastX", "SecretEdit", "Default", "Help", "Cancel", "Dismiss", "Accel", "Accel2", "Row", "Column", "Visible", "RowHidden", "ColHidden", "VTEdit", "MultiLine", "VScroll", "ValidIds",
        "Checked", "FmlaLink", "Val", "Min", "Max", "Inc", "Page", "Horiz", "Dx", "FmlaRange", "WidthMin", "Sel", "NoThreeD2", "SelType", "MultiSel", "LCT", "ListItem", "DropStyle", "Colored",
        "DropLines", "FmlaPict", "NoThreeD", "FirstButton", "FmlaGroup", "MapOCX", "CF", "Camera", "RecalcAlways", "AutoScale", "DDE", "UIObj", "ScriptText", "ScriptExtended", "ScriptLanguage",
        "ScriptLocation", "FmlaTxbx",
    ];

    /// <summary>Lets x:ClientData say something, or nothing of it any more (null).</summary>
    public void Set(string name, params string[]? values)
    {
        if (Client is not { } client)
            return;
        var had = client.Elements(LegacyDrawing.X + name).ToList();
        if ((values ?? []).SequenceEqual(had.Select(e => e.Value.Trim())))
            return;
        changed = true;
        foreach (var old in had)
        {
            // The blank before an element goes with it.
            if (old.PreviousNode is XText blank && string.IsNullOrWhiteSpace(blank.Value))
                blank.Remove();
            old.Remove();
        }
        var rank = Array.IndexOf(Order, name);
        var before = client.Elements().LastOrDefault(e => Array.IndexOf(Order, e.Name.LocalName) is >= 0 and var at && at < rank);
        foreach (var value in values ?? [])
        {
            var made = new XElement(LegacyDrawing.X + name, value.Length > 0 ? value : null);
            if (before != null)
                before.AddAfterSelf(made);
            else
                client.AddFirst(made);
            before = made;
        }
    }

    /// <summary>A property of the shape's style; null for one it does not name.</summary>
    public string? Style(string name) => StyleOf(Element, name);

    static string? StyleOf(XElement? of, string name) =>
        ((string?)of?.Attribute("style"))?.Split(';').Select(p => p.Split(':', 2)).FirstOrDefault(p => p.Length == 2 && p[0].Trim().Equals(name, StringComparison.OrdinalIgnoreCase))?[1].Trim();

    public void Style(string name, string? value)
    {
        if (Element is not { } shape || Style(name) == value)
            return;
        var parts = ((string?)shape.Attribute("style") ?? "").Split(';').Select(p => p.Trim()).Where(p => p.Length > 0).ToList();
        var at = parts.FindIndex(p => p.Split(':')[0].Trim().Equals(name, StringComparison.OrdinalIgnoreCase));
        if (at >= 0)
            parts.RemoveAt(at);
        if (value != null)
            parts.Insert(at >= 0 ? at : parts.Count, name + ":" + value);
        shape.SetAttributeValue("style", string.Join(";", parts));
        changed = true;
    }

    /// <summary>Gives the shape's element an attribute, or takes it away (null).</summary>
    public void Put(XName attribute, string? value)
    {
        if (Element is not { } shape || (string?)shape.Attribute(attribute) == value)
            return;
        shape.SetAttributeValue(attribute, value);
        changed = true;
    }
}
