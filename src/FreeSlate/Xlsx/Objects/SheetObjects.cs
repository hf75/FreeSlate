using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Objects;

/// <summary>What an object is that a sheet keeps beside its drawing.</summary>
enum KeptKind
{
    /// <summary>A form control.</summary>
    Control,

    /// <summary>An ActiveX control.</summary>
    ActiveX,

    /// <summary>An embedded or linked object of another program.</summary>
    Embedded,

    /// <summary>A picture of the VML drawing that nothing else names: a signature line, a picture of cells.</summary>
    Picture,
}

/// <summary>
/// The objects of a sheet that stand in several of its parts at once: form controls, ActiveX controls and embedded
/// objects. Excel writes each of them three or four times: as an entry of the sheet (its controls or oleObjects) with
/// where it lies and whether it prints, as a shape of the VML drawing for versions before 2010, as a hidden shape in the
/// drawing that keeps its place among the other objects, and a form control's settings in a part of their own. Which of
/// them Excel reads was measured with workbooks whose copies say different things: place, placement, printing, locking and
/// macro come from the sheet's entry, a control's settings from their part, its name and text from the drawing; what is not
/// there comes from the VML, which alone is enough.
/// </summary>
sealed class SheetObjects
{
    readonly Worksheet sheet;
    readonly string? controls, embedded;
    readonly byte[]? drawing, legacy;
    readonly List<KeptObject> all = [];

    SheetObjects(Worksheet sheet)
    {
        this.sheet = sheet;
        controls = Markup(sheet, "controls", null);
        embedded = Markup(sheet, "oleObjects", null);
        (drawing, legacy) = Bytes(sheet);
        var vml = LegacyDrawing.Of(sheet);
        if (controls == null && embedded == null && vml == null)
            return;
        var package = sheet.Workbook.Package;
        var made = new Dictionary<int, KeptObject>();
        foreach (var (list, markup) in new[] { ("controls", controls), ("oleObjects", embedded) })
        {
            if (markup == null || SheetMarkup.Parse(markup) is not { } root)
                continue;
            foreach (var entry in Entries(root, list))
            {
                if (SheetSections.Number(entry, "shapeId") is not (>= 1 and <= int.MaxValue and var number) || made.ContainsKey((int)number))
                    continue;
                var id = (int)number;
                var relation = entry.Attributes().FirstOrDefault(a => a.Name.LocalName == "id" && a.Name.NamespaceName.EndsWith("/relationships", StringComparison.Ordinal))?.Value;
                var link = relation != null && sheet.Part != null ? package.Relationship(sheet.Part, relation) : null;
                var form = list == "controls" && link is { External: false } && link.Type.EndsWith("/ctrlProp", StringComparison.Ordinal);
                made[id] = new KeptObject(sheet, id, list == "oleObjects" ? KeptKind.Embedded : form ? KeptKind.Control : KeptKind.ActiveX, entry, link);
            }
        }
        foreach (var shape in vml?.Shapes ?? [])
        {
            if (shape.Id == 0 || shape.Type is "" or "Note" || made.TryGetValue(shape.Id, out var known) && known.Shape != null)
                continue;
            if (known != null)
                known.Shape = shape;
            else if (ControlProperties.KindOf(shape.Type) != null && shape.Element != null)
                made[shape.Id] = new KeptObject(sheet, shape.Id, KeptKind.Control, null, null) { Shape = shape };
            else if (shape.Type == "Pict" && shape.Element != null)
                made[shape.Id] = new KeptObject(sheet, shape.Id, KeptKind.Picture, null, null) { Shape = shape };
        }
        if (sheet.DrawingPart is { } part && sheet.Workbook.Parts.Find(part)?.Root is { } drawn)
        {
            // A picture of cells is one of the drawing, which has it all: the VML's is a copy for older versions.
            if (made.Values.Any(k => k.Kind == KeptKind.Picture))
            {
                foreach (var camera in drawn.Descendants(Painting.LivePictures.A14 + "cameraTool"))
                    made.Remove(Number((string?)camera.Attribute("spid")));
            }
            foreach (var anchor in DrawingAnchors.Of(drawn))
            {
                if (Stands(anchor) is var spid and > 0 && made.TryGetValue(spid, out var kept) && kept.Drawn == null)
                {
                    if (anchor.Elements().FirstOrDefault(e => e.Name.LocalName == "graphicFrame") is { } frame && kept.IsWhole)
                        Shaped(frame, kept);
                    kept.Drawn = anchor;
                }
                else if (made.Count > 0 && anchor.Elements().FirstOrDefault(e => e.Name.LocalName == "grpSp") is { } group)
                {
                    foreach (var (leaf, member) in SheetDrawing.Leaves(group).ToList().Index())
                    {
                        if (StandsFor(member) is var one and > 0 && made.TryGetValue(one, out var held) && held is { Drawn: null, Grouped: null })
                            (held.Grouped, held.Group, held.Leaf) = (member.Name.LocalName == "graphicFrame" && held.IsWhole ? Shaped(member, held) : member, anchor, leaf);
                    }
                }
            }
        }
        all.AddRange(made.Values.Where(k => k.IsWhole).OrderBy(k => k.Id));
    }

    /// <summary>
    /// Gives an object the hidden shape an .xlsx file has of it, in the place of the frame that names it in the drawing of a binary workbook (measured). It is made of the
    /// object's other copies, and goes into the part when something of the drawing is changed.
    /// </summary>
    static XElement Shaped(XElement frame, KeptObject kept)
    {
        var shape = new XElement(ControlMarkup.Stand(kept).Elements().First(e => e.Name.LocalName == "sp"));
        var (named, own) = (frame.Descendants().First(e => e.Name.LocalName == "cNvPr"), shape.Descendants().First(e => e.Name.LocalName == "cNvPr"));
        if ((string?)named.Attribute("name") is { } name)
            own.SetAttributeValue("name", name);
        if (frame.Elements().FirstOrDefault(e => e.Name.LocalName == "xfrm") is { } place && shape.Descendants().FirstOrDefault(e => e.Name.LocalName == "xfrm") is { } there)
            there.ReplaceNodes(place.Nodes());
        frame.ReplaceWith(shape);
        return shape;
    }

    /// <summary>The objects by their numbers, which is the order they were made in.</summary>
    public IReadOnlyList<KeptObject> All => all;

    public KeptObject? Find(int id) => all.Find(k => k.Id == id);

    /// <summary>Those the drawing has no shape for, in the order they lie.</summary>
    public IEnumerable<KeptObject> Undrawn => all.Where(k => k.Drawn == null && k.Grouped == null).OrderBy(k => k.Level).ThenBy(k => k.Id);

    // ---------------------------------------------------------------- the groups of option buttons

    ((int Revision, int Writes) Key, Dictionary<int, List<int>> Groups)? grouped;

    /// <summary>
    /// The option buttons that belong with one, itself among them, in the order they were made. Excel goes by where they
    /// lie: those wholly inside the same group box belong together, and all others of the sheet (measured with buttons
    /// that reach over an edge of their box by a little: they are with the others).
    /// </summary>
    public IReadOnlyList<int> Group(int id)
    {
        var key = (sheet.Workbook.Revision, sheet.Workbook.Parts.Writes);
        if (grouped is not { } known || known.Key != key)
        {
            var geometry = new DrawingEdits.Geometry(sheet);
            (long Left, long Top, long Right, long Bottom) Box(KeptObject kept)
            {
                var (from, to, _) = kept.Corners()!.Value;
                var ((left, top), (right, bottom)) = (geometry.Place(from.Marker), geometry.Place(to.Marker));
                return (left, top, right, bottom);
            }
            static bool Within((long Left, long Top, long Right, long Bottom) inner, (long Left, long Top, long Right, long Bottom) outer) =>
                outer.Left <= inner.Left && outer.Top <= inner.Top && outer.Right >= inner.Right && outer.Bottom >= inner.Bottom;
            var boxes = all.Where(k => k.ControlKind == ControlKind.GroupBox).Select(k => (k.Id, Box: Box(k))).ToList();
            var groups = new Dictionary<int, List<int>>();
            var byBox = new Dictionary<int, List<int>>();
            foreach (var button in all.Where(k => k.ControlKind == ControlKind.OptionButton))
            {
                var at = Box(button);
                // Of boxes in one another the inner one, of those that only overlap the one made first (measured).
                var holding = boxes.Where(b => Within(at, b.Box)).ToList();
                var box = holding.Find(b => !holding.Exists(o => o.Id != b.Id && o.Box != b.Box && Within(o.Box, b.Box))).Id;
                if (!byBox.TryGetValue(box, out var group))
                    byBox[box] = group = [];
                group.Add(button.Id);
                groups[button.Id] = group;
            }
            grouped = known = (key, groups);
        }
        return known.Groups.TryGetValue(id, out var with) ? with : [id];
    }

    /// <summary>A sheet's objects as its parts have them now.</summary>
    public static SheetObjects Of(Worksheet sheet, SheetObjects? known)
    {
        sheet.Load();
        if (known != null && ReferenceEquals(Markup(sheet, "controls", known.controls), known.controls) && ReferenceEquals(Markup(sheet, "oleObjects", known.embedded), known.embedded)
            && Bytes(sheet) == (known.drawing, known.legacy))
            return known;
        return new SheetObjects(sheet);
    }

    static (byte[]?, byte[]?) Bytes(Worksheet sheet)
    {
        var package = sheet.Workbook.Package;
        return (sheet.DrawingPart is { } drawing ? package.ReadBytes(drawing, keep: true) : null, LegacyDrawing.PartOf(sheet) is { } legacy ? package.ReadBytes(legacy, keep: true) : null);
    }

    /// <summary>The number of the VML shape a hidden shape of the drawing stands for (a14:compatExt); 0 for a shape of its own.</summary>
    public static int Stands(XElement anchor) => anchor.Elements().FirstOrDefault(e => e.Name.LocalName is "sp" or "pic" or "graphicFrame") is { } shape ? StandsFor(shape) : 0;

    /// <summary>The same of the shape itself, as one stands in a group.</summary>
    public static int StandsFor(XElement shape)
    {
        return shape.Name.LocalName is "sp" or "pic" or "graphicFrame" && shape.Elements().FirstOrDefault()?.Elements().FirstOrDefault(e => e.Name.LocalName == "cNvPr") is { } named
            ? Number((string?)named.Descendants().FirstOrDefault(e => e.Name.LocalName == "compatExt")?.Attribute("spid")) : 0;
    }

    /// <summary>The number in the id of a VML shape (_x0000_s1025); 0 for none.</summary>
    public static int Number(string? spid) =>
        spid?.LastIndexOf('s') is >= 0 and var at && int.TryParse(spid.AsSpan(at + 1), NumberStyles.None, CultureInfo.InvariantCulture, out var id) ? id : 0;

    // ---------------------------------------------------------------- the lists in the sheet's markup

    /// <summary>The section that holds one of the sheet's lists: the list, or an alternative with it in a branch.</summary>
    public static SheetSection? Section(Worksheet sheet, string list) =>
        sheet.Sections.Find(s => s.Markup != null && (s.Name == list || s.Name.Length == 0 && Holds(s.Markup, list)));

    static bool Holds(string markup, string list) => markup.Contains("<" + list, StringComparison.Ordinal) || markup.Contains(":" + list, StringComparison.Ordinal);

    static string? Markup(Worksheet sheet, string list, string? known)
    {
        foreach (var section in sheet.Sections)
        {
            if (section.Markup is { } markup && (section.Name == list || section.Name.Length == 0 && (ReferenceEquals(markup, known) || Holds(markup, list))))
                return markup;
        }
        return null;
    }

    /// <summary>The list itself in its section's markup: that of the branch newer versions read.</summary>
    public static XElement? List(XElement root, string list) => root.Name.LocalName == list ? root : root.Descendants().FirstOrDefault(e => e.Name.LocalName == list);

    /// <summary>The entries of a list, each as the branch has it that newer versions read.</summary>
    static IEnumerable<XElement> Entries(XElement root, string list)
    {
        foreach (var child in List(root, list)?.Elements() ?? [])
        {
            var entry = child.Name == MarkupCompatibility.Mc + "AlternateContent" ? child.Elements().SelectMany(b => b.Elements()).FirstOrDefault(e => e.Name.LocalName is "control" or "oleObject") : child;
            if (entry?.Name.LocalName is "control" or "oleObject")
                yield return entry;
        }
    }

    /// <summary>Writes the copies of objects that were changed back into the parts they stand in, each part once.</summary>
    public static void Save(Worksheet sheet, IReadOnlyList<KeptObject> changed)
    {
        if (changed.Count == 0)
            return;
        var parts = sheet.Workbook.Parts;
        var (drawing, legacy) = (false, (LegacyDrawing?)null);
        var lists = new Dictionary<string, XElement>(StringComparer.Ordinal);
        foreach (var kept in changed)
        {
            if (kept.Took("settings") && kept.Link is { External: false } link && kept.Settings != null)
                parts.Write(link.Target, parts.Read(link.Target));
            drawing |= kept.Took("drawing") && kept.Stand != null;
            if (kept.Took("legacy"))
                legacy ??= kept.Shape?.Drawing;
            if (kept.Took("entry") && kept.Entry != null)
                lists[kept.Kind == KeptKind.Embedded ? "oleObjects" : "controls"] = kept.Entry;
        }
        if (drawing && sheet.DrawingPart is { } part)
            parts.Write(part, parts.Read(part));
        legacy?.Write();
        foreach (var (list, entry) in lists)
            Write(sheet, list, entry);
        sheet.Touch();
    }

    /// <summary>Writes the list an entry stands in back into the sheet.</summary>
    public static void Write(Worksheet sheet, string list, XElement anywhere)
    {
        if (Section(sheet, list) is not { } section)
            return;
        var root = anywhere.AncestorsAndSelf().Last();
        if (List(root, list) is { HasElements: true })
            section.Markup = root.ToString(SaveOptions.DisableFormatting);
        else
            sheet.Sections.Remove(section);
        sheet.MarkupChanged();
        sheet.Touch();
    }
}

/// <summary>One object of a sheet with its copies in the sheet's parts (see SheetObjects).</summary>
sealed class KeptObject(Worksheet sheet, int id, KeptKind kind, XElement? entry, Relationship? link)
{
    static readonly XNamespace Xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
    const long Pixel = 9525;

    XElement? made;

    public Worksheet Sheet { get; } = sheet;

    public int Id { get; } = id;

    public KeptKind Kind { get; } = kind;

    /// <summary>The entry of the sheet's controls or oleObjects; null for an object only the VML has.</summary>
    public XElement? Entry { get; } = entry;

    /// <summary>What the entry names: the part of a control's settings, of an ActiveX control, of the embedded file, or a linked one.</summary>
    public Relationship? Link { get; } = link;

    public LegacyShape? Shape { get; set; }

    /// <summary>The object's hidden shape in the drawing; null for one the drawing does not have.</summary>
    public XElement? Drawn { get; set; }

    /// <summary>The shape that stands for a control in a group of the drawing, and the anchor of that group; null for one that stands alone.</summary>
    public XElement? Grouped { get; set; }

    public XElement? Group { get; set; }

    /// <summary>How many objects of its group lie beneath it, those of the groups in that counted one by one.</summary>
    public int Leaf { get; set; }

    /// <summary>What the drawing has for the object: its anchor, or its shape in a group.</summary>
    public XElement? Stand => Drawn ?? Grouped;

    /// <summary>What says where the object lies and whether it prints: controlPr or objectPr of its entry; null where the entry says nothing.</summary>
    public XElement? Properties => Entry?.Elements().FirstOrDefault(e => e.Name.LocalName is "controlPr" or "objectPr");

    /// <summary>All a control says of itself but its place, to tell whether it has been changed.</summary>
    public string State
    {
        get
        {
            var said = new System.Text.StringBuilder(Settings?.ToString(SaveOptions.DisableFormatting));
            if (Shape?.Element is { } shape)
            {
                var looks = new XElement(shape);
                looks.Attribute("style")?.Remove();
                looks.Descendants().Where(e => e.Name.LocalName == "Anchor").Remove();
                said.Append(looks.ToString(SaveOptions.DisableFormatting));
            }
            if (Kind == KeptKind.ActiveX && Link is { External: false } link && Sheet.Workbook.Package is var package && package.Exists(link.Target))
            {
                foreach (var part in package.Relationships(link.Target).Where(r => !r.External && package.Exists(r.Target)).Select(r => r.Target).Prepend(link.Target))
                    said.Append(Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(package.ReadBytes(part, false))));
            }
            return said.ToString();
        }
    }

    /// <summary>The settings of a form control in the part of their own; null where the VML alone has them, or can be read.</summary>
    public XElement? Settings => Kind == KeptKind.Control && Link is { External: false } link ? Sheet.Workbook.Parts.Find(link.Target)?.Root : null;

    /// <summary>Whether enough of the object is there to show it.</summary>
    public bool IsWhole => (Kind != KeptKind.Control || ControlKind != null) && Corners() != null;

    /// <summary>Which form control it is, by its settings, or by its shape where these name none; null for other objects and for a kind Excel does not know.</summary>
    public ControlKind? ControlKind => Kind != KeptKind.Control ? null
        : (Settings is { } settings ? ControlProperties.KindOf((string?)settings.Attribute("objectType") ?? "") : null) ?? ControlProperties.KindOf(Shape?.Type ?? "");

    /// <summary>The object's shape in the drawing, or one like it made of what the other parts say.</summary>
    public XElement Anchor => Drawn ?? (made ??= ControlMarkup.Stand(this));

    /// <summary>The corners of the object, by cells and offsets in EMU, as the copy has them Excel reads; null where none has.</summary>
    public (Corner From, Corner To, DrawingPlacement Placement)? Corners()
    {
        if (Properties?.Elements().FirstOrDefault(e => e.Name.LocalName == "anchor") is { } anchor && DrawingEdits.Marker(anchor, "from") is { } from && DrawingEdits.Marker(anchor, "to") is { } to)
            return (new Corner(from), new Corner(to), !SheetSections.Flag(anchor, "moveWithCells", false) ? DrawingPlacement.Fixed : SheetSections.Flag(anchor, "sizeWithCells", false) ? DrawingPlacement.MoveAndSize : DrawingPlacement.Move);
        if (Shape?.Field("Anchor") is { } text && Numbers(text) is { } n)
        {
            var (begin, end) = (new Corner(n[0], n[1] * Pixel, n[2], n[3] * Pixel), new Corner(n[4], n[5] * Pixel, n[6], n[7] * Pixel));
            // A scroll bar of a dialog is as thick as those of Windows, whatever its file says (measured with twelve of 9 to 25.5
            // points, all of which Excel read as 12.75).
            if (Sheet.Kind == SheetKind.Dialog && ControlKind == Xlsx.ControlKind.ScrollBar)
            {
                var geometry = new DrawingEdits.Geometry(Sheet);
                var ((left, top), (right, bottom)) = (geometry.Place(begin.Marker), geometry.Place(end.Marker));
                end = new Corner(Shape.Flag("Horiz", false) ? geometry.Marker(right, top + 17 * Pixel) : geometry.Marker(left + 17 * Pixel, bottom));
            }
            return (begin, end,
                Shape.Flag("MoveWithCells", false) ? DrawingPlacement.Fixed : Shape.Flag("SizeWithCells", false) ? DrawingPlacement.Move : DrawingPlacement.MoveAndSize);
        }
        if (Shape?.InGroup is { } place)
        {
            var geometry = new DrawingEdits.Geometry(Sheet);
            Corner At(double x, double y) => new(geometry.Marker((long)Math.Round(Math.Max(0, x) * 12700), (long)Math.Round(Math.Max(0, y) * 12700)));
            return (At(place.Left, place.Top), At(place.Left + place.Width, place.Top + place.Height), DrawingPlacement.MoveAndSize);
        }
        if (Drawn is { } drawn && DrawingEdits.Marker(drawn, "from") is { } first && DrawingEdits.Marker(drawn, "to") is { } last)
            return (new Corner(first), new Corner(last), (string?)drawn.Attribute("editAs") switch { "oneCell" => DrawingPlacement.Move, "absolute" => DrawingPlacement.Fixed, _ => DrawingPlacement.MoveAndSize });
        return null;
    }

    /// <summary>The eight numbers of an x:Anchor: the cells of two corners and how many pixels into them those lie.</summary>
    static int[]? Numbers(string text)
    {
        var parts = text.Split(',');
        var numbers = new int[8];
        for (var i = 0; i < 8; i++)
        {
            if (parts.Length != 8 || !int.TryParse(parts[i].Trim(), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out numbers[i]) || numbers[i] < 0)
                return null;
        }
        return numbers;
    }

    /// <summary>Whether the object prints with its sheet.</summary>
    public bool Prints => Properties != null ? SheetSections.Flag(Properties, "print", true) : Shape?.Flag("PrintObject", true) ?? true;

    public bool Locked => Properties != null ? SheetSections.Flag(Properties, "locked", true) : Shape?.Flag("Locked", true) ?? true;

    public bool Enabled => Properties != null ? !SheetSections.Flag(Properties, "disabled", false) : !(Shape?.Flag("Disabled", false) ?? false);

    /// <summary>The macro a click on the object calls; empty for none.</summary>
    public string Macro => (Properties != null ? (string?)Properties.Attribute("macro") : Shape?.Field("FmlaMacro")) ?? "";

    /// <summary>Whether the object is hidden, which only its VML says (its shape in the drawing always is).</summary>
    public bool Hidden => string.Equals(Shape?.Style("visibility"), "hidden", StringComparison.OrdinalIgnoreCase);

    /// <summary>What a screen reader says in the object's place.</summary>
    public string Description => (Properties != null ? (string?)Properties.Attribute("altText") : (string?)Shape?.Element?.Attribute("alt")) ?? "";

    /// <summary>How high the object lies among those of the VML.</summary>
    public int Level => int.TryParse(Shape?.Style("z-index"), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var level) ? level : 0;

    /// <summary>
    /// A picture as the drawing would have it of the one the file keeps of an ActiveX control or an embedded object, and
    /// the part whose relationships it names; null for a form control, which is drawn, and where there is none.
    /// </summary>
    public XElement? Picture(out string? source)
    {
        source = null;
        if (Kind == KeptKind.Control)
            return null;
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main", r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        var package = Sheet.Workbook.Package;
        var id = Properties?.Attributes().FirstOrDefault(n => n.Name.LocalName == "id" && n.Name.NamespaceName.EndsWith("/relationships", StringComparison.Ordinal))?.Value;
        if (id != null && Sheet.Part is { } sheet && package.Relationship(sheet, id) is { External: false } link && package.Exists(link.Target))
            source = sheet;
        else if (Shape?.Element?.Elements().FirstOrDefault(e => e.Name.LocalName == "imagedata") is { } data && ((string?)data.Attribute(LegacyDrawing.O + "relid") ?? (string?)data.Attribute(r + "id")) is { } legacy
            && package.Relationship(Shape.Drawing.Part, legacy) is { External: false } old && package.Exists(old.Target))
            (source, id) = (Shape.Drawing.Part, legacy);
        else
            return null;
        return new XElement(Xdr + "pic", new XElement(Xdr + "nvPicPr", new XElement(Xdr + "cNvPr", new XAttribute("id", Id), new XAttribute("name", "")), new XElement(Xdr + "cNvPicPr")),
            new XElement(Xdr + "blipFill", new XElement(a + "blip", new XAttribute(r + "embed", id)), new XElement(a + "stretch", new XElement(a + "fillRect"))),
            new XElement(Xdr + "spPr", new XElement(a + "prstGeom", new XAttribute("prst", "rect"), new XElement(a + "avLst"))));
    }

    // ---------------------------------------------------------------- changes, written into every copy

    public void Rename(string name)
    {
        if (Entry is { } entry && entry.Name.LocalName == "control")
        {
            if (Kind == KeptKind.ActiveX && (string?)entry.Attribute("name") is { } before)
                ControlNames.Became(Sheet, before, name);
            // One for older versions stands beside it.
            foreach (var one in entry.Parent?.Parent is { Name.LocalName: "AlternateContent" } alternate ? alternate.Descendants(entry.Name).ToList() : [entry])
                one.SetAttributeValue("name", name);
            written.Add("entry");
        }
        // The VML has the name for the id of its shape, but where it is the one Excel gave (measured).
        if (Shape is { } shape)
        {
            var given = ControlKind is not { } kind || name != $"{ObjectNames.Control(kind)} {(Id % 1024).ToString(CultureInfo.InvariantCulture)}";
            var number = "_x0000_s" + Id.ToString(CultureInfo.InvariantCulture);
            shape.Put("id", given ? System.Xml.XmlConvert.EncodeLocalName(name) : number);
            shape.Put(LegacyDrawing.O + "spid", given ? number : null);
            written.Add("legacy");
        }
        foreach (var other in Drawn is { } drawn ? DrawingAnchors.Others(drawn) : [])
            other.Descendants().FirstOrDefault(e => e.Name.LocalName == "cNvPr")?.SetAttributeValue("name", name);
    }

    public void Describe(string? text)
    {
        if (Properties is { } properties)
        {
            properties.SetAttributeValue("altText", text);
            written.Add("entry");
        }
        Shape?.Put("alt", text);
        written.Add("legacy");
    }

    public void Hide(bool hidden)
    {
        Shape?.Style("visibility", hidden ? "hidden" : null);
        written.Add("legacy");
    }

    public void Raise(int level)
    {
        Shape?.Style("z-index", level.ToString(CultureInfo.InvariantCulture));
        written.Add("legacy");
    }

    readonly HashSet<string> written = [];

    /// <summary>Sets an attribute of the entry's controlPr or objectPr, and what the VML says for it.</summary>
    public void Set(string attribute, string? value, string legacy, string? said)
    {
        if (Properties is { } properties && (string?)properties.Attribute(attribute) != value)
        {
            properties.SetAttributeValue(attribute, value);
            written.Add("entry");
        }
        Shape?.Set(legacy, said == null ? null : [said]);
        // What calls a macro is a button to those who read the VML, and takes a click anywhere on its ground.
        if (attribute == "macro" && Shape is { } shape)
        {
            shape.Put(LegacyDrawing.O + "button", value == null ? null : "t");
            if (ControlKind != Xlsx.ControlKind.Button && shape.Element?.Element(LegacyDrawing.V + "fill") is { } ground)
            {
                ground.SetAttributeValue(LegacyDrawing.O + "detectmouseclick", value == null ? null : "t");
                shape.Changed();
            }
        }
        written.Add("legacy");
    }

    /// <summary>Gives the object a place in every copy.</summary>
    public void Seat(Corner from, Corner to, DrawingPlacement placement, DrawingEdits.Geometry geometry)
    {
        if (Properties?.Elements().FirstOrDefault(e => e.Name.LocalName == "anchor") is { } anchor)
        {
            foreach (var (name, corner) in new[] { ("from", from), ("to", to) })
            {
                if (anchor.Elements().FirstOrDefault(e => e.Name.LocalName == name) is not { } marker)
                    continue;
                marker.Elements().Remove();
                marker.Add(corner.Elements());
            }
            anchor.SetAttributeValue("moveWithCells", placement == DrawingPlacement.Fixed ? null : "1");
            anchor.SetAttributeValue("sizeWithCells", placement == DrawingPlacement.MoveAndSize ? "1" : null);
            written.Add("entry");
        }
        if (Shape is { Groups.Count: > 0 } member)
        {
            var ((x, y), (right, bottom)) = (geometry.Place(from.Marker), geometry.Place(to.Marker));
            member.PutInGroup(x / 12700.0, y / 12700.0, (right - x) / 12700.0, (bottom - y) / 12700.0);
            written.Add("legacy");
        }
        else if (Shape is { } shape)
        {
            shape.Set("Anchor", string.Join(", ", new[] { from, to }.SelectMany(c => new[] { c.Column, c.ColumnOffset / Pixel, c.Row, c.RowOffset / Pixel }).Select(n => n.ToString(CultureInfo.InvariantCulture))));
            shape.Set("MoveWithCells", placement == DrawingPlacement.Fixed ? [""] : null);
            shape.Set("SizeWithCells", placement == DrawingPlacement.MoveAndSize ? null : [""]);
            var ((left, top), (right, bottom)) = (geometry.Place(from.Marker), geometry.Place(to.Marker));
            if (ControlKind == Xlsx.ControlKind.ListBox)
                shape.Set("Page", ControlSizes.Lines((bottom - top) / (double)Pixel).ToString(CultureInfo.InvariantCulture));
            foreach (var (name, emu) in new[] { ("margin-left", left), ("margin-top", top), ("width", right - left), ("height", bottom - top) })
            {
                if (shape.Style(name) != null)
                    shape.Style(name, (Math.Max(0, emu) / 12700.0).ToString("0.##", CultureInfo.InvariantCulture) + "pt");
            }
            written.Add("legacy");
        }
        if (Drawn is { } drawn)
        {
            foreach (var place in DrawingAnchors.Others(drawn).Prepend(drawn))
            {
                foreach (var (name, corner) in new[] { ("from", from), ("to", to) })
                    place.Element(Xdr + name)?.ReplaceNodes(corner.Elements());
                place.SetAttributeValue("editAs", placement switch { DrawingPlacement.Move => "oneCell", DrawingPlacement.Fixed => "absolute", _ => null });
            }
            written.Add("drawing");
        }
    }

    /// <summary>
    /// How many entries a list box shows: Excel keeps it in the VML alone and stretches so many over the list's height,
    /// whatever that is (measured: a list six entries high whose x:Page is 1 shows one, as high as all of it).
    /// </summary>
    public int Lines(double height) => int.TryParse(Shape?.Field("Page"), NumberStyles.None, CultureInfo.InvariantCulture, out var lines) && lines > 0 ? lines : ControlSizes.Lines(height);

    /// <summary>Notes that a copy was changed from elsewhere: entry, legacy, settings or drawing.</summary>
    public void Changed(string copy) => written.Add(copy);

    /// <summary>Writes the copies that were changed back into the parts they stand in.</summary>
    public void Write() => SheetObjects.Save(Sheet, [this]);

    /// <summary>Whether a copy was changed, which is written now.</summary>
    internal bool Took(string copy) => written.Remove(copy);
}

/// <summary>A corner of an object: the cell it lies in and how far into it, in EMU.</summary>
readonly record struct Corner(int Column, long ColumnOffset, int Row, long RowOffset)
{
    static readonly XNamespace Xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";

    public Corner((int Column, long ColumnOffset, int Row, long RowOffset) marker)
        : this(Math.Clamp(marker.Column, 0, Grid.Columns - 1), Math.Max(0, marker.ColumnOffset), Math.Clamp(marker.Row, 0, Grid.Rows - 1), Math.Max(0, marker.RowOffset)) { }

    public (int Column, long ColumnOffset, int Row, long RowOffset) Marker => (Column, ColumnOffset, Row, RowOffset);

    public XElement[] Elements() =>
        [.. new (string Name, long Value)[] { ("col", Column), ("colOff", ColumnOffset), ("row", Row), ("rowOff", RowOffset) }.Select(p => new XElement(Xdr + p.Name, p.Value.ToString(CultureInfo.InvariantCulture)))];
}
