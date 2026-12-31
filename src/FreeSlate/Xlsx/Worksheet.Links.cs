using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx;

/// <summary>A hyperlink of cells.</summary>
/// <param name="Range">The cells that lead there.</param>
/// <param name="Address">Where it leads outside the workbook: a page, a file, a mail address; null for a place in the workbook.</param>
/// <param name="Location">The place within: a cell ("Sheet2!A1") or a defined name of the workbook or of the file, or the part of a page behind its #.</param>
/// <param name="Tip">The text shown when the pointer rests on it.</param>
public sealed record Hyperlink(RangeRef Range, string? Address, string? Location, string? Tip);

/// <summary>A note at a cell.</summary>
/// <param name="Visible">Whether the note's box always shows, not only when the pointer rests on the cell.</param>
public sealed record CellNote(CellRef Cell, string Text, string? Author, bool Visible);

// Hyperlinks and notes.
public sealed partial class Worksheet
{
    /// <summary>The sheet's hyperlinks.</summary>
    public IReadOnlyList<Hyperlink> Hyperlinks
    {
        get
        {
            Load();
            return RangeEditor.Links(this, new RangeRef(0, 0, Grid.Rows - 1, Grid.Columns - 1))
                .Select(l => new Hyperlink(l.Range, l.External?.Target, (string?)l.Element.Attribute("location"), (string?)l.Element.Attribute("tooltip"))).ToList();
        }
    }

    /// <summary>
    /// Makes cells lead to a page, a file or a mail address ("https://example.com/", "report.pdf", "mailto:info@example.com")
    /// and, behind a # or as the place given, to a place there. As in Excel (measured) the first cell gets the text, or
    /// the address, where it holds nothing yet, the cells take the style Hyperlink, and a link they had is replaced.
    /// </summary>
    public void SetHyperlink(RangeRef range, string address, string? text = null, string? place = null, string? tip = null)
    {
        ArgumentNullException.ThrowIfNull(address);
        var (target, location, shown) = Written(address, place);
        Link(range, target, location, text, shown, tip);
    }

    /// <summary>An address and a place as files have them, and what a link shows without a text of its own: where it leads, a place behind a dash (measured).</summary>
    static (string? Target, string? Place, string Shown) Written(string address, string? place)
    {
        var target = address.Trim();
        if (place == null && target.IndexOf('#') is >= 0 and var at)
            (target, place) = (target[..at], target[(at + 1)..]);
        target = Whole(target);
        var shown = string.IsNullOrEmpty(place) ? target : target.Length == 0 ? place : target + " - " + place;
        // A file by its path is written as an address.
        if (target.Length > 2 && (target[1] == ':' && target[2] is '\\' or '/' || target.StartsWith(@"\\", StringComparison.Ordinal)))
            target = "file:///" + target;
        return (target.Length == 0 ? null : target.Replace(" ", "%20", StringComparison.Ordinal), string.IsNullOrEmpty(place) ? null : place, shown);
    }

    /// <summary>Makes cells that hold something and have no link yet lead somewhere, all of them in one go. They keep the look they have.</summary>
    internal void AddHyperlinks(IReadOnlyCollection<(RangeRef Range, ObjectLink Goal)> links)
    {
        if (links.Count == 0 || Part == null)
            return;
        var written = links.Select(l => (l.Range, Goal: l.Goal.Address is { } address ? Written(address, l.Goal.Location) : (null, l.Goal.Location, l.Goal.Location ?? ""))).ToList();
        var ids = new Queue<string>(RangeEditor.AddRelationships(Workbook.Package, Part, RangeEditor.HyperlinkType, written.Where(l => l.Goal.Item1 != null).Select(l => l.Goal.Item1!), true));
        var (section, element) = RangeEditor.Section(this, "hyperlinks");
        foreach (var (range, (target, place, shown)) in written)
        {
            var link = new XElement(element.Name.Namespace + "hyperlink", new XAttribute("ref", range.ToMarkup()));
            if (target != null)
                link.SetAttributeValue(XName.Get("id", RangeEditor.RelationshipsNamespace), ids.Dequeue());
            link.SetAttributeValue("location", place);
            link.SetAttributeValue("display", shown);
            element.Add(link);
        }
        RangeEditor.Write(this, section, element, "hyperlink");
        Touch();
    }

    public void SetHyperlink(string range, string address, string? text = null, string? place = null, string? tip = null) => SetHyperlink(RangeRef.Parse(range), address, text, place, tip);

    /// <summary>An address of a page with its path: that of a server alone ends with a slash in Excel (measured: https://example.com is https://example.com/).</summary>
    static string Whole(string address)
    {
        var host = address.IndexOf("://", StringComparison.Ordinal) + 3;
        return host > 3 && host < address.Length && address[..host].ToUpperInvariant() is "HTTP://" or "HTTPS://" && address.AsSpan(host).IndexOfAny('/', '?', '\\') < 0 ? address + "/" : address;
    }

    /// <summary>Makes cells lead to a place in the workbook: a cell or a range ("Sheet2!A1", "'My data'!B3:C9") or a defined name.</summary>
    public void SetHyperlinkToPlace(RangeRef range, string place, string? text = null, string? tip = null)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(place);
        Link(range, null, place.TrimStart('#'), text, place.TrimStart('#'), tip);
    }

    public void SetHyperlinkToPlace(string range, string place, string? text = null, string? tip = null) => SetHyperlinkToPlace(RangeRef.Parse(range), place, text, tip);

    /// <summary>
    /// Takes the hyperlinks of cells away. As in Excel a link of several cells goes from all of them, and with it the
    /// cells' formats unless they are kept (Range.ClearHyperlinks).
    /// </summary>
    public void RemoveHyperlinks(RangeRef range, bool keepFormats = false)
    {
        Checked(range);
        Formattable("insertHyperlinks");
        Refusals.Unshared(Workbook);
        if (keepFormats)
            RangeEditor.RemoveLinks(this, range, whole: true);
        else
        {
            foreach (var link in RangeEditor.Links(this, new RangeRef(0, 0, Grid.Rows - 1, Grid.Columns - 1)).Where(l => l.Range.Intersects(range)).ToList())
            {
                RangeEditor.RemoveLinks(this, link.Range);
                Restyle(link.Range, _ => 0);
            }
        }
        DropLinkTargets();
        Touch();
    }

    public void RemoveHyperlinks(string range, bool keepFormats = false) => RemoveHyperlinks(RangeRef.Parse(range), keepFormats);

    void Link(RangeRef range, string? target, string? place, string? text, string shown, string? tip)
    {
        CheckLink(target, place, text, tip);
        Checked(range);
        Formattable("insertHyperlinks");
        Refusals.Unshared(Workbook);
        RangeEditor.Locked(this, range);
        if (Part == null)
            throw new InvalidOperationException($"The sheet {Name} has no part.");
        if ((text ?? shown).Length > 0 && this[range.Row, range.Column].IsEmpty && !HasFormula(range.Row, range.Column))
            SetValue(range.Row, range.Column, text ?? shown);
        RangeEditor.RemoveLinks(this, range);
        var (section, element) = RangeEditor.Section(this, "hyperlinks");
        var link = new XElement(element.Name.Namespace + "hyperlink", new XAttribute("ref", range.ToMarkup()));
        if (target != null)
            link.SetAttributeValue(XName.Get("id", RangeEditor.RelationshipsNamespace), RangeEditor.AddRelationship(Workbook.Package, Part, RangeEditor.HyperlinkType, target, true));
        link.SetAttributeValue("location", place);
        link.SetAttributeValue("tooltip", string.IsNullOrEmpty(tip) ? null : tip);
        // The text the link was given is written where the cells do not show it themselves; an address may be longer than a text there.
        var said = text ?? shown;
        if (target == null || !range.IsSingleCell || this[range.Row, range.Column] is not { Kind: ValueKind.Text } value || value.Text != said)
            link.SetAttributeValue("display", said.Length > Openable.LongestPlace ? said[..Openable.LongestPlace] : said);
        element.Add(link);
        RangeEditor.Write(this, section, element, "hyperlink");
        DropLinkTargets();
        SetNamedStyle(range, "Hyperlink");
        Touch();
    }

    /// <summary>Refuses what Excel refuses of a link: a server whose name is none, a place, a text or a tip that is too long.</summary>
    static void CheckLink(string? address, string? place, string? text, string? tip)
    {
        if (address != null && !Openable.IsAddress(address))
            throw new ArgumentException($"'{address}' is no address: the name of its server holds a sign such names do not have.", nameof(address));
        if (place?.Length > Openable.LongestPlace || text?.Length > Openable.LongestPlace)
            throw new ArgumentException("The place a link leads to, and its text, have no more than 2,084 characters.", place?.Length > Openable.LongestPlace ? nameof(place) : nameof(text));
        if (tip?.Length > Openable.LongestWord)
            throw new ArgumentException("The tip of a link has no more than 255 characters.", nameof(tip));
    }

    /// <summary>Relationships of hyperlinks no hyperlink names any more go.</summary>
    void DropLinkTargets()
    {
        if (Part == null)
            return;
        var used = new HashSet<string>(StringComparer.Ordinal);
        foreach (var section in Sections.Where(s => s.Markup != null && s.Name is "hyperlinks" or "extLst" or ""))
        {
            if (SheetMarkup.Parse(section.Markup!) is { } element)
                used.UnionWith(element.Descendants().Attributes().Where(a => a.Name.NamespaceName == RangeEditor.RelationshipsNamespace).Select(a => a.Value));
        }
        foreach (var relationship in Workbook.Package.Relationships(Part).Where(r => r.Is("hyperlink") && !used.Contains(r.Id)).ToList())
            RangeEditor.Unrelate(Workbook.Package, Part, relationship.Id);
    }

    // ---------------------------------------------------------------- notes

    /// <summary>The notes of the sheet's cells (not the threads of comments, whose first words Excel also keeps as notes).</summary>
    public IReadOnlyList<CellNote> Notes
    {
        get
        {
            Load();
            return CommentEdits.Notes(this, new RangeRef(0, 0, Grid.Rows - 1, Grid.Columns - 1))
                .Select(n => new CellNote(n.Cell, CommentEdits.Text(n.Comment), string.IsNullOrEmpty(n.Author) ? null : n.Author, CommentEdits.Shows(n.Shape))).ToList();
        }
    }

    /// <summary>The note of a cell; null for a cell without one.</summary>
    public CellNote? Note(int row, int column) => Notes.FirstOrDefault(n => n.Cell == new CellRef(row, column));

    /// <summary>
    /// Gives a cell a note, or the one it has another text. The box lies right of the cell as Excel puts it (measured: 15
    /// pixels beside it and 10 above), 96 points wide and 64.5 high unless told otherwise.
    /// </summary>
    public void SetNote(int row, int column, string text, string? author = null, double? width = null, double? height = null)
    {
        ArgumentNullException.ThrowIfNull(text);
        Check(row, column);
        Formattable("objects");
        CommentEdits.Set(this, new CellRef(row, column), text, author, width, height);
        Touch();
    }

    public void SetNote(string cell, string text, string? author = null, double? width = null, double? height = null)
    {
        var place = CellRef.Parse(cell);
        SetNote(place.Row, place.Column, text, author, width, height);
    }

    /// <summary>Shows the box of a cell's note always, or only when the pointer rests on the cell.</summary>
    public void ShowNote(int row, int column, bool visible)
    {
        Check(row, column);
        Formattable("objects");
        if (!CommentEdits.Show(this, new CellRef(row, column), visible))
            throw new InvalidOperationException($"The cell {new CellRef(row, column)} has no note.");
        Touch();
    }

    /// <summary>Takes a cell's note away; false where it had none.</summary>
    public bool RemoveNote(int row, int column)
    {
        Check(row, column);
        Formattable("objects");
        if (!CommentEdits.Remove(this, new CellRef(row, column)))
            return false;
        Touch();
        return true;
    }
}
