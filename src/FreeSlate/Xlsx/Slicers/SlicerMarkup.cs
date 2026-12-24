using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Slicers;

/// <summary>
/// The names files have for slicers and timelines ([MS-XLSX] 2.6.67 to 2.6.118): the kinds of their parts, the
/// relationships that name them, and the extensions of the workbook and the sheets that list them, as Excel 16 writes them.
/// </summary>
static class SlicerMarkup
{
    public static readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    public static readonly XNamespace X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
    public static readonly XNamespace X15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";
    public static readonly XNamespace Xr10 = "http://schemas.microsoft.com/office/spreadsheetml/2016/revision10";
    public static readonly XNamespace Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    public static readonly XNamespace Office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    // The relationships: of the workbook to the filters, of a sheet to the parts of what it shows of them.
    public const string CacheRelationship = "http://schemas.microsoft.com/office/2007/relationships/slicerCache";
    public const string SlicersRelationship = "http://schemas.microsoft.com/office/2007/relationships/slicer";
    public const string TimelineCacheRelationship = "http://schemas.microsoft.com/office/2011/relationships/timelineCache";
    public const string TimelinesRelationship = "http://schemas.microsoft.com/office/2011/relationships/timeline";

    public const string CacheType = "application/vnd.ms-excel.slicerCache+xml";
    public const string SlicersType = "application/vnd.ms-excel.slicer+xml";
    public const string TimelineCacheType = "application/vnd.ms-excel.timelineCache+xml";
    public const string TimelinesType = "application/vnd.ms-excel.timeline+xml";

    /// <summary>The workbook's extension with the pivot caches no pivot table summarizes any more, but slicers still show.</summary>
    public const string KeptCaches = "{876F7934-8845-4945-9796-88D515C7AA90}";

    /// <summary>The same for timelines on the data model.</summary>
    public const string KeptTimelineCaches = "{A2CB5862-8E78-49c6-8D9D-AF26E26ADB89}";

    /// <summary>The workbook's extensions with the caches of pivot tables that stand on no sheet but behind charts, and with these tables themselves.</summary>
    public const string ChartCaches = "{841E416B-1EF1-43b6-AB56-02D37102CBD5}";
    public const string ChartTables = "{983426D0-5260-488c-9760-48F4B6AC55F4}";

    /// <summary>The workbook's extension with the filters of pivot tables, the one with those of tables, and that with the timelines'.</summary>
    public const string PivotCaches = "{BBE1A952-AA13-448e-AADC-164F8A28A991}";
    public const string TableCaches = "{46BE6895-7355-4a93-B00E-2C351335B9C9}";
    public const string TimelineCaches = "{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}";

    /// <summary>A sheet's extension with its slicers of pivot tables, the one with those of tables, and that with its timelines.</summary>
    public const string PivotSlicers = "{A8765BA9-456A-4dab-B4F3-ACF838C121DE}";
    public const string TableSlicers = "{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}";
    public const string Timelines = "{7E03D99C-DC04-49d9-9315-930204A7B6E9}";

    /// <summary>The extension of a slicer cache that ties it to a column of a table.</summary>
    public const string TableCache = "{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}";

    /// <summary>What a graphic frame in a drawing holds where it stands for a slicer or a timeline.</summary>
    public const string SlicerFrame = "http://schemas.microsoft.com/office/drawing/2010/slicer";
    public const string TimelineFrame = "http://schemas.microsoft.com/office/drawing/2012/timeslicer";

    /// <summary>The root of a part, null where the part is gone, is no XML or holds something else.</summary>
    public static XElement? Read(Workbook book, string part, string root)
    {
        if (!book.Package.Exists(part))
            return null;
        try
        {
            return book.Parts.Read(part).Root is { } element && element.Name.LocalName == root ? element : null;
        }
        catch (Exception e) when (e is XmlException or InvalidDataException)
        {
            return null;
        }
    }

    /// <summary>The object on a sheet that is wanted; null where the sheet has none, or a drawing that cannot be read.</summary>
    public static SheetDrawing? Drawn(Worksheet sheet, Func<SheetDrawing, bool> wanted)
    {
        try
        {
            return sheet.Drawings.FirstOrDefault(wanted);
        }
        catch (Exception e) when (e is XmlException or InvalidDataException)
        {
            return null;
        }
    }

    public static IEnumerable<XElement> Children(this XElement? element, string name) => element?.Elements().Where(e => e.Name.LocalName == name) ?? [];

    public static XElement? Child(this XElement? element, string name) => element.Children(name).FirstOrDefault();

    public static string? Text(XElement element, string name) => PivotMarkup.Decode((string?)element.Attribute(name));

    /// <summary>A day as these parts write it: 2024-02-01T00:00:00.</summary>
    public static string Text(DateTime day) => day.ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture);

    /// <summary>A day read from a part; null for a text that is none.</summary>
    public static DateTime? Day(string? text)
    {
        if (text is not { Length: >= 10 })
            return null;
        // What follows the seconds (a fraction, a zone) says nothing of a day.
        return DateTime.TryParseExact(text.Length > 19 ? text[..19] : text, ["yyyy-MM-ddTHH:mm:ss", "yyyy-MM-dd"], CultureInfo.InvariantCulture, DateTimeStyles.None, out var day) ? day : null;
    }

    /// <summary>The number files know an element by whatever its name is (xr10:uid); null where it has none.</summary>
    public static string? Uid(XElement element) => (string?)element.Attribute(Xr10 + "uid");
}

/// <summary>
/// A slicer or a timeline in its sheet's part of them: found again by the number files give it, or by its name, where the
/// part was read anew.
/// </summary>
sealed class SlicerEntry
{
    readonly Worksheet sheet;
    readonly string root;
    XElement element;
    string? uid;
    int place;

    public SlicerEntry(Worksheet sheet, string part, string root, XElement element)
    {
        (this.sheet, Part, this.root, this.element) = (sheet, part, root, element);
        Note();
    }

    public string Part { get; }

    void Note()
    {
        uid = SlicerMarkup.Uid(element);
        place = element.ElementsBeforeSelf().Count();
        Name = SlicerMarkup.Text(element, "name") ?? "";
    }

    /// <summary>The name the element had when it was looked at last.</summary>
    public string Name { get; private set; } = "";

    public XElement Element => Find() ?? throw new InvalidOperationException("The slicer was deleted.");

    /// <summary>The element as the part has it now; null where it is gone.</summary>
    public XElement? Find()
    {
        if (SlicerMarkup.Read(sheet.Workbook, Part, root) is not { } now)
            return null;
        if (element.Parent == now)
            return element;
        var all = now.Elements().Where(e => e.Name.LocalName == element.Name.LocalName).ToList();
        var found = uid != null ? all.Find(e => SlicerMarkup.Uid(e) == uid) : null;
        found ??= all.Find(e => string.Equals(SlicerMarkup.Text(e, "name"), Name, StringComparison.OrdinalIgnoreCase));
        found ??= uid == null && place < all.Count ? all[place] : null;
        if (found == null)
            return null;
        element = found;
        Note();
        return element;
    }

    /// <summary>Changes the element and writes its part.</summary>
    public void Change(Action<XElement> change)
    {
        var target = Element;
        change(target);
        Note();
        sheet.Workbook.Parts.Write(Part, target.Document!);
    }
}
