using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate;

/// <summary>What of the objects on its sheets (pictures, shapes, charts) a workbook shows.</summary>
public enum ObjectDisplay
{
    /// <summary>The objects as they are.</summary>
    All,

    /// <summary>Boxes in the place of pictures and charts, as old versions of Excel drew them. The engine draws the objects.</summary>
    Placeholders,

    /// <summary>No object, neither in the window nor on paper.</summary>
    None,
}

/// <summary>What a program that opens a workbook does about its links to other workbooks.</summary>
public enum LinkUpdate
{
    /// <summary>What the user has chosen for every workbook: Excel asks, or updates without asking.</summary>
    AsUserSet,

    /// <summary>It leaves the values the workbook keeps and asks nothing.</summary>
    Never,

    /// <summary>It takes the values anew and asks nothing.</summary>
    Always,
}

// What a workbook says about itself beside its sheets: the attributes of workbookPr and what Excel keeps near it. Each
// was set in Excel 16 and read in the file it saved; what Excel takes for granted leaves nothing there.
public sealed partial class Workbook
{
    /// <summary>The elements of a workbook part in the schema's order.</summary>
    static readonly string[] WorkbookOrder =
    [
        "fileVersion", "fileSharing", "workbookPr", "AlternateContent", "revisionPtr", "absPath", "workbookProtection", "bookViews", "sheets", "functionGroups", "externalReferences", "definedNames", "calcPr",
        "oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr", "smartTagTypes", "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst",
    ];

    XElement? Settings
    {
        get
        {
            var root = markup.Root!;
            return root.Element(root.Name.Namespace + "workbookPr");
        }
    }

    bool Setting(string name, bool usual) => SheetSections.Flag(Settings, name, usual);

    void SetSetting(string name, bool value, bool usual) => SetSetting(name, value == usual ? null : value ? "1" : "0");

    void SetSetting(string name, string? value)
    {
        if ((string?)Settings?.Attribute(name) == value)
            return;
        SheetSections.Child(markup.Root!, "workbookPr", WorkbookOrder).SetAttributeValue(name, value);
        partChanged = true;
        Touched();
    }

    /// <summary>
    /// Whether the workbook counts its days from 1 January 1904 (workbooks of Excel for the Mac of old) and not from 1900.
    /// Changing it leaves the numbers in the cells, as Excel does: every date is another day then, 1,462 days later in a
    /// workbook that counts from 1904.
    /// </summary>
    public bool Date1904
    {
        get => date1904;
        set
        {
            if (date1904 == value)
                return;
            SetSetting("date1904", value, false);
            date1904 = value;
            // Texts are read as other numbers, functions of dates give other ones.
            foreach (var sheet in sheets.Where(s => s.IsLoaded))
                sheet.ValuesChanged();
            Calculator.Stale = true;
            Edited();
        }
    }

    bool date1904;

    /// <summary>
    /// The version of Excel's ways of calculating the workbook is calculated by, 1 or 2 (Excel's option "Compatibility
    /// version"). Excel changes how some functions work only for workbooks that say they want it, so that old workbooks
    /// calculate as they always did: in version 2 the text functions LEN, MID, FIND, SEARCH and REPLACE count a character
    /// beyond the basic plane, an emoji, as the one character it is, in version 1 as the two units it is written with
    /// (LEFT and RIGHT count it as one in both). Workbooks without the setting are of version 1; new ones are made with
    /// the newest the engine knows. A change calculates all formulas anew the next time.
    /// </summary>
    public int CompatibilityVersion
    {
        get => compatibility;
        set
        {
            if (value is not (1 or 2))
                throw new ArgumentOutOfRangeException(nameof(value));
            if (value == compatibility)
                return;
            // Version 1 is said by saying nothing.
            var root = markup.Root!;
            var main = root.Name.Namespace;
            var extensions = SheetSections.Child(root, "extLst", WorkbookOrder);
            extensions.Elements(main + "ext").Where(e => string.Equals((string?)e.Attribute("uri"), CompatibilityExtension, StringComparison.OrdinalIgnoreCase)).Remove();
            if (value > 1)
            {
                extensions.Add(new XElement(main + "ext", new XAttribute("uri", CompatibilityExtension), new XAttribute(XNamespace.Xmlns + "xlwcv", Versions.NamespaceName),
                    new XElement(Versions + "version", new XAttribute("warnBelowVersion", value), new XAttribute("setVersion", value))));
            }
            if (!extensions.HasElements)
                extensions.Remove();
            compatibility = value;
            partChanged = true;
            Touched();
            Calculator.Stale = true;
            Edited();
        }
    }

    int compatibility = 1;

    static readonly XNamespace Versions = "http://schemas.microsoft.com/office/spreadsheetml/2024/workbookCompatibilityVersion";

    /// <summary>The extension of the workbook part that holds <see cref="CompatibilityVersion"/>.</summary>
    internal const string CompatibilityExtension = "{D14903EA-33C4-47F7-8F05-3474C54BE107}";

    /// <summary>Whether all functions count a character written with two units as one.</summary>
    internal bool CountsPairs => compatibility >= 2;

    /// <summary>What of the objects on the sheets is shown and printed (Excel's option "For objects, show").</summary>
    public ObjectDisplay ObjectDisplay
    {
        get => (string?)Settings?.Attribute("showObjects") switch
        {
            "placeholders" => ObjectDisplay.Placeholders,
            "none" => ObjectDisplay.None,
            _ => ObjectDisplay.All,
        };
        set => SetSetting("showObjects", value switch
        {
            ObjectDisplay.All => null,
            ObjectDisplay.Placeholders => "placeholders",
            ObjectDisplay.None => "none",
            _ => throw new ArgumentOutOfRangeException(nameof(value)),
        });
    }

    /// <summary>What a program that opens the workbook does about its links to other workbooks (the engine itself opens no other file, see <see cref="UpdateLink"/>).</summary>
    public LinkUpdate LinkUpdate
    {
        get => (string?)Settings?.Attribute("updateLinks") switch
        {
            "never" => LinkUpdate.Never,
            "always" => LinkUpdate.Always,
            _ => LinkUpdate.AsUserSet,
        };
        set => SetSetting("updateLinks", value switch
        {
            LinkUpdate.AsUserSet => null,
            LinkUpdate.Never => "never",
            LinkUpdate.Always => "always",
            _ => throw new ArgumentOutOfRangeException(nameof(value)),
        });
    }

    /// <summary>
    /// Whether the file keeps the values of other workbooks that formulas read. Where it does not, those formulas keep
    /// their last results until they are calculated with the other workbook closed: they give #REF! then.
    /// </summary>
    public bool SaveLinkValues
    {
        get => Setting("saveExternalLinkValues", true);
        set => SetSetting("saveExternalLinkValues", value, true);
    }

    /// <summary>Whether Excel keeps the file as it was before as "Backup of …" whenever it saves the workbook.</summary>
    public bool KeepsBackup
    {
        get => Setting("backupFile", false);
        set => SetSetting("backupFile", value, false);
    }

    /// <summary>Whether tables have a border around them while the active cell is outside.</summary>
    public bool InactiveTableBorders
    {
        get => Setting("showBorderUnselectedTables", true);
        set => SetSetting("showBorderUnselectedTables", value, true);
    }

    /// <summary>Whether the list of fields comes up beside a pivot table that is selected.</summary>
    public bool PivotFieldList
    {
        get => !Setting("hidePivotFieldList", false);
        set => SetSetting("hidePivotFieldList", !value, false);
    }

    /// <summary>Whether the pane that filters pivot charts is shown beside them.</summary>
    public bool PivotChartFilter
    {
        get => Setting("showPivotChartFilter", false);
        set => SetSetting("showPivotChartFilter", value, false);
    }

    /// <summary>Whether Excel looks for what older versions cannot show whenever it saves the workbook.</summary>
    public bool ChecksCompatibility
    {
        get => Setting("checkCompatibility", false);
        set => SetSetting("checkCompatibility", value, false);
    }

    /// <summary>The version of Excel whose theme new workbooks of its kind begin with (202300 is the Office theme of 2023), which tells the theme of a workbook without a part for it; null where the file says none.</summary>
    public int? DefaultThemeVersion =>
        int.TryParse((string?)Settings?.Attribute("defaultThemeVersion"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var version) ? version : null;

    /// <summary>Whether Excel saves what it needs to bring the workbook back after a crash every few minutes.</summary>
    public bool AutoRecovers
    {
        get
        {
            var root = markup.Root!;
            return SheetSections.Flag(root.Element(root.Name.Namespace + "fileRecoveryPr"), "autoRecover", true);
        }
        set
        {
            if (AutoRecovers == value)
                return;
            var element = SheetSections.Child(markup.Root!, "fileRecoveryPr", WorkbookOrder);
            SheetSections.Flag(element, "autoRecover", value, true);
            if (!element.HasAttributes)
                element.Remove();
            partChanged = true;
            Touched();
        }
    }

    /// <summary>The extension of the workbook part that says how charts follow their cells.</summary>
    const string TrackingExtension = "{140A7094-0E35-4892-8432-C4D2E57EDEB5}";

    /// <summary>
    /// Whether what charts say of single points (a color, a label) follows the points' cells when those are sorted or
    /// moved, and not the points' places in the row. New workbooks do; files of versions before Excel 2013 do not.
    /// </summary>
    public bool ChartsTrackCells
    {
        get => SheetSections.Flag(Tracking, "chartTrackingRefBase", false);
        set
        {
            if (ChartsTrackCells == value)
                return;
            var root = markup.Root!;
            var main = root.Name.Namespace;
            if (!value)
            {
                var extension = Tracking!.Parent!;
                extension.Remove();
                if (root.Element(main + "extLst") is { HasElements: false } empty)
                    empty.Remove();
            }
            else
            {
                XNamespace x15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";
                if (Tracking is { } there)
                    there.SetAttributeValue("chartTrackingRefBase", "1");
                else
                    SheetSections.Child(root, "extLst", WorkbookOrder).AddFirst(new XElement(main + "ext", new XAttribute("uri", TrackingExtension), new XAttribute(XNamespace.Xmlns + "x15", x15.NamespaceName),
                        new XElement(x15 + "workbookPr", new XAttribute("chartTrackingRefBase", "1"))));
            }
            partChanged = true;
            Touched();
        }
    }

    XElement? Tracking
    {
        get
        {
            var root = markup.Root!;
            return root.Element(root.Name.Namespace + "extLst")?.Elements().FirstOrDefault(e => string.Equals((string?)e.Attribute("uri"), TrackingExtension, StringComparison.OrdinalIgnoreCase))
                ?.Elements().FirstOrDefault(e => e.Name.LocalName == "workbookPr");
        }
    }
}
