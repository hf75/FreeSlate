using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate;

// The custom views of the workbook (Xlsx/CustomViews.cs), as far as its part tells of them.
public sealed partial class Workbook
{
    /// <summary>What a view keeps of the window, with what is so without a word.</summary>
    static readonly (string Name, string Usual)[] WindowLooks =
        [("showHorizontalScroll", "1"), ("showVerticalScroll", "1"), ("showSheetTabs", "1"), ("tabRatio", "600")];

    CustomViews? customViews;

    /// <summary>
    /// The custom views (View, Custom Views): what the sheets looked like, kept under a name and shown again, with
    /// their print settings, their hidden rows and columns and their filters where that is wanted.
    /// </summary>
    public CustomViews CustomViews => customViews ??= new CustomViews(this);

    /// <summary>The list of the views in the workbook's part; made where it is to be changed.</summary>
    internal XElement? CustomViewList(bool changing)
    {
        var root = markup.Root!;
        var main = root.Name.Namespace;
        var list = root.Element(main + "customWorkbookViews");
        if (!changing)
            return list;
        partChanged = true;
        if (list != null)
            return list;
        // CT_Workbook's order: behind what the workbook is calculated by and the size of an embedded one.
        list = new XElement(main + "customWorkbookViews");
        string[] before = ["fileVersion", "fileSharing", "workbookPr", "workbookProtection", "bookViews", "sheets", "functionGroups", "externalReferences", "definedNames", "calcPr", "oleSize"];
        if (root.Elements().LastOrDefault(e => before.Contains(e.Name.LocalName)) is { } last)
            last.AddAfterSelf(list);
        else
            root.AddFirst(list);
        return list;
    }

    /// <summary>The number the workbook's part gives a sheet, by which a view names the one in front.</summary>
    static int? IdOf(XElement? entry) => int.TryParse((string?)entry?.Attribute("sheetId"), NumberStyles.None, CultureInfo.InvariantCulture, out var id) ? id : null;

    /// <summary>Keeps the window in a view: its place and size, in pixels here, its bars and tabs, and the sheet in front.</summary>
    internal void KeepWindow(XElement view)
    {
        SheetsChanging();
        WriteSheets();
        var window = WindowElement;
        int Pixels(string name, int usual) => (int)((SheetSections.Number(window, name) ?? usual) / 15);
        foreach (var (name, usual) in WindowLooks)
        {
            var said = (string?)window?.Attribute(name) switch { "true" => "1", "false" => "0", var other => other };
            if (said != null && said != usual)
                view.SetAttributeValue(name, said);
        }
        view.SetAttributeValue("xWindow", Pixels("xWindow", 0));
        view.SetAttributeValue("yWindow", Pixels("yWindow", 0));
        view.SetAttributeValue("windowWidth", Pixels("windowWidth", 21600));
        view.SetAttributeValue("windowHeight", Pixels("windowHeight", 11295));
        view.SetAttributeValue("activeSheetId", IdOf(sheetEntries?.GetValueOrDefault(ActiveSheet)) ?? 1);
    }

    /// <summary>Gives the window the bars and tabs a view has kept, and brings its sheet to the front; the size stays (measured). A sheet that is gone or hidden leaves the one in front there.</summary>
    internal void ShowWindow(XElement view)
    {
        SheetsChanging();
        WriteSheets();
        var id = IdOfFront(view);
        var window = EnsureWindow();
        foreach (var (name, usual) in WindowLooks)
            window.SetAttributeValue(name, (string?)view.Attribute(name) is { } value && value != usual ? value : null);
        if (sheets.Find(s => IdOf(sheetEntries?.GetValueOrDefault(s)) == id) is { Visibility: SheetVisibility.Visible } front)
            ToFront(front);
        if (SheetSections.Number(window, "firstSheet") > sheets.IndexOf(ActiveSheet))
            window.SetAttributeValue("firstSheet", null);

        static int? IdOfFront(XElement view) => int.TryParse((string?)view.Attribute("activeSheetId"), NumberStyles.None, CultureInfo.InvariantCulture, out var id) ? id : null;
    }
}
