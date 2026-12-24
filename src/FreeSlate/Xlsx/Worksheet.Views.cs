using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx;

// How the other windows of the workbook show the sheet: each window has a view of its own on every sheet.
public sealed partial class Worksheet
{
    static bool Of(XElement view, int window) => view.Name.LocalName == "sheetView" && (int)(SheetSections.Number(view, "workbookViewId") ?? 0) == window;

    /// <summary>How one of the workbook's windows (<see cref="FreeSlate.Workbook.Windows"/>) shows the sheet; the first, 0, shows it as <see cref="View"/> says.</summary>
    public SheetView ViewIn(int window)
    {
        if ((uint)window >= (uint)Workbook.Windows.Count)
            throw new ArgumentOutOfRangeException(nameof(window), window, "The workbook has no such window.");
        return window == 0 ? View : ReadView(ViewsElement?.Elements().FirstOrDefault(e => Of(e, window)));
    }

    /// <summary>Shows the sheet otherwise in one of the workbook's windows, as <see cref="View"/> does in the first.</summary>
    public void SetView(int window, SheetView view)
    {
        ArgumentNullException.ThrowIfNull(view);
        CheckView(view);
        var had = ViewIn(window);
        if (window == 0)
            View = view;
        else if (view != had)
            ChangeViews(views => WriteView(views.Elements().First(e => Of(e, window)), view, had));
    }

    XElement? ViewsElement => Kind != SheetKind.Chart ? SheetSections.Find(this, "sheetViews")
        : Part != null && Workbook.Package.Exists(Part) ? Workbook.Package.ReadXml(Part).Root!.Elements().FirstOrDefault(e => e.Name.LocalName == "sheetViews") : null;

    /// <summary>Gives the sheet the view a new window has of it: from right to left where the first one shows it so, else as of a new sheet (measured with zoom, gridlines, headings, mode and frozen panes).</summary>
    internal void AddView(int window, bool selected) => ChangeViews(views =>
    {
        var turned = SheetSections.Flag(views.Elements().FirstOrDefault(e => Of(e, 0)), "rightToLeft", false);
        var name = views.Name.Namespace + "sheetView";
        if (!views.Elements(name).Any())
            views.Add(new XElement(name, new XAttribute("workbookViewId", "0")));
        views.Elements(name).Last().AddAfterSelf(new XElement(name, turned ? new XAttribute("rightToLeft", "1") : null, selected ? new XAttribute("tabSelected", "1") : null, new XAttribute("workbookViewId", window.ToString(CultureInfo.InvariantCulture))));
    });

    /// <summary>Takes away what a window showed of the sheet; the windows behind it are numbered anew.</summary>
    internal void RemoveView(int window) => ChangeViews(views =>
    {
        foreach (var view in views.Elements().Where(e => e.Name.LocalName == "sheetView").ToList())
        {
            var number = (int)(SheetSections.Number(view, "workbookViewId") ?? 0);
            if (number == window)
                view.Remove();
            else if (number > window)
                view.SetAttributeValue("workbookViewId", (number - 1).ToString(CultureInfo.InvariantCulture));
        }
    });

    void ChangeViews(Action<XElement> change)
    {
        if (Kind == SheetKind.Chart)
            ChangeChartViews(change);
        else if (HasGrid)
            SheetSections.Change(this, "sheetViews", change);
    }
}
