using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx;

// How the other windows of the workbook show the sheet: each window has a view of its own on every sheet.
public sealed partial class Worksheet
{
    static bool Of(XElement view, int window) => view.Name.LocalName == "sheetView" && (int)(SheetSections.Number(view, "workbookViewId") ?? 0) == window;

    /// <summary>How one of the workbook's windows (<see cref="FreeSlate.Workbook.Windows"/>) shows the sheet; the first, 0, shows it as <see cref="View"/> says. What is selected in the others, and their panes, a <see cref="SheetWindow"/> of theirs tells and changes.</summary>
    public SheetView ViewIn(int window)
    {
        CheckWindow(window);
        return ReadView(ViewElementIn(window));
    }

    /// <summary>Changes how one of the workbook's windows shows the sheet, as <see cref="View"/> does for the first: <c>sheet.ChangeView(1, sheet.ViewIn(1) with { Zoom = 80 })</c>.</summary>
    public void ChangeView(int window, SheetView view)
    {
        ArgumentNullException.ThrowIfNull(view);
        CheckWindow(window);
        CheckView(view);
        var had = ReadView(ViewElementIn(window));
        if (view == had)
            return;
        ChangeView(element => WriteView(element, view, had), window: window);
        // The sheet's properties say of the outline's buttons too whether they show (measured).
        if (window == 0 && view.OutlineSymbols != had.OutlineSymbols)
            SetOutline("showOutlineSymbols", view.OutlineSymbols);
    }

    internal void CheckWindow(int window)
    {
        if (window != 0 && (uint)window >= (uint)Workbook.Windows.Count)
            throw new ArgumentOutOfRangeException(nameof(window), window, "The workbook has no such window.");
    }

    /// <summary>The view of a window among a sheet's, made where the sheet has none; the views stand in the order of the windows.</summary>
    static XElement ViewAmong(XElement views, int window)
    {
        var name = views.Name.Namespace + "sheetView";
        if (views.Elements(name).FirstOrDefault(e => window == 0 || Of(e, window)) is { } view)
            return view;
        // The first window goes by the first view: a sheet that says nothing of it says so before it says something of another.
        if (window > 0 && !views.Elements(name).Any())
            views.Add(new XElement(name, new XAttribute("workbookViewId", "0")));
        view = new XElement(name, new XAttribute("workbookViewId", window.ToString(CultureInfo.InvariantCulture)));
        if (views.Elements(name).LastOrDefault(e => SheetSections.Number(e, "workbookViewId") is not { } number || number < window) is { } before)
            before.AddAfterSelf(view);
        else
            views.AddFirst(view);
        return view;
    }

    XElement? ViewsElement => Kind != SheetKind.Chart ? SheetSections.Find(this, "sheetViews")
        : Part != null && Workbook.Package.Exists(Part) ? Workbook.Package.ReadXml(Part).Root!.Elements().FirstOrDefault(e => e.Name.LocalName == "sheetViews") : null;

    /// <summary>Gives the sheet the view a new window has of it: from right to left where the first one shows it so, else as of a new sheet (measured with zoom, gridlines, headings, mode and frozen panes).</summary>
    internal void AddView(int window, bool selected) => ChangeViews(views =>
    {
        if (views.Elements().Any(e => window > 0 && Of(e, window)))
            return;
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

    /// <summary>Leaves the sheet the views of so many windows and gives it those it lacks: a sheet that comes back knows the windows there were when it went.</summary>
    internal void FitViews(int windows)
    {
        ChangeViews(views => views.Elements().Where(e => e.Name.LocalName == "sheetView" && SheetSections.Number(e, "workbookViewId") >= windows).ToList().ForEach(e => e.Remove()));
        for (var window = 1; window < windows; window++)
            AddView(window, false);
    }

    void ChangeViews(Action<XElement> change)
    {
        if (Kind == SheetKind.Chart)
            ChangeChartViews(change);
        else if (HasGrid)
            SheetSections.Change(this, "sheetViews", change);
    }
}
