using System.Xml.Linq;
using FreeSlate.Xlsx;

namespace FreeSlate;

// What CELL and INFO ask of the workbook: where its file lies, which sheet is in front, how it is calculated.
public sealed partial class Workbook
{
    string? fileName;

    /// <summary>
    /// The path of the file the workbook lies in, as the host names it ("C:\Reports\Sales.xlsx"): CELL("filename") and
    /// INFO("directory") tell it, and CELL("address") names the workbook by it for a cell of another sheet. The engine
    /// does not take it from <see cref="Open(string, string?)"/> or <see cref="Save(string)"/>, a workbook being the
    /// bytes of its file wherever they lie. Where it is null, a workbook made by <see cref="Create(string[])"/> is one
    /// that was never saved (CELL("filename") is an empty text, as in Excel), and one that was opened keeps what its file
    /// says of these formulas.
    /// </summary>
    public string? FileName
    {
        get => fileName;
        set
        {
            fileName = value;
            Edited();
        }
    }

    /// <summary>Whether the workbook was made by <see cref="Create(string[])"/>: it was read from no file.</summary>
    internal bool New;

    /// <summary>The name the workbook has in references from other workbooks: its file's name, else that of a new one ("Book1").</summary>
    internal string? BookName(Culture culture) => fileName != null ? fileName[(Separator(fileName) + 1)..] : New ? culture.Info.NewBook + "1" : null;

    /// <summary>The folder of the workbook's file with the separator at its end, as Excel writes it ("C:\Reports\"); null where its file is not known.</summary>
    internal string? Folder => fileName == null ? null : fileName[..(Separator(fileName) + 1)];

    static int Separator(string path) => path.LastIndexOfAny(['\\', '/']);

    /// <summary>The sheet in front, which the workbook's window shows; a hidden one is shown (see the constructor).</summary>
    internal Worksheet Front
    {
        get
        {
            var root = markup.Root!;
            var main = root.Name.Namespace;
            var front = root.Element(main + "bookViews")?.Element(main + "workbookView")?.Attribute("activeTab")?.Value is { } tab
                        && int.TryParse(tab, out var index) ? index : 0;
            return (uint)front < (uint)sheets.Count ? sheets[front] : sheets[0];
        }
        set
        {
            var index = sheets.IndexOf(value);
            if (index < 0)
                throw new ArgumentException("The sheet is not one of the workbook's.", nameof(value));
            var root = markup.Root!;
            var main = root.Name.Namespace;
            var views = root.Element(main + "bookViews");
            if (views == null)
            {
                // The views stand before the list of sheets.
                views = new XElement(main + "bookViews");
                if (root.Element(main + "sheets") is { } list)
                    list.AddBeforeSelf(views);
                else
                    root.Add(views);
            }
            var view = views.Element(main + "workbookView");
            if (view == null)
                views.Add(view = new XElement(main + "workbookView"));
            view.SetAttributeValue("activeTab", index == 0 ? null : index.ToString(System.Globalization.CultureInfo.InvariantCulture));
            Edited();
        }
    }

    /// <summary>
    /// Whether formulas that lead back to themselves are calculated over and over, as Excel's option for iterative
    /// calculation does (File, Options, Formulas): at most <see cref="MaxIterations"/> times, until no value changes by
    /// <see cref="MaxChange"/> or more. Off, they and the formulas that read them hold 0, as in Excel. Kept in the file.
    /// </summary>
    public bool Iterate
    {
        get => CalculationSetting("iterate") is "1" or "true";
        set => SetCalculationSetting("iterate", value ? "1" : null);
    }

    /// <summary>The most times formulas that lead back to themselves are calculated in one calculation (1 to 32,767; Excel's 100 at first).</summary>
    public int MaxIterations
    {
        get => int.TryParse(CalculationSetting("iterateCount"), System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out var count) && count >= 1 ? count : 100;
        set
        {
            ArgumentOutOfRangeException.ThrowIfLessThan(value, 1);
            ArgumentOutOfRangeException.ThrowIfGreaterThan(value, 32767);
            SetCalculationSetting("iterateCount", value == 100 ? null : value.ToString(System.Globalization.CultureInfo.InvariantCulture));
        }
    }

    /// <summary>The change of every value below which iterating ends (Excel's 0.001 at first).</summary>
    public double MaxChange
    {
        get => double.TryParse(CalculationSetting("iterateDelta"), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var change) && change >= 0 ? change : 0.001;
        set
        {
            ArgumentOutOfRangeException.ThrowIfNegative(value);
            if (!double.IsFinite(value))
                throw new ArgumentOutOfRangeException(nameof(value));
            SetCalculationSetting("iterateDelta", value == 0.001 ? null : value.ToString("R", System.Globalization.CultureInfo.InvariantCulture));
        }
    }

    string? CalculationSetting(string name)
    {
        var root = markup.Root!;
        return (string?)root.Element(root.Name.Namespace + "calcPr")?.Attribute(name);
    }

    void SetCalculationSetting(string name, string? value)
    {
        var root = markup.Root!;
        var main = root.Name.Namespace;
        var element = root.Element(main + "calcPr");
        if (element == null)
        {
            if (value == null)
                return;
            element = new XElement(main + "calcPr");
            // The schema's place: behind the names and what stands before them, before everything after.
            var before = root.Element(main + "definedNames") ?? root.Element(main + "externalReferences") ?? root.Element(main + "functionGroups")
                         ?? root.Element(main + "sheets");
            if (before != null)
                before.AddAfterSelf(element);
            else
                root.AddFirst(element);
        }
        if ((string?)element.Attribute(name) == value)
            return;
        element.SetAttributeValue(name, value);
        Edited();
        Calculator.Stale = true;
    }

    /// <summary>Whether Excel calculates the workbook only when asked to (calcMode="manual").</summary>
    internal bool CalculatedWhenAsked
    {
        get
        {
            var root = markup.Root!;
            return (string?)root.Element(root.Name.Namespace + "calcPr")?.Attribute("calcMode") == "manual";
        }
    }
}
