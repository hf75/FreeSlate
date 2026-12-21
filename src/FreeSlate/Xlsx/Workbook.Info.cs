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
