using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Pivot;

// The options of a pivot table beside its fields: where its filters stand, what of it is printed, what may be done with
// it in a window, and its texts (measured: tests/corpus/xlsx/questions/make, p8 and p12).
public sealed partial class PivotTable
{
    const string TableExtension = "{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}";

    // ----------------------------------------------------------------------------------------------------------
    // Layout

    /// <summary>
    /// How many filters stand below each other before a further column of them begins, or beside each other before a
    /// further row begins (<see cref="FiltersAcross"/>); 0 for all, 255 at most. A column of filters takes three columns
    /// of the sheet: names, what is shown, and an empty one.
    /// </summary>
    public int FiltersPerLine
    {
        get => Definition.PageWrap;
        set
        {
            if (value is < 0 or > 255)
                throw new ArgumentOutOfRangeException(nameof(value), value, "Up to 255 filters stand in a line, 0 for all of them.");
            Change(() => Root.SetAttributeValue("pageWrap", value == 0 ? null : PivotMarkup.Text(value)));
        }
    }

    /// <summary>Whether the filters stand beside each other, the next row of them below; else they stand below each other, the next column of them at the right.</summary>
    public bool FiltersAcross
    {
        get => Definition.PageOverThenDown;
        set => SetFlag("pageOverThenDown", value, false);
    }

    /// <summary>
    /// Whether the table is laid out as Excel 2003 did it: with room for fields that are still to come, and with the data
    /// field's name in a row of its own above the names of the rows.
    /// </summary>
    public bool ClassicLayout
    {
        get => Definition.GridDropZones;
        set => SetFlag("gridDropZones", value, false);
    }

    /// <summary>
    /// Whether several data fields that are all there is on the columns stand below a row of their own with the values'
    /// caption. With other fields on the columns that row is there in any case.
    /// </summary>
    public bool ShowValuesRow
    {
        get => !Definition.HideValuesRow;
        set => Change(() =>
        {
            // What a table an older Excel laid out last says of this counts for nothing and goes first.
            Modernize();
            SetExtension("hideValuesRow", value ? null : "1");
        });
    }

    /// <summary>
    /// Has the fields on the rows and columns repeat their items' labels beside each item inside them, or show each
    /// once: the fields the table has now and those that are placed later alike. One field alone: <see cref="PivotField.RepeatLabels"/>.
    /// </summary>
    public void RepeatLabels(bool repeat) => Change(() =>
    {
        Modernize();
        foreach (var field in Root.Element(Main + "pivotFields")!.Elements(Main + "pivotField"))
            PivotField.SetRepeated(field, repeat);
        SetExtension("fillDownLabelsDefault", repeat ? "1" : null);
    });

    /// <summary>Has the subtotals of all fields stand beside their items, above what lies inside them, or below it. One field alone: <see cref="PivotField.SubtotalsAtTop"/>.</summary>
    public void PlaceSubtotals(bool atTop) => Change(() =>
    {
        foreach (var field in Root.Element(Main + "pivotFields")!.Elements(Main + "pivotField"))
            field.SetAttributeValue("subtotalTop", atTop ? null : "0");
    });

    // ----------------------------------------------------------------------------------------------------------
    // Sorting and filtering

    /// <summary>
    /// Whether items sorted by themselves follow Excel's lists where they are in one (days of the week, months and those
    /// of the user), else their letters alone. A change counts from the next time items are sorted.
    /// </summary>
    public bool SortUsingCustomLists
    {
        get => PivotMarkup.Flag(Root, "customListSort", true);
        set => Note("customListSort", value, true);
    }

    /// <summary>
    /// Whether Excel's menus let a field have a filter of its labels and one of its values at a time. It says nothing of
    /// filters set by a program: these stand side by side in any case.
    /// </summary>
    public bool AllowMultipleFilters
    {
        get => PivotMarkup.Flag(Root, "multipleFieldFilters", true);
        set => Note("multipleFieldFilters", value, true);
    }

    /// <summary>Shows all items of all fields again: those hidden one by one, and those filters keep away.</summary>
    public void ClearFilters() => Change(() =>
    {
        foreach (var field in Definition.Fields)
        {
            foreach (var item in field.Items)
                item.Element!.SetAttributeValue("h", null);
            field.Element!.SetAttributeValue("measureFilter", null);
        }
        foreach (var page in Root.Element(Main + "pageFields")?.Elements(Main + "pageField") ?? [])
            page.SetAttributeValue("item", null);
        Root.Element(Main + "filters")?.Remove();
    });

    // ----------------------------------------------------------------------------------------------------------
    // Printing

    /// <summary>Whether the labels of outer items are printed again at the top of each page their inner ones go on on.</summary>
    public bool RepeatItemsOnPrintedPages
    {
        get => Definition.ItemPrintTitles;
        set => Note("itemPrintTitles", value, false);
    }

    /// <summary>
    /// Whether the table's headers and labels are printed on each page, as a sheet's print titles are, where the sheet has
    /// none of its own. As in Excel it is so from when on the table is laid out the next time, by refreshing its cache or a
    /// change, and until the workbook is closed: a workbook opened and printed repeats no headers.
    /// </summary>
    /// <exception cref="InvalidOperationException">Another pivot table of the sheet gives it its print titles.</exception>
    public bool PrintTitles
    {
        get => Definition.FieldPrintTitles;
        set
        {
            if (value && Sheet.PivotTables.Any(t => !ReferenceEquals(t, this) && t.PrintTitles))
                throw new InvalidOperationException("Another PivotTable report of the sheet sets its print titles.");
            Note("fieldPrintTitles", value, false);
        }
    }

    /// <summary>Whether the buttons that open and close items are printed.</summary>
    public bool PrintButtons
    {
        get => Definition.PrintDrill;
        set => Note("printDrill", value, false);
    }

    // ----------------------------------------------------------------------------------------------------------
    // Texts

    /// <summary>The title of the table's alternative text, for those who do not see it; null for none.</summary>
    public string? AltText
    {
        get => PivotMarkup.Decode((string?)ExtensionElement?.Attribute("altText"));
        set => SetText2010("altText", value);
    }

    /// <summary>The description of the table's alternative text; null for none.</summary>
    public string? AltTextSummary
    {
        get => PivotMarkup.Decode((string?)ExtensionElement?.Attribute("altTextSummary"));
        set => SetText2010("altTextSummary", value);
    }

    /// <summary>A text a program keeps with the table; null for none. Excel shows it nowhere.</summary>
    public string? Tag
    {
        get => PivotMarkup.Decode((string?)Root.Attribute("tag"));
        set => Note(() => Root.SetAttributeValue("tag", value == null ? null : PivotMarkup.Encode(value)));
    }

    /// <summary>The name of a style for the filters above the table, and of one for cells the table leaves; null for none. Files of old have them; Excel keeps the names and formats nothing by them (measured: make p8, "styles of old").</summary>
    public string? FilterStyle
    {
        get => PivotMarkup.Decode((string?)Root.Attribute("pageStyle"));
        set => Note(() => Root.SetAttributeValue("pageStyle", string.IsNullOrEmpty(value) ? null : PivotMarkup.Encode(value)));
    }

    /// <summary>The name of a style for cells the table leaves; see <see cref="FilterStyle"/>.</summary>
    public string? VacatedStyle
    {
        get => PivotMarkup.Decode((string?)Root.Attribute("vacatedStyle"));
        set => Note(() => Root.SetAttributeValue("vacatedStyle", string.IsNullOrEmpty(value) ? null : PivotMarkup.Encode(value)));
    }

    // ----------------------------------------------------------------------------------------------------------
    // What a window lets its user do; programs may do it in any case

    /// <summary>Whether a window tells the row, the column and the value of the cell the pointer rests on.</summary>
    public bool ShowTooltips
    {
        get => PivotMarkup.Flag(Root, "showDataTips", true);
        set => Note("showDataTips", value, true);
    }

    /// <summary>Whether the list of fields names them from A to Z, else in the order of the source.</summary>
    public bool SortFieldList
    {
        get => PivotMarkup.Flag(Root, "fieldListSortAscending", false);
        set => Note("fieldListSortAscending", value, false);
    }

    /// <summary>Whether the list of fields may be shown.</summary>
    public bool AllowFieldList
    {
        get => !PivotMarkup.Flag(Root, "disableFieldList", false);
        set => Note("disableFieldList", !value, false);
    }

    /// <summary>Whether the settings of a field may be opened.</summary>
    public bool AllowFieldSettings
    {
        get => PivotMarkup.Flag(Root, "enableFieldProperties", true);
        set => Note("enableFieldProperties", value, true);
    }

    /// <summary>Whether the assistant that makes pivot tables may be opened for this one.</summary>
    public bool AllowWizard
    {
        get => PivotMarkup.Flag(Root, "enableWizard", true);
        set => Note("enableWizard", value, true);
    }

    /// <summary>Whether values of the table may be typed over: what is typed stays until the table is laid out next.</summary>
    public bool AllowValueEditing
    {
        get => PivotMarkup.Flag(Root, "editData", false);
        set => Note("editData", value, false);
    }

    // ----------------------------------------------------------------------------------------------------------

    /// <summary>Changes what no cell of the table shows: written at once, without laying the table out anew.</summary>
    internal void Note(Action change)
    {
        if (Refusals.Protection(Sheet) is { } protection && (string?)protection.Attribute("pivotTables") is not ("0" or "false"))
            throw new InvalidOperationException(Refusals.Protected);
        change();
        Write();
        Workbook.Edited();
    }

    void Note(string name, bool value, bool fallback) => Note(() => Root.SetAttributeValue(name, value == fallback ? null : value ? "1" : "0"));

    /// <summary>What Excel 2010 and later say of the table beside its definition.</summary>
    XElement? ExtensionElement => Root.Element(Main + "extLst")?.Elements().Elements(PivotDefinition.X14 + "pivotTableDefinition").FirstOrDefault();

    void SetExtension(string name, string? value) => PivotMarkup.SetExtension(Root, TableExtension, "pivotTableDefinition", name, value, PivotMarkup.TableOrder);

    void SetText2010(string name, string? value)
    {
        var text = value == null ? null : PivotMarkup.Encode(value);
        // A table an older Excel laid out last knows no such texts: it is laid out by today's rules first.
        if (PivotMarkup.Int(Root, "updatedVersion") is >= 4)
            Note(() => SetExtension(name, text));
        else
            Change(() =>
            {
                Modernize();
                SetExtension(name, text);
            });
    }
}
