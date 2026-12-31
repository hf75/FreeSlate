using System.Xml.Linq;

namespace FreeSlate.Xlsx.Pivot;

// What a field says beside its place and its items: how it is printed and named, and what a window lets be done with it.
public sealed partial class PivotField
{
    /// <summary>
    /// The number format the labels of the field's items show their numbers and dates in, "0.0", and with them that of the
    /// grand totals where the field is the first on its axis; null for the general one. That of values is their data
    /// field's (<see cref="PivotDataField.NumberFormat"/>).
    /// </summary>
    public string? NumberFormat
    {
        get => Definition?.NumberFormatId is { } id and not 0 ? Table.Workbook.Styles.Code(id) : null;
        set
        {
            var id = value == null ? 0 : Table.Workbook.Styles.EnsureNumberFormat(Formats.NumberFormat.Taken(value));
            Change(e => e.SetAttributeValue("numFmtId", id == 0 ? null : PivotMarkup.Text(id)));
        }
    }

    const string FieldExtension = "{2946ED86-A175-432a-8AC1-64E0C546D7DE}";

    /// <summary>Has a field of a definition repeat its items' labels, or show each once.</summary>
    internal static void SetRepeated(XElement field, bool repeat) =>
        PivotMarkup.SetExtension(field, FieldExtension, "pivotField", "fillDownLabels", repeat ? "1" : null, PivotMarkup.FieldOrder);

    /// <summary>Whether a page ends behind each item of the field on the rows when the sheet is printed.</summary>
    public bool PageBreaks
    {
        get => Definition?.InsertPageBreak ?? false;
        set => Note("insertPageBreak", value, false);
    }

    /// <summary>
    /// The caption of the field's automatic subtotals in place of Excel's ("East Total"), each "?" in it standing for the
    /// item: "All of ?"; null for Excel's own. Subtotals of functions the field was given keep theirs.
    /// </summary>
    public string? SubtotalCaption
    {
        get => Definition?.SubtotalCaption;
        set => Change(e => e.SetAttributeValue("subtotalCaption", string.IsNullOrEmpty(value) ? null : PivotMarkup.Encode(value)));
    }

    /// <summary>Whether the field's heading has a button that sorts and filters its items.</summary>
    public bool ShowFilterButton
    {
        get => Definition?.ShowDropDown ?? true;
        set => SetFlag("showDropDowns", value, true);
    }

    /// <summary>Whether a window lets the field be dragged onto the rows; a program may place it there in any case.</summary>
    public bool DragToRows
    {
        get => Flag("dragToRow");
        set => Note("dragToRow", value, true);
    }

    /// <summary>Whether a window lets the field be dragged onto the columns.</summary>
    public bool DragToColumns
    {
        get => Flag("dragToCol");
        set => Note("dragToCol", value, true);
    }

    /// <summary>Whether a window lets the field be dragged to the filters above the table.</summary>
    public bool DragToFilters
    {
        get => Flag("dragToPage");
        set => Note("dragToPage", value, true);
    }

    /// <summary>Whether a window lets the field be dragged to the values.</summary>
    public bool DragToValues
    {
        get => Flag("dragToData");
        set => Note("dragToData", value, true);
    }

    /// <summary>Whether a window lets the field be dragged off the table.</summary>
    public bool DragOff
    {
        get => Flag("dragOff");
        set => Note("dragOff", value, true);
    }

    /// <summary>Takes the field's filter of labels or dates away; one of its values stays, and so does what was hidden one by one.</summary>
    public void ClearLabelFilters() => Change(_ => Table.RemoveFilters(Index, t => !FilterDefinition.IsOfValues(t)));

    /// <summary>Takes the field's filter of values away; one of its labels stays, and so does what was hidden one by one.</summary>
    public void ClearValueFilters() => Change(_ => Table.RemoveFilters(Index, FilterDefinition.IsOfValues));

    /// <summary>Shows the items again that were hidden one by one, and all in a filter above the table; filters of labels and values stay.</summary>
    public void ShowHiddenItems() => Change(_ =>
    {
        if (Meaning is { } of)
        {
            Table.Choose(of.Entry, of.Level, [], except: false);
            return;
        }
        foreach (var item in Definition!.Items)
            item.Element!.SetAttributeValue("h", null);
        Table.PageElement(Index)?.SetAttributeValue("item", null);
    });

    bool Flag(string name) => IsValues || PivotMarkup.Flag(Table.FieldElement(Index), name, true);

    /// <summary>Changes what no cell of the table shows: written at once, without laying the table out anew.</summary>
    void Note(string name, bool value, bool fallback)
    {
        if (IsValues)
            throw new InvalidOperationException("The values field has no settings of its own.");
        Table.Note(() => Table.FieldElement(Index).SetAttributeValue(name, value == fallback ? null : value ? "1" : "0"));
    }
}

public sealed partial class PivotItem
{
    /// <summary>How many records of the pivot cache have the item, whether the table shows them or not.</summary>
    public int RecordCount => PivotLayout.Count(Field.Table, Field.Index, Place);
}
