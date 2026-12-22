using System.Xml.Linq;

namespace FreeSlate.Xlsx.Styles;

/// <summary>The parts of a table and of a pivot table a table style can give a format.</summary>
public enum TableStylePart : byte
{
    WholeTable,
    HeaderRow,
    /// <summary>A table's totals; the grand totals at the bottom of a pivot table.</summary>
    TotalRow,
    /// <summary>A table's first column; the labels at the left of a pivot table.</summary>
    FirstColumn,
    /// <summary>A table's last column; the grand totals at the right of a pivot table.</summary>
    LastColumn,
    /// <summary>The rows of data in turns: so many of the first stripe (<see cref="TableStyle.StripeSize"/>), so many of the second.</summary>
    FirstRowStripe,
    SecondRowStripe,
    FirstColumnStripe,
    SecondColumnStripe,
    /// <summary>The first cell of a table's headers; the corner above a pivot table's labels.</summary>
    FirstHeaderCell,
    LastHeaderCell,
    FirstTotalCell,
    LastTotalCell,
    /// <summary>The columns of a pivot table that sum up the items of its outermost field, of the next one, of the third.</summary>
    FirstSubtotalColumn,
    SecondSubtotalColumn,
    ThirdSubtotalColumn,
    FirstSubtotalRow,
    SecondSubtotalRow,
    ThirdSubtotalRow,
    BlankRow,
    /// <summary>The labels of the outermost field on a pivot table's columns, of the next one, of the third.</summary>
    FirstColumnSubheading,
    SecondColumnSubheading,
    ThirdColumnSubheading,
    FirstRowSubheading,
    SecondRowSubheading,
    ThirdRowSubheading,
    /// <summary>The names of a pivot table's filters, and what they show.</summary>
    PageFieldLabels,
    PageFieldValues,
}

/// <summary>
/// A table style: what it makes of the parts of a table or a pivot table, a differential format for each. The cells'
/// own formats lie over it. Excel's own styles (<see cref="Names"/>) are known by their names, the workbook's own stand
/// among <see cref="Stylesheet.TableStyles"/>.
/// </summary>
public sealed class TableStyle
{
    internal TableStyle(string name) => Name = name;

    public string Name { get; }

    /// <summary>One of Excel's own styles; the workbook does not hold it.</summary>
    public bool Builtin { get; internal init; }

    /// <summary>Whether the style is offered for tables, and for pivot tables.</summary>
    public bool ForTables { get; internal init; } = true;
    public bool ForPivotTables { get; internal init; } = true;

    internal static readonly int PartCount = Enum.GetValues<TableStylePart>().Length;

    readonly DifferentialFormat?[] formats = new DifferentialFormat?[PartCount];
    readonly int[] sizes = new int[PartCount];

    /// <summary>What the style makes of a part; null where it says nothing about it.</summary>
    public DifferentialFormat? this[TableStylePart part]
    {
        get => formats[(int)part];
        internal set => formats[(int)part] = value;
    }

    /// <summary>How many rows or columns a stripe has, 1 where the style does not say.</summary>
    public int StripeSize(TableStylePart stripe) => Math.Max(1, sizes[(int)stripe]);

    internal void SetStripeSize(TableStylePart stripe, int size) => sizes[(int)stripe] = Math.Clamp(size, 1, 9);

    /// <summary>The names of Excel's own styles, those for tables first.</summary>
    public static IReadOnlyList<string> Names => BuiltinTableStyles.Names;

    public override string ToString() => Name;

    /// <summary>The part a file names; null for one that is none of a table's (a slicer's).</summary>
    static TableStylePart? PartOf(string? type) => type switch
    {
        "wholeTable" => TableStylePart.WholeTable,
        "headerRow" => TableStylePart.HeaderRow,
        "totalRow" => TableStylePart.TotalRow,
        "firstColumn" => TableStylePart.FirstColumn,
        "lastColumn" => TableStylePart.LastColumn,
        "firstRowStripe" => TableStylePart.FirstRowStripe,
        "secondRowStripe" => TableStylePart.SecondRowStripe,
        "firstColumnStripe" => TableStylePart.FirstColumnStripe,
        "secondColumnStripe" => TableStylePart.SecondColumnStripe,
        "firstHeaderCell" => TableStylePart.FirstHeaderCell,
        "lastHeaderCell" => TableStylePart.LastHeaderCell,
        "firstTotalCell" => TableStylePart.FirstTotalCell,
        "lastTotalCell" => TableStylePart.LastTotalCell,
        "firstSubtotalColumn" => TableStylePart.FirstSubtotalColumn,
        "secondSubtotalColumn" => TableStylePart.SecondSubtotalColumn,
        "thirdSubtotalColumn" => TableStylePart.ThirdSubtotalColumn,
        "firstSubtotalRow" => TableStylePart.FirstSubtotalRow,
        "secondSubtotalRow" => TableStylePart.SecondSubtotalRow,
        "thirdSubtotalRow" => TableStylePart.ThirdSubtotalRow,
        "blankRow" => TableStylePart.BlankRow,
        "firstColumnSubheading" => TableStylePart.FirstColumnSubheading,
        "secondColumnSubheading" => TableStylePart.SecondColumnSubheading,
        "thirdColumnSubheading" => TableStylePart.ThirdColumnSubheading,
        "firstRowSubheading" => TableStylePart.FirstRowSubheading,
        "secondRowSubheading" => TableStylePart.SecondRowSubheading,
        "thirdRowSubheading" => TableStylePart.ThirdRowSubheading,
        "pageFieldLabels" => TableStylePart.PageFieldLabels,
        "pageFieldValues" => TableStylePart.PageFieldValues,
        _ => null,
    };

    /// <summary>Reads a style of the workbook, its formats by their places among the workbook's differential formats.</summary>
    internal static TableStyle Read(XElement element, IReadOnlyList<DifferentialFormat> formats)
    {
        var style = new TableStyle((string?)element.Attribute("name") ?? "")
        {
            ForTables = (string?)element.Attribute("table") is not ("0" or "false"),
            ForPivotTables = (string?)element.Attribute("pivot") is not ("0" or "false"),
        };
        foreach (var part in element.Elements().Where(e => e.Name.LocalName == "tableStyleElement"))
        {
            if (PartOf((string?)part.Attribute("type")) is not { } kind)
                continue;
            if (int.TryParse((string?)part.Attribute("dxfId"), out var format) && (uint)format < (uint)formats.Count)
                style[kind] = formats[format];
            if (int.TryParse((string?)part.Attribute("size"), out var size))
                style.SetStripeSize(kind, size);
        }
        return style;
    }
}
