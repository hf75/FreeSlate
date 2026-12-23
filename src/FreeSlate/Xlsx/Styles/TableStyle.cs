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
/// among <see cref="Stylesheet.TableStyles"/> and are made by <see cref="Workbook.AddTableStyle"/>.
/// </summary>
public sealed class TableStyle
{
    internal TableStyle(string name) => Name = name;

    /// <summary>The workbook's formats the style is one of; null for one of Excel's own and for one that was deleted.</summary>
    internal Stylesheet? Owner { get; set; }

    /// <summary>Whether the style says otherwise than the file.</summary>
    internal bool Changed { get; set; }

    /// <summary>The parts that say otherwise than the file, by their formats as they are to be written; a part without one has no format any more.</summary>
    internal Dictionary<TableStylePart, XElement?> Edited { get; private set; } = [];

    public string Name { get; }

    /// <summary>One of Excel's own styles; the workbook does not hold it.</summary>
    public bool Builtin { get; internal init; }

    /// <summary>
    /// Whether the style is offered for tables, and for pivot tables: what a gallery shows. Either can have any style by its name,
    /// as in Excel.
    /// </summary>
    /// <exception cref="InvalidOperationException">The style is one of Excel's own, or was deleted.</exception>
    public bool ForTables
    {
        get => forTables;
        set
        {
            if (value == forTables)
                return;
            Editable.KeepTableStyles();
            (forTables, Changed) = (value, true);
        }
    }

    /// <inheritdoc cref="ForTables"/>
    public bool ForPivotTables
    {
        get => forPivotTables;
        set
        {
            if (value == forPivotTables)
                return;
            Editable.KeepTableStyles();
            (forPivotTables, Changed) = (value, true);
        }
    }

    bool forTables = true, forPivotTables = true;

    internal static readonly int PartCount = Enum.GetValues<TableStylePart>().Length;

    DifferentialFormat?[] formats = new DifferentialFormat?[PartCount];
    int[] sizes = new int[PartCount];

    /// <summary>What the style makes of a part; null where it says nothing about it.</summary>
    public DifferentialFormat? this[TableStylePart part]
    {
        get => formats[(int)part];
        internal set => formats[(int)part] = value;
    }

    /// <summary>How many rows or columns a stripe has, 1 where the style does not say.</summary>
    public int StripeSize(TableStylePart stripe) => Math.Max(1, sizes[(int)stripe]);

    /// <summary>Sets how many rows or columns a stripe has, from 1 to 9.</summary>
    /// <exception cref="ArgumentException">The part is no stripe.</exception>
    /// <exception cref="InvalidOperationException">The style is one of Excel's own, or was deleted.</exception>
    public void SetStripeSize(TableStylePart stripe, int size)
    {
        if (stripe is < TableStylePart.FirstRowStripe or > TableStylePart.SecondColumnStripe)
            throw new ArgumentException("Only the stripes of rows and columns have a size.", nameof(stripe));
        ArgumentOutOfRangeException.ThrowIfLessThan(size, 1);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(size, 9);
        if (size == StripeSize(stripe))
            return;
        Editable.KeepTableStyles();
        (sizes[(int)stripe], Changed) = (size, true);
    }

    /// <summary>
    /// Changes how a part looks: what the change leaves out stays as it was. With null the part has no format of its own any
    /// more. Tables and pivot tables with the style are drawn in it at once.
    /// </summary>
    /// <param name="part">The part.</param>
    /// <param name="look">
    /// Bold, italic, underline, strike and color of the font, the fill, and the lines around the part and between its cells (<see cref="CellBorder.Horizontal"/>,
    /// <see cref="CellBorder.Vertical"/>); null for none of them.
    /// </param>
    /// <exception cref="ArgumentException">The change names something table styles do not set: a font's face or size, a number format, an alignment, a protection.</exception>
    /// <exception cref="InvalidOperationException">The style is one of Excel's own, which stay as they are (a copy of it can be changed), or was deleted.</exception>
    public void Format(TableStylePart part, FormatChange? look)
    {
        if (!Enum.IsDefined(part))
            throw new ArgumentOutOfRangeException(nameof(part), part, "A table style has no such part.");
        if (look != null && ((look.Parts & ~(FormatParts.Font | FormatParts.Fill | FormatParts.Border)) != 0 || look.FontName != null || look.FontSize != null || look.FontScheme != null || look.VerticalAlign != null))
            throw new ArgumentException("A table style sets the color of a font and whether it is bold, italic, underlined or struck out, fills and lines, and nothing else.", nameof(look));
        look?.Check();
        Editable.Format(this, part, look);
    }

    Stylesheet Editable => Builtin ? throw new InvalidOperationException($"{Name} is one of Excel's own styles, which cannot be changed.")
        : Owner ?? throw new InvalidOperationException($"The style {Name} is no longer part of the workbook.");

    /// <summary>All the style says at a moment, to go back to.</summary>
    internal (bool, bool, DifferentialFormat?[], int[], Dictionary<TableStylePart, XElement?>, bool) State
    {
        get => (forTables, forPivotTables, [.. formats], [.. sizes], new(Edited), Changed);
        set => (forTables, forPivotTables, formats, sizes, Edited, Changed) = (value.Item1, value.Item2, [.. value.Item3], [.. value.Item4], new(value.Item5), value.Item6);
    }

    /// <summary>The style as it is made or read, before it is one of the workbook's.</summary>
    internal TableStyle Offered(bool tables, bool pivotTables)
    {
        (forTables, forPivotTables) = (tables, pivotTables);
        return this;
    }

    internal void ReadStripeSize(TableStylePart stripe, int size) => sizes[(int)stripe] = Math.Clamp(size, 1, 9);

    /// <summary>The styles new tables and new pivot tables have where a workbook says nothing else.</summary>
    internal const string Usual = "TableStyleMedium2", UsualPivot = "PivotStyleLight16";

    /// <summary>The names of Excel's own styles, those for tables first.</summary>
    public static IReadOnlyList<string> Names => BuiltinTableStyles.Names;

    public override string ToString() => Name;

    /// <summary>The name files have for a part: that of the part here with a small letter first.</summary>
    internal static string NameOf(TableStylePart part) => partNames[(int)part];

    static readonly string[] partNames =
    [
        "wholeTable", "headerRow", "totalRow", "firstColumn", "lastColumn", "firstRowStripe", "secondRowStripe", "firstColumnStripe", "secondColumnStripe", "firstHeaderCell", "lastHeaderCell",
        "firstTotalCell", "lastTotalCell", "firstSubtotalColumn", "secondSubtotalColumn", "thirdSubtotalColumn", "firstSubtotalRow", "secondSubtotalRow", "thirdSubtotalRow", "blankRow",
        "firstColumnSubheading", "secondColumnSubheading", "thirdColumnSubheading", "firstRowSubheading", "secondRowSubheading", "thirdRowSubheading", "pageFieldLabels", "pageFieldValues",
    ];

    /// <summary>The part a file names; null for one that is none of a table's (a slicer's).</summary>
    internal static TableStylePart? PartOf(string? type) => Array.IndexOf(partNames, type) is >= 0 and var at ? (TableStylePart)at : null;

    /// <summary>Reads a style of the workbook, its formats by their places among the workbook's differential formats.</summary>
    internal static TableStyle Read(XElement element, IReadOnlyList<DifferentialFormat> formats)
    {
        var style = new TableStyle((string?)element.Attribute("name") ?? "").Offered((string?)element.Attribute("table") is not ("0" or "false"), (string?)element.Attribute("pivot") is not ("0" or "false"));
        foreach (var part in element.Elements().Where(e => e.Name.LocalName == "tableStyleElement"))
        {
            if (PartOf((string?)part.Attribute("type")) is not { } kind)
                continue;
            if (int.TryParse((string?)part.Attribute("dxfId"), out var format) && (uint)format < (uint)formats.Count)
                style[kind] = formats[format];
            if (int.TryParse((string?)part.Attribute("size"), out var size))
                style.ReadStripeSize(kind, size);
        }
        return style;
    }
}
