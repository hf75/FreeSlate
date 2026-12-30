using System.Xml.Linq;

namespace FreeSlate.Xlsx.Ods;

/// <summary>A table of an OpenDocument spreadsheet as it was read: its columns, its rows with their cells, and what the table says besides.</summary>
sealed class OdsSheet(string name)
{
    /// <summary>The sheet's name in the workbook: the table's, unless a workbook does not take it.</summary>
    public string Name { get; set; } = name;

    /// <summary>The table's name in the file.</summary>
    public string Source { get; } = name;

    /// <summary>Its place among all tables of the file.</summary>
    public int Table { get; init; }

    /// <summary>Whether merged ranges of it share cells.</summary>
    public bool Crossed { get; set; }

    public string? StyleName { get; init; }
    public bool Protected { get; init; }

    /// <summary>What the file says of the protection's password; null for one without.</summary>
    public OdsKey? Key { get; init; }

    /// <summary>What the protection still allows: to select cells where the file does not say.</summary>
    public SheetAllowances Allowed { get; set; } = SheetAllowances.Usual;
    public bool Hidden { get; set; }
    public bool RightToLeft { get; set; }
    public string? TabColor { get; set; }
    public List<OdsColumn> Columns { get; } = [];
    public List<OdsRow> Rows { get; } = [];

    /// <summary>Whether rows follow what they hold though the sheet sets a height for all its rows.</summary>
    public bool Follows { get; set; }
    public XElement? ConditionalFormats { get; set; }
    public XElement? Sparklines { get; set; }
    public XElement? Shapes { get; set; }

    /// <summary>The ranges that print (table:print-ranges), as the file lists them.</summary>
    public string? PrintRanges { get; init; }

    /// <summary>Whether the table prints where it names no ranges (table:print).</summary>
    public bool Prints { get; init; } = true;

    /// <summary>How wide the file says its columns are, run by run, in points.</summary>
    public List<Printing.SaidRun> Widths { get; } = [];

    /// <summary>The cells whose formula gives an empty cell: the file says 0 of them and an empty text.</summary>
    public HashSet<(int Row, int Column)> Nothing { get; } = [];

    /// <summary>The cells that arrows lead to or a circle is around, with what the file says of them.</summary>
    public List<(int Row, int Column, XElement Marks)> Traced { get; } = [];

    /// <summary>The tables behind this one that hold other values for some of its cells.</summary>
    public List<(XElement Told, OdsSheet Values)> Scenarios { get; } = [];

    /// <summary>The rows and columns that print on every page (table:table-header-rows, table:table-header-columns): the first and the last.</summary>
    public (int First, int Last)? HeaderRows { get; set; }
    public (int First, int Last)? HeaderColumns { get; set; }
}

/// <summary>Columns of a table: the first of them, how many, their style (the width), the default style of their cells, whether they show, their outline level.</summary>
sealed record OdsColumn(int First, int Count, string? Style, string? DefaultCellStyle, string Visibility, int Level);

/// <summary>A row of a table, repeated Count times, with its cells.</summary>
sealed class OdsRow(int first, int count, string? style, string? defaultCellStyle, string visibility, int level)
{
    public int First { get; } = first;
    public int Count { get; } = count;
    public string? Style { get; } = style;
    public string? DefaultCellStyle { get; } = defaultCellStyle;
    public string Visibility { get; } = visibility;
    public int Level { get; } = level;
    public List<OdsCell> Cells { get; } = [];
}

/// <summary>A cell of a row, repeated Count times: its value with its type, its formula, its text, what spans from it.</summary>
sealed class OdsCell(int first, int count)
{
    public int First { get; } = first;
    public int Count { get; } = count;
    public bool Covered { get; init; }
    public string? Style { get; init; }
    public string? ValueType { get; init; }
    public string? ExtType { get; init; }
    public string? Value { get; init; }
    public string? DateValue { get; init; }
    public string? TimeValue { get; init; }
    public string? BooleanValue { get; init; }
    public string? StringValue { get; init; }
    public string? Formula { get; init; }
    public string? Validation { get; init; }
    public int ColumnsSpanned { get; init; } = 1;
    public int RowsSpanned { get; init; } = 1;
    public bool Matrix { get; init; }
    public int MatrixColumns { get; init; } = 1;
    public int MatrixRows { get; init; } = 1;
    public List<OdsParagraph>? Paragraphs { get; set; }
    public XElement? Annotation { get; set; }
    public List<XElement>? Shapes { get; set; }

    /// <summary>Whether the cell holds something beyond its style: a value, a text, a formula, a note, what spans from it.</summary>
    public bool HasContent => ValueType != null || Formula != null || Paragraphs is { Count: > 0 } || Annotation != null || ColumnsSpanned > 1 || RowsSpanned > 1;
}

/// <summary>A paragraph of a cell's text: its runs with their text styles, and the links in it: where they lead and what they say when pointed at.</summary>
sealed class OdsParagraph
{
    public List<(string Text, string? Style)> Runs { get; } = [];
    public List<(string Target, string? Tip)> Links { get; } = [];

    /// <summary>Whether all of the text is a link: only then the cell is one (measured: "URL: http://libreoffice.org" with a link in it is none).</summary>
    public bool Linked { get; set; }
    public string Text => string.Concat(Runs.Select(r => r.Text));
}

/// <summary>A defined name: a named range or expression of the document or of one table, its formula as the file writes it, and whether it is kept from the lists of names.</summary>
sealed record OdsName(string Name, OdsSheet? Sheet, string Formula, bool Hidden, CellRef Base);
