using System.Xml.Linq;

namespace FreeSlate.Xlsx.Ods;

/// <summary>A table of an OpenDocument spreadsheet as it was read: its columns, its rows with their cells, and what the table says besides.</summary>
sealed class OdsSheet(string name)
{
    public string Name { get; } = name;
    public string? StyleName { get; init; }
    public bool Protected { get; init; }
    public bool Hidden { get; set; }
    public bool RightToLeft { get; set; }
    public string? TabColor { get; set; }
    public List<OdsColumn> Columns { get; } = [];
    public List<OdsRow> Rows { get; } = [];
    public XElement? ConditionalFormats { get; set; }
    public XElement? Shapes { get; set; }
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
    public bool HasContent => ValueType != null || Formula != null || Paragraphs is { Count: > 0 } || Annotation != null || ColumnsSpanned > 1 || RowsSpanned > 1
                              || Validation != null || Shapes != null;
}

/// <summary>A paragraph of a cell's text: its runs with their text styles, and the targets of the links in it.</summary>
sealed class OdsParagraph
{
    public List<(string Text, string? Style)> Runs { get; } = [];
    public List<string> Links { get; } = [];
    public string Text => string.Concat(Runs.Select(r => r.Text));
}

/// <summary>A defined name: a named range or expression of the document or of one table.</summary>
sealed record OdsName(string Name, OdsSheet? Sheet, string Formula);
