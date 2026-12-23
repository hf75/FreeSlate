using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Queries;

/// <summary>What fills a plain range of a sheet: the rows of a table from outside, the lines of a text file, the cells of a page.</summary>
abstract class RangeSource
{
    public abstract int Columns { get; }

    /// <summary>How many rows it has, the names of the columns not counted.</summary>
    public abstract int Rows { get; }

    /// <summary>The columns' names, which stand above the rows; null for a text file and a page, which have none beside their rows.</summary>
    public virtual IReadOnlyList<SourceColumn>? Names => null;

    /// <summary>In how many rows an error stands in place of a value.</summary>
    public virtual int Errors => 0;

    /// <summary>Whether it brings formats of its own, which take the place of those the cells had.</summary>
    public virtual bool Formatted => false;

    /// <summary>Writes the first rows into cells that are empty.</summary>
    /// <param name="row">The first row of the sheet, and the first column.</param>
    public abstract void Write(Worksheet sheet, int row, int column, int rows);

    /// <summary>Writes one of its columns alone, where others lie between them.</summary>
    public virtual void WriteColumn(Worksheet sheet, int source, int row, int column, int rows) => throw new NotSupportedException();

    /// <summary>Makes the columns of the range as wide as what it holds needs, and what stands right below it.</summary>
    public virtual void Fit(Worksheet sheet, RangeRef range) => sheet.FitFilled(TableEditor.Fitted(range));

    /// <summary>Whether rows a user gave a height are as high as what they hold again where columns are made as wide; those of a page keep it (both measured).</summary>
    public virtual bool FitsRows => true;

    /// <summary>What is left to do once the columns are as wide as they stay.</summary>
    public virtual void Finish(Worksheet sheet)
    {
    }
}

/// <summary>The rows of a table from outside for a plain range.</summary>
sealed class RowSource(SourceCells cells) : RangeSource
{
    public override int Columns => cells.Columns.Count;

    public override int Rows => cells.Rows.Count;

    public override IReadOnlyList<SourceColumn> Names => cells.Columns;

    public override int Errors => cells.Errors;

    public override void Write(Worksheet sheet, int row, int column, int rows)
    {
        for (var r = 0; r < rows; r++)
        {
            var line = cells.Rows[r];
            for (var c = 0; c < line.Length; c++)
            {
                if (!line[c].IsEmpty)
                    sheet.PutValue(row + r, column + c, line[c]);
            }
        }
    }

    public override void WriteColumn(Worksheet sheet, int source, int row, int column, int rows)
    {
        for (var r = 0; r < rows; r++)
        {
            if (!cells.Rows[r][source].IsEmpty)
                sheet.PutValue(row + r, column, cells.Rows[r][source]);
        }
    }
}
