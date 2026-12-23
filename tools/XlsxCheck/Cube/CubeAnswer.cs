using System.Globalization;
using System.Text;
using FreeSlate.Xlsx.Model;
using XlsxCheck.Dax;

namespace XlsxCheck.Cube;

/// <summary>
/// An answer about a cube on one line: a value with a letter for its kind (d a number, w a whole one, $ an amount of money, t a date; ~ for
/// nothing), or a table: {columns} cell; cell | cell; cell.
/// </summary>
static class CubeAnswer
{
    public static string Table(IReadOnlyList<string> columns, IReadOnlyList<string[]> rows, int count)
    {
        var text = new StringBuilder("{").AppendJoin(", ", columns).Append('}');
        if (count > rows.Count)
            text.Append(CultureInfo.InvariantCulture, $" ({count} rows)");
        for (var r = 0; r < rows.Count; r++)
            text.Append(r == 0 ? " " : " | ").AppendJoin("; ", rows[r]);
        return text.ToString();
    }

    public static string Value(ModelValue value) => value.IsBlank ? "~" : value.Type switch
    {
        ModelType.Text => DaxAnswer.Text(value.Text),
        ModelType.WholeNumber => "w" + value.Whole.ToString(CultureInfo.InvariantCulture),
        ModelType.Currency => "$" + (value.Whole / 10000m).ToString("0.####", CultureInfo.InvariantCulture),
        ModelType.DecimalNumber => "d" + DaxAnswer.Number(value.Number),
        ModelType.Date => "t" + DaxAnswer.Date(DaxBook.Origin.AddTicks((long)Math.Round(value.Number * 86400000) * 10000)),
        ModelType.TrueFalse => value.Logical ? "TRUE" : "FALSE",
        _ => "#" + Convert.ToHexString(value.Bytes),
    };
}
