using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Odf;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Ods;
using FreeSlate.Xlsx.Sorting;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Databases;

/// <summary>How a database shows its tables (db:table-representations) as the sheets show them: columns' widths and number formats, those that are hidden, the order of the rows, and filters.</summary>
sealed class DatabaseLooks
{
    static readonly XNamespace Db = OdfNs.Database;

    /// <summary>The widest a column of a sheet may be, in centimeters.</summary>
    const double Widest = 40;

    readonly OdfDatabase database;
    readonly OdsStyles styles = new() { ByOthers = true };

    public DatabaseLooks(OdfDatabase database)
    {
        this.database = database;
        if (database.Content?.Root is { } root)
            styles.Read(root, content: true);
    }

    static string? Said(XElement? shown, string statement) => (string?)shown?.Element(Db + statement)?.Attribute(Db + "command") is { } command && !string.IsNullOrWhiteSpace(command) ? command : null;

    /// <summary>Whether a filter is said to hold: the attribute stands with the table, or with the filter itself.</summary>
    static bool Filters(XElement? shown) => (string?)shown?.Attribute(Db + "apply-filter") == "true" || (string?)shown?.Element(Db + "filter-statement")?.Attribute(Db + "apply-command") == "true";

    /// <summary>Puts the rows of a table into the order it is shown in.</summary>
    public void Arrange(DatabaseTable table)
    {
        if (Said(OdfDatabase.Shown(database.Body, table.Name), "order-statement") is not { } order || table.Rows.Count < 2)
            return;
        try
        {
            var dialect = database.IsFirebird ? OdfDialect.Firebird : database.IsCollated ? OdfDialect.Hsql : OdfDialect.HsqlPlain;
            table.Rows = [.. OdfStatement.Arranged(new DatabaseRows(table.Fields, table.Rows), null, order, new OdfAsking((_, _) => null, dialect, _ => null, Culture.Get(CultureInfo.InvariantCulture.Name))).Rows.Cast<object?[]>()];
        }
        catch (FormatException)
        {
            // An order nobody can read is none.
        }
    }

    /// <summary>Shows a table on its sheet as the database does.</summary>
    public void Show(DatabaseTable table)
    {
        if (table.Listed is not { } listed || OdfDatabase.Shown(database.Body, table.Name) is not { } shown)
            return;
        var sheet = listed.Sheet;
        var (first, last) = listed.DataRows;
        foreach (var column in shown.Elements(Db + "columns").Elements(Db + "column"))
        {
            var place = table.Fields.FindIndex(f => f.Name == (string?)column.Attribute(Db + "name"));
            if (place < 0 || place >= Grid.Columns)
                continue;
            var style = (string?)column.Attribute(Db + "style-name");
            if (OdfUnits.Points(styles.Find(style, "table-column")?.Get("column", "style:column-width")) is > 0 and var width)
                sheet.SetColumnCentimeters(place, place, Math.Min(Widest, width / 72 * 2.54));
            var cells = styles.Find((string?)column.Attribute(Db + "default-cell-style-name"), "table-cell");
            var change = new FormatChange
            {
                NumberFormat = styles.DataStyle(styles.Find(style, "table-column")?.DataStyle ?? cells?.DataStyle) is { } format
                    && OdsNumberFormats.Code(styles, format) is var code && NumberFormat.TryParse(code, out _) ? code : null,
                // LibreOffice writes "start" for every column, whatever it is: it is meant where it is said to be.
                Horizontal = cells?.Get("paragraph", "fo:text-align") switch
                {
                    "end" or "right" => HorizontalAlignment.Right, "center" => HorizontalAlignment.Center, "start" or "left" when cells.Get("cell", "style:text-align-source") == "fix" => HorizontalAlignment.Left, _ => null,
                },
            };
            if (change.NumberFormat != null || change.Horizontal != null)
                sheet.Format(new RangeRef(first, place, last, place), change);
            if ((string?)column.Attribute(Db + "visible") == "false")
                sheet.HideColumns(place, place);
        }
        if (Said(shown, "order-statement") is { } order && OdfStatement.Keys(order) is { Count: > 0 } keys && keys.ConvertAll(k => (Place: Placed(table, k.Column), k.Descending)) is var places && places.TrueForAll(p => p.Place >= 0) && last > first)
            SortMarkup.Write(listed, listed.DataRange, [.. places.Select(p => new SortField(p.Place, p.Descending))], false);
        if (Filters(shown) && Said(shown, "filter-statement") is { } filter && OdfStatement.Tests(filter) is { } tests && tests.TrueForAll(t => Placed(table, t.Column) >= 0))
        {
            var filters = tests.ConvertAll(t => (Place: Placed(table, t.Column), Filter: Filter(t, sheet, Placed(table, t.Column), first, last)));
            if (filters.TrueForAll(f => f.Filter != null))
                filters.ForEach(f => listed.AutoFilter(f.Place + 1, f.Filter));
        }
    }

    static int Placed(DatabaseTable table, string column) => table.Fields.FindIndex(f => f.Name == column) is >= 0 and var exact ? exact : table.Fields.FindIndex(f => f.Name.Equals(column, StringComparison.OrdinalIgnoreCase));

    /// <summary>The filter of a column that keeps what tests ask for; null where no filter says that.</summary>
    static ColumnFilter? Filter(OdfColumnTest test, Worksheet sheet, int column, int first, int last)
    {
        static string Criteria(string sign, object? value)
        {
            static string Plain(string text) => text.Replace("~", "~~", StringComparison.Ordinal).Replace("*", "~*", StringComparison.Ordinal).Replace("?", "~?", StringComparison.Ordinal);
            var said = value switch
            {
                null => "", string text when sign.EndsWith("LIKE", StringComparison.Ordinal) => Plain(text).Replace('%', '*').Replace('_', '?'), string text => sign is "=" or "<>" ? Plain(text) : text,
                bool logical => logical ? "TRUE" : "FALSE", decimal number => number.ToString(CultureInfo.InvariantCulture), double real => real.ToString("R", CultureInfo.InvariantCulture),
                DateTime or TimeSpan => ((IFormattable)Queries.SourceCells.Of(value).Number).ToString("R", CultureInfo.InvariantCulture), _ => "",
            };
            return sign switch { "LIKE" => "=", "NOT LIKE" => "<>", _ => sign } + said;
        }
        if (test.Tests.Count <= 2)
            return ColumnFilter.Matching(Criteria(test.Tests[0].Sign, test.Tests[0].Value), test.Tests.Count > 1 ? Criteria(test.Tests[1].Sign, test.Tests[1].Value) : null, test.Any);
        if (!test.Any || test.Tests.Any(t => t.Sign != "="))
            return null;
        // Several values are kept by what the cells that hold them show.
        var (values, blanks) = (new HashSet<string>(StringComparer.OrdinalIgnoreCase), false);
        foreach (var (_, value) in test.Tests)
        {
            if (value == null)
            {
                blanks = true;
                continue;
            }
            var wanted = value is DateTime or TimeSpan or decimal or double or bool ? Queries.SourceCells.Of(value) : CellValue.From(value.ToString()!);
            for (var row = first; row <= last; row++)
            {
                if (sheet[row, column] == wanted)
                {
                    values.Add(sheet.Text(row, column));
                    break;
                }
            }
        }
        return ColumnFilter.Equal(values, blanks);
    }
}
