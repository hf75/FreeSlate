using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

// The names of cells, asked for by the cells (measured: questions vbaexcel1/23).
sealed partial class RangeObject
{
    static void DescribeNames(VbaTypeBuilder<RangeObject> t)
    {
        t.Get("Name", o => o.OwnName ?? throw ExcelErrors.Failed());
        t.Let("Name", async (o, _, value) => await o.GiveName(value));
        t.Method("ListNames", async (o, _) => await o.ListNames());
    }

    /// <summary>
    /// The name that stands for these cells and no others, in the order they were given (that of E1,G1 is none of G1,E1): the first by the alphabet where there are several, also one that does not show. A name that
    /// moves with the cell (=Sheet1!H1) or calculates its cells is none of them.
    /// </summary>
    NameObject? OwnName
    {
        get
        {
            var wanted = Reference;
            return Excel.NamesOf(Book).FirstOrDefault(n => string.Equals(n.Formula, wanted, StringComparison.OrdinalIgnoreCase)) is { } name ? new NameObject(name) : null;
        }
    }

    /// <summary>What a name for these cells stands for: "=Sheet1!$E$1,Sheet1!$G$1".</summary>
    string Reference => "=" + string.Join(",", Areas.Select(area => Culture.EnUS.SheetName(Sheet.Name) + "!" + area.Address()));

    /// <summary>Gives the cells a name, beside those they have: one of the workbook, or with a sheet before it ("Data!Total") of that. One that stood for others stands for these.</summary>
    async ValueTask GiveName(VbaValue value)
    {
        var text = value.ToText();
        var (at, name) = NamesObject.Split(Book, text);
        // A sheet there is not.
        if (at == null && text.Contains('!', StringComparison.Ordinal))
            throw ExcelErrors.Failed();
        NameObject.Give(Book, NameObject.Written(name), this, false, false, at);
        await Excel.Affected(Book);
    }

    /// <summary>Writes the names that show into the cells from the first on, and beside each what it stands for, as a text.</summary>
    async ValueTask ListNames()
    {
        // Those of the sheet by their names alone: of the names of other sheets it cannot say which they are (not measured).
        var names = Excel.NamesOf(Book).Where(n => !n.Hidden && !n.IsBuiltIn && (n.Sheet == null || n.Sheet == Sheet)).ToList();
        if (names.Count == 0)
            return;
        var (row, column) = (Area.Row, Area.Column);
        if (row + names.Count > Grid.Rows || column + 2 > Grid.Columns)
            throw ExcelErrors.Failed();
        var place = new RangeRef(row, column, row + names.Count - 1, column + 1);
        for (var i = 0; i < names.Count; i++)
        {
            Sheet[row + i, column] = names[i].Name;
            Sheet[row + i, column + 1] = NameObject.RefersTo(names[i]);
        }
        await Excel.Placed(Sheet, place);
    }
}
