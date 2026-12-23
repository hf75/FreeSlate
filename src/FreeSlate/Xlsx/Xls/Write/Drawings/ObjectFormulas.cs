using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Xls;

// The formulas of objects and charts: the cell a text shows, the cells a control or a series takes, the macro of a click.
sealed partial class BookWriter
{
    ObjectTables? objectTables;
    TokenWriter? objectTokens;

    ObjectTables TablesFor(int sheet)
    {
        objectTables ??= new ObjectTables(book, links);
        objectTables.Current = sheet;
        return objectTables;
    }

    /// <summary>What an object refers to, as tokens; null for a text that cannot be read or that the format has no tokens for.</summary>
    /// <param name="text">The formula, without an equals sign.</param>
    /// <param name="sheet">The place of the object's sheet.</param>
    FormulaTokens? ObjectFormula(string? text, int sheet)
    {
        if (text is not { Length: > 0 } || FormulaParser.TryParse(text[0] == '=' ? text[1..] : text, 0, 0) is not { } formula)
            return null;
        objectTokens ??= new TokenWriter(TokenFormat.Xls, TablesFor(sheet));
        TablesFor(sheet);
        return objectTokens.Write(formula, 0, 0, TokenPlace.Object) && !objectTokens.Replaced ? new FormulaTokens(objectTokens.Tokens.ToArray(), objectTokens.Extra.ToArray()) : null;
    }

    /// <summary>
    /// The macro of an object: a name, or one of a workbook ([0]!Macro is one of this). A macro of a program is no name of
    /// the workbook; it is added to them without a formula, as Excel does.
    /// </summary>
    FormulaTokens? MacroFormula(string? macro, int sheet)
    {
        if (macro is not { Length: > 0 })
            return null;
        var output = new BiffWriter();
        var tables = TablesFor(sheet);
        var mark = macro.LastIndexOf('!');
        if (mark < 0)
            return new FormulaTokens(output.U8(0x23).U16(tables.Name(macro, true)).U16(0).ToArray(), []);
        var prefix = macro[..mark].Trim('\'');
        string? workbook = null;
        if (prefix.StartsWith('[') && prefix.IndexOf(']') is > 0 and var end)
            (workbook, prefix) = (prefix[1..end], prefix[(end + 1)..]);
        var (place, name) = tables.Name(new SheetPrefix(macro[..mark], workbook, prefix.Length > 0 ? prefix : null, null), macro[(mark + 1)..], true);
        return place < 0 ? null : new FormulaTokens(output.U8(0x39).U16(place).U16(name).U16(0).ToArray(), []);
    }

    /// <summary>The numbers formulas of objects have for sheets and names: those of all formulas of the file.</summary>
    sealed class ObjectTables(Workbook book, LinkTable links) : TokenTables
    {
        /// <summary>The place of the sheet the formula stands on.</summary>
        public int Current;

        public override int Sheet(Worksheet sheet) => book.IndexOf(sheet) is >= 0 and var place ? links.Sheets(place, place) : LostSheet;

        public override int OwnSheet => links.Sheets(Current, Current);

        public override int LostSheet => links.Sheets(-1, -1);

        int Find(string? name)
        {
            for (var i = 0; i < book.Sheets.Count; i++)
            {
                if (string.Equals(book.Sheets[i].Name, name, StringComparison.OrdinalIgnoreCase))
                    return i;
            }
            return -1;
        }

        public override int Sheets(SheetPrefix prefix)
        {
            if (prefix.Book is not (null or "0"))
                return links.Sheets(prefix.Book, prefix.First, prefix.Last);
            var first = Find(prefix.First);
            var last = prefix.Last == null ? first : Find(prefix.Last);
            return first < 0 || last < 0 ? -1 : links.Sheets(Math.Min(first, last), Math.Max(first, last));
        }

        public override int Name(string name, bool called) =>
            name.StartsWith("_xlfn.", StringComparison.OrdinalIgnoreCase) || name.StartsWith("_xlpm.", StringComparison.OrdinalIgnoreCase) ? links.Future(name) : links.Name(name, Current);

        public override (int Sheets, int Name) Name(SheetPrefix prefix, string name, bool called)
        {
            if (prefix.Book is not (null or "0"))
                return links.ExternalName(prefix.Book, prefix.First, name);
            var sheet = prefix.First == null ? -1 : Find(prefix.First);
            return (links.OwnBook, links.Name(name, sheet));
        }

        public override (int Sheets, int Name) AddIn(string function) => links.AddIn(function);

        public override Table? Table(string? name, int row, int column) => name != null ? book.Tables[name] : null;

        public override uint Number(Table table) => table.Number;

        public override bool Several(Node part, int row, int column) => false;

        public override bool MakesFunction(string name) => false;
    }
}
