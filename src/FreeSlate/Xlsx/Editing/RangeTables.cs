using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Editing;

/// <summary>
/// Tables whose cells a range edit reaches without taking them whole, as Excel 16 keeps them (measured):
/// <list type="bullet">
/// <item>A table stays where it is when cells of it are moved out or written over; a block that reaches into two
/// tables, or more, cannot be moved (M5:N11 where M1:N6 and M10:N15 are tables).</item>
/// <item>A header cell emptied (moved away, cleared of its contents) names its column anew, Column1 as Excel names
/// columns in English (Spalte1 in German), with the smallest number no other column of the table has; a header cell
/// given a value names its column by it, as text (1 for a column whose header is copied over by 1). Formulas name the
/// columns by their new names (SUM(Calc[Base]) is SUM(Calc[Spalte1]) once U10, Base, is cleared).</item>
/// <item>A calculated column all of whose cells of data are emptied is one no longer: its formula leaves the table
/// (V11:V14 of Calc, U10:W14, moved away or cleared of their contents); one that keeps some keeps it.</item>
/// <item>A table copied or moved whole names a formula its cells of data all read alike in as its calculated column
/// (Upper's =M2*2 … =M6*2 give R2*2 in its copy at R1).</item>
/// <item>A table copied or moved whole onto cells of another is no table there: its cells are cells of the other,
/// which reaches down over them where they reach below it (Lower, M10:N15, is M10:N17 once Upper, M1:N6, is copied
/// to M12); a table moved so is gone, references to it #REF!.</item>
/// </list>
/// </summary>
static class RangeTables
{
    const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    /// <summary>The tables of a sheet a range takes some cells of, and not all.</summary>
    public static List<Table> Partly(Worksheet sheet, RangeRef range) =>
        sheet.Workbook.Tables.Where(t => ReferenceEquals(t.Sheet, sheet) && t.Range.Intersects(range) && !range.Contains(t.Range)).ToList();

    /// <summary>Whether a block cannot be moved for the tables it reaches into: into two or more, one of them not whole.</summary>
    public static bool Refused(Worksheet sheet, RangeRef block) =>
        Partly(sheet, block).Count > 0 && sheet.Workbook.Tables.Count(t => ReferenceEquals(t.Sheet, sheet) && t.Range.Intersects(block)) > 1;

    /// <summary>
    /// Settles the tables an edit reached into after its cells changed: names of columns whose header cells were
    /// emptied or written, calculated columns emptied; formulas follow the new names. Tables in skip are left alone.
    /// </summary>
    public static void Settle(Workbook book, (Worksheet Sheet, RangeRef Range)? emptied, (Worksheet Sheet, RangeRef Range)? written, ICollection<string> skip)
    {
        var renames = new Dictionary<Table, Dictionary<string, string>>();
        var changed = false;
        foreach (var table in book.Tables.ToList())
        {
            if (skip.Contains(table.Name) || table.Part == null)
                continue;
            var empty = emptied is { } e && ReferenceEquals(e.Sheet, table.Sheet) && e.Range.Intersects(table.Range) ? e.Range : (RangeRef?)null;
            var write = written is { } w && ReferenceEquals(w.Sheet, table.Sheet) && w.Range.Intersects(table.Range) ? w.Range : (RangeRef?)null;
            if (empty == null && write == null)
                continue;
            var package = book.Package;
            var document = package.ReadXml(table.Part);
            var main = document.Root!.Name.Namespace;
            var columns = document.Root.Element(main + "tableColumns")?.Elements(main + "tableColumn").ToList();
            if (columns == null)
                continue;
            var any = false;
            var names = columns.Select(c => XString.Decode((string?)c.Attribute("name") ?? "")).ToList();
            var renamed = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            if (table.HeaderRows > 0)
            {
                var row = table.Range.Row;
                for (var i = 0; i < columns.Count && table.Range.Column + i <= table.Range.LastColumn; i++)
                {
                    var column = table.Range.Column + i;
                    var wrote = write is { } wr && wr.Contains(row, column);
                    if (!wrote && !(empty is { } em && em.Contains(row, column)))
                        continue;
                    var value = table.Sheet[row, column];
                    var others = names.Where((_, k) => k != i).ToHashSet(StringComparer.OrdinalIgnoreCase);
                    string name;
                    if (wrote && !value.IsEmpty)
                    {
                        // A header holds text (measured: 1 copied onto one is the text 1 there).
                        name = Unique(Text(value), others);
                        if (!value.IsText || name != value.Text)
                            table.Sheet.SetValue(row, column, CellValue.From(name));
                    }
                    else
                    {
                        name = Unique(Word(book), others, numbered: true);
                        table.Sheet.SetValue(row, column, CellValue.From(name));
                    }
                    if (name == names[i])
                        continue;
                    renamed[names[i]] = name;
                    names[i] = name;
                    columns[i].SetAttributeValue("name", Markup(name));
                    any = true;
                }
            }
            // A calculated column whose cells of data are all emptied.
            if (empty is { } cleared)
            {
                var (first, last) = (table.Range.Row + table.HeaderRows, table.Range.LastRow - table.TotalsRows);
                for (var i = 0; i < columns.Count && first <= last; i++)
                {
                    var column = table.Range.Column + i;
                    if (columns[i].Element(main + "calculatedColumnFormula") is { } calculated && cleared.Contains(new RangeRef(first, column, last, column)))
                    {
                        calculated.Remove();
                        any = true;
                    }
                }
            }
            if (!any)
                continue;
            if (renamed.Count > 0)
            {
                renames[table] = renamed;
                // The table's own formulas name its columns anew.
                foreach (var formula in document.Root.Descendants().Where(x => x.Name.LocalName is "calculatedColumnFormula" or "totalsRowFormula"))
                {
                    if (FormulaParser.TryParse(formula.Value, table.Range.Row, table.Range.Column) is { } parsed
                        && new Renamer(table, renamed) { Sheet = table.Sheet, Row = table.Range.Row, Column = table.Range.Column }.Rewrite(parsed) is { } rewritten)
                        formula.Value = FormulaWriter.Write(rewritten, table.Range.Row, table.Range.Column);
                }
            }
            package.Replace(table.Part, PackageParts.Bytes(document));
            changed = true;
        }
        if (!changed)
            return;
        book.TablesChanged();
        foreach (var (table, renamed) in renames)
            Rename(book, table, renamed);
    }

    /// <summary>Formulas of cells, names and other tables name a table's columns by their new names.</summary>
    static void Rename(Workbook book, Table table, Dictionary<string, string> renamed)
    {
        var renamer = new Renamer(table, renamed);
        foreach (var sheet in book.Sheets)
        {
            if (!sheet.HasCells)
                continue;
            sheet.Load();
            renamer.Sheet = sheet;
            var cells = sheet.Cells;
            var made = new Dictionary<(Formula, string), Formula>();
            var any = false;
            for (var r = 0; r < cells.RowCount; r++)
            {
                if (cells.Row(r) is not { } row)
                    continue;
                for (var i = 0; i < row.Count; i++)
                {
                    ref readonly var cell = ref row.Cells[i];
                    if (cell.Formula is not { } formula || FormulaText.Parts(formula) is not { } parts)
                        continue;
                    (renamer.Row, renamer.Column) = (r, cell.Column);
                    if (renamer.Rewrite(parts) is not { } rewritten)
                        continue;
                    var key = FormulaWriter.Write(rewritten, 0, 0);
                    if (!made.TryGetValue((formula, key), out var replacement))
                        made[(formula, key)] = replacement = new Formula(FormulaWriter.Write(rewritten, r, cell.Column), r, cell.Column) { Parsed = rewritten };
                    cells.Edit(r)!.Cells[i].SetFormula(replacement);
                    any = true;
                }
            }
            if (any)
                sheet.Touch();
        }
        renamer.Sheet = null;
        var names = false;
        foreach (var name in book.Names.ToList())
        {
            if (name.Parts is not { } parts || renamer.Rewrite(parts) is not { } rewritten)
                continue;
            name.Text = FormulaWriter.Write(rewritten, 0, 0);
            name.Reset();
            names = true;
        }
        if (names)
            book.NamesChanged();
        // The formulas of the other tables.
        var package = book.Package;
        foreach (var other in book.Tables.Where(t => t.Part != null && !string.Equals(t.Name, table.Name, StringComparison.OrdinalIgnoreCase)).ToList())
        {
            var document = package.ReadXml(other.Part!);
            var any = false;
            foreach (var formula in document.Root!.Descendants().Where(x => x.Name.LocalName is "calculatedColumnFormula" or "totalsRowFormula"))
            {
                if (FormulaParser.TryParse(formula.Value, other.Range.Row, other.Range.Column) is { } parsed && renamer.Rewrite(parsed) is { } rewritten)
                {
                    formula.Value = FormulaWriter.Write(rewritten, other.Range.Row, other.Range.Column);
                    any = true;
                }
            }
            if (any)
                package.Replace(other.Part!, PackageParts.Bytes(document));
        }
        book.FormulasChanged = true;
    }

    /// <summary>A value as a header names its column by it.</summary>
    static string Text(CellValue value) =>
        value.IsText ? value.Text
        : value.IsNumber ? value.Number.ToString("R", CultureInfo.InvariantCulture)
        : value.IsLogical ? (value.Number != 0 ? "TRUE" : "FALSE")
        : value.IsError ? CellErrors.Text(value.Error) : "";

    /// <summary>The word Excel names new columns with in the workbook's language.</summary>
    internal static string Word(Workbook book) => book.Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase) ? "Spalte" : "Column";

    /// <summary>A column's name as the table's part holds it: line breaks and other control characters written out (two_x000a_lines).</summary>
    internal static string Markup(string name)
    {
        var text = XString.Encode(name);
        if (!text.AsSpan().ContainsAnyInRange('\0', '\u001f'))
            return text;
        var written = new StringBuilder(text.Length + 16);
        foreach (var c in text)
        {
            if (c < ' ')
                written.Append(CultureInfo.InvariantCulture, $"_x{(int)c:x4}_");
            else
                written.Append(c);
        }
        return written.ToString();
    }

    /// <summary>A name no other column has: the word with the smallest number free, or the name with one.</summary>
    internal static string Unique(string name, HashSet<string> others, bool numbered = false)
    {
        if (!numbered && !others.Contains(name))
            return name;
        for (var n = numbered ? 1 : 2; ; n++)
        {
            var made = name + n.ToString(CultureInfo.InvariantCulture);
            if (!others.Contains(made))
                return made;
        }
    }

    /// <summary>
    /// The calculated columns of a table copied or moved whole: a column with no formula of its own whose cells of data
    /// all hold formulas that read alike from their cells gets the first of them.
    /// </summary>
    public static void Calculated(Worksheet sheet, XElement root, RangeRef range)
    {
        var main = root.Name.Namespace;
        var columns = root.Element(main + "tableColumns")?.Elements(main + "tableColumn").ToList();
        if (columns == null)
            return;
        var headers = (string?)root.Attribute("headerRowCount") is "0" ? 0 : 1;
        var totals = int.TryParse((string?)root.Attribute("totalsRowCount"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var t) && t > 0 ? 1 : 0;
        var (first, last) = (range.Row + headers, range.LastRow - totals);
        if (first > last)
            return;
        for (var i = 0; i < columns.Count && range.Column + i <= range.LastColumn; i++)
        {
            if (columns[i].Element(main + "calculatedColumnFormula") != null)
                continue;
            var column = range.Column + i;
            string? alike = null;
            var all = true;
            for (var r = first; r <= last && all; r++)
            {
                var formula = sheet.Formula(r, column);
                var parsed = formula == null ? null : FormulaParser.TryParse(formula.TrimStart('='), r, column);
                var key = parsed == null ? null : FormulaWriter.Write(parsed, 0, 0);
                all = key != null && (alike == null || alike == key);
                alike ??= key;
            }
            if (!all || alike == null || sheet.Formula(first, column) is not { } text)
                continue;
            var element = new XElement(main + "calculatedColumnFormula", text.TrimStart('='));
            // Before what follows it in a column: totals formula and the rest.
            if (columns[i].Elements().FirstOrDefault() is { } next)
                next.AddBeforeSelf(element);
            else
                columns[i].Add(element);
        }
    }

    /// <summary>A table that cells were put onto reaches down over them where they reach below it, within its columns.</summary>
    public static void Grow(Workbook book, Worksheet sheet, RangeRef placed)
    {
        var changed = false;
        foreach (var table in book.Tables.Where(t => ReferenceEquals(t.Sheet, sheet) && t.Part != null && t.Range.Intersects(placed)).ToList())
        {
            if (table.TotalsRows > 0 || placed.Column < table.Range.Column || placed.LastColumn > table.Range.LastColumn || placed.LastRow <= table.Range.LastRow)
                continue;
            var range = table.Range with { LastRow = placed.LastRow };
            var document = book.Package.ReadXml(table.Part!);
            var root = document.Root!;
            root.SetAttributeValue("ref", range.ToMarkup());
            if (root.Element(root.Name.Namespace + "autoFilter") is { } filter)
                filter.SetAttributeValue("ref", range.ToMarkup());
            book.Package.Replace(table.Part!, PackageParts.Bytes(document));
            changed = true;
        }
        if (changed)
            book.TablesChanged();
    }

    /// <summary>References to tables that are gone, as #REF!.</summary>
    public static Func<TableRefNode, Worksheet?, int, int, Node?> Gone(Workbook book, ICollection<string> gone) => (node, sheet, row, column) =>
    {
        var table = node.Table != null ? book.Tables[node.Table] : sheet != null ? book.Tables.At(sheet, row, column) : null;
        return table != null && gone.Contains(table.Name) ? new ErrorNode(CellError.Reference, "#REF!") { Space = node.Space } : null;
    };

    /// <summary>Takes tables out of the workbook: their parts and their entries in their sheets' lists.</summary>
    public static void Remove(Workbook book, ICollection<Table> tables)
    {
        var package = book.Package;
        foreach (var table in tables)
        {
            if (table.Sheet.Part is not { } part
                || package.Relationships(part).FirstOrDefault(r => r.Is("table") && string.Equals(r.Target, table.Part, StringComparison.OrdinalIgnoreCase)) is not { } relationship)
                continue;
            PackageEdits.Remove(package, part, relationship);
            TableEdits.TableParts(table.Sheet, relationship.Id);
            table.Sheet.MarkupChanged();
            table.Sheet.Touch();
        }
        if (tables.Count > 0)
            book.TablesChanged();
    }

    /// <summary>Gives references to a table's columns their new names.</summary>
    sealed class Renamer(Table table, Dictionary<string, string> renamed) : NodeRewriter
    {
        /// <summary>The cell the formula is of: a reference without a table's name is to the table that holds it.</summary>
        public Worksheet? Sheet;
        public int Row, Column;

        public ParsedFormula? Rewrite(ParsedFormula formula)
        {
            var root = Visit(formula.Root);
            return ReferenceEquals(root, formula.Root) ? null : new ParsedFormula(root, formula.Trailing);
        }

        protected override Node Reference(RefNode node) => node;

        protected override Node Table(TableRefNode node)
        {
            var mine = node.Table != null
                ? string.Equals(node.Table, table.Name, StringComparison.OrdinalIgnoreCase)
                : ReferenceEquals(Sheet, table.Sheet) && table.Range.Contains(Row, Column);
            return mine && Specifier(node.Specifier, renamed) is { } specifier ? new TableRefNode(node.Table, specifier) { Space = node.Space } : node;
        }
    }

    /// <summary>A specifier with columns named anew; null where it names none of them.</summary>
    internal static string? Specifier(string specifier, Dictionary<string, string> renamed)
    {
        if (specifier.Length < 2 || specifier[0] != '[' || specifier[^1] != ']')
            return null;
        var inner = specifier[1..^1];
        var written = new StringBuilder("[");
        var changed = false;
        var at = 0;
        while (at < inner.Length && inner[at] == ' ')
            at++;
        if (at < inner.Length && inner[at] == '@')
            at++;
        written.Append(inner, 0, at);
        if (!StructuredReference.Opens(inner.AsSpan(at)))
        {
            // One name without brackets of its own.
            var bare = inner[at..];
            if (bare.Length > 0 && bare[0] != '#' && renamed.TryGetValue(Unescape(bare.Trim()), out var name))
            {
                written.Append(Escape(name));
                changed = true;
            }
            else
                written.Append(bare);
        }
        else
        {
            while (at < inner.Length)
            {
                if (inner[at] != '[')
                {
                    written.Append(inner[at++]);
                    continue;
                }
                var start = ++at;
                while (at < inner.Length && inner[at] != ']')
                    at += inner[at] == '\'' ? 2 : 1;
                var item = inner[start..Math.Min(at, inner.Length)];
                at++;
                if (item.Length > 0 && item[0] != '#' && renamed.TryGetValue(Unescape(item), out var name))
                {
                    written.Append('[').Append(Escape(name)).Append(']');
                    changed = true;
                }
                else
                    written.Append('[').Append(item).Append(']');
            }
        }
        return changed ? written.Append(']').ToString() : null;
    }

    static string Unescape(string item)
    {
        if (item.IndexOf('\'') < 0)
            return item;
        var plain = new StringBuilder(item.Length);
        for (var i = 0; i < item.Length; i++)
        {
            if (item[i] == '\'' && i + 1 < item.Length)
                i++;
            plain.Append(item[i]);
        }
        return plain.ToString();
    }

    /// <summary>A name as a specifier writes it: apostrophes before brackets, hashes and apostrophes.</summary>
    static string Escape(string name)
    {
        var written = new StringBuilder(name.Length);
        foreach (var c in name)
        {
            if (c is '[' or ']' or '#' or '\'')
                written.Append('\'');
            written.Append(c);
        }
        return written.ToString();
    }
}
