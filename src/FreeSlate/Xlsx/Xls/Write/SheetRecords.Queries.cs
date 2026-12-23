using System.Xml.Linq;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    // The ranges of a sheet that show what a connection fetched ([MS-XLS] 2.1.7.20.5, QUERYTABLE), those that are tables among them.
    sealed partial class SheetRecords
    {
        /// <summary>The ranges with a query of their own, with the table each is, where it is one.</summary>
        IEnumerable<(XElement Query, XElement? Table, RangeRef Range)> Queries()
        {
            if (sheet.Part == null)
                yield break;
            foreach (var relationship in sheet.Workbook.Package.Relationships(sheet.Part))
            {
                if (relationship.External)
                    continue;
                if (relationship.Type.EndsWith("/queryTable", StringComparison.Ordinal))
                {
                    // Where such a range is only its name says.
                    if (owner.Root(relationship.Target) is { } query && QueryName(query) is { } name && NamedRange(name) is { } range)
                        yield return (query, null, range);
                }
            }
            foreach (var (table, range) in SheetTables())
            {
                if (QueryOf(table) is { } query)
                    yield return (query, table, range);
            }
        }

        /// <summary>The query a table shows; null for a table of another kind.</summary>
        XElement? QueryOf(XElement table)
        {
            if (Text(table, "tableType") != "queryTable" || sheet.Part == null)
                return null;
            foreach (var entry in Children(Section("tableParts"), "tablePart"))
            {
                if (RelationshipId(entry) is { } id && sheet.Workbook.Package.Relationship(sheet.Part, id) is { External: false } relationship
                    && owner.Root(relationship.Target) is { } markup && Text(markup, "id") == Text(table, "id"))
                    return owner.Related(relationship.Target, "queryTable") is { } part ? owner.Root(part) : null;
            }
            return null;
        }

        /// <summary>
        /// The name of a query's range among the names of the workbook: what a name cannot have is a line there, and a line goes
        /// before a figure (measured: "50000 Sales Records" is _50000_Sales_Records, "all_(pre)_2016-09-30" is all__pre__2016_09_30).
        /// </summary>
        static string? QueryName(XElement query)
        {
            if (Words(query, "name") is not { Length: > 0 } name)
                return null;
            var text = string.Create(name.Length, name, (span, from) =>
            {
                for (var i = 0; i < span.Length; i++)
                    span[i] = char.IsLetterOrDigit(from[i]) || from[i] == '.' ? from[i] : '_';
            });
            return char.IsLetter(text[0]) || text[0] == '_' ? text : "_" + text;
        }

        /// <summary>The range of the sheet a name stands for, one of the sheet's own before one of the workbook's.</summary>
        RangeRef? NamedRange(string name)
        {
            if (sheet.Workbook.Names.Find(name, sheet)?.Parts?.Root is not RefNode { Sheet: { Book: null, Last: null, First: { } first } } area || sheet.Workbook.Sheet(first) != sheet)
                return null;
            var range = area.Resolve(0, 0);
            return range.LastRow < BookWriter.Rows && range.LastColumn < BookWriter.Columns ? range : null;
        }

        void QueryTables()
        {
            foreach (var (query, table, range) in Queries())
                QueryTable(query, table, range);
        }

        void QueryTable(XElement query, XElement? table, in RangeRef range)
        {
            var name = Cut(Words(query, "name"), 254);
            var shown = $"{sheet.Name}!{name}";
            var connection = owner.Connection(Whole(query, "connectionId"), shown);
            owner.links.Hidden(sheet, QueryName(query)!, range, shared: true);
            var grow = Text(query, "growShrinkType");
            // A table with columns of formulas goes on with them for new rows (measured).
            var filled = Children(Child(table, "tableColumns"), "tableColumn").Any(c => Child(c, "calculatedColumnFormula") != null);
            Output.Begin(Rt.Qsi).U16(Marks(query, ("headers", 1, true), ("rowNumbers", 2, false), ("disableRefresh", 4, false), ("backgroundRefresh", 8, true), ("firstBackgroundRefresh", 0x10, false),
                ("refreshOnLoad", 0x20, false), ("disableEdit", 0x400, false)) | (Flag(query, "removeDataOnSave") ? 0 : 0x200) | (Flag(query, "fillFormulas") || filled ? 0x80 : 0)
                | grow switch { null or "insertDelete" => 0x40, "overwriteClear" => 0x2000, _ => 0 });
            Output.U16(Whole(query, "autoFormatId", 0, 0xFFFF) ?? 0).U16(Marks(query, ("applyNumberFormats", 1, false), ("applyFontFormats", 2, false), ("applyAlignmentFormats", 4, false),
                ("applyBorderFormats", 8, false), ("applyPatternFormats", 0x10, false), ("applyWidthHeightFormats", 0x20, false)));
            Output.U32(0).Text(name).U16(0).End();
            owner.Query(Output, connection, Index);
            // A query's tag (0), its look kept and its columns made wide enough, and whether it is a table; the version of the
            // program that is needed says 0x10 of every file.
            Output.Begin(Rt.QsiSxTag).U16(Rt.QsiSxTag).U16(0).U16(0).U16(0).U32((uint)(Marks(query, ("preserveFormatting", 1, true), ("adjustColumnWidth", 2, true)) | (table != null ? 0x10 : 0)));
            Output.U16(0).U16(0x10).Text(name).U16(0).End();
            owner.QueryExtension(Output, connection);
            if (Child(query, "queryTableRefresh") is { } refresh)
                QueryFields(refresh, table, range);
        }

        /// <summary>The columns of a query as they were fetched last ([MS-XLS] 2.4.210 Qsir, 2.4.209 Qsif), and those the user took away.</summary>
        void QueryFields(XElement refresh, XElement? table, in RangeRef range)
        {
            var fields = Children(Child(refresh, "queryTableFields"), "queryTableField").ToList();
            var deleted = Children(Child(refresh, "queryTableDeletedFields"), "deletedField").Select(f => Cut(Words(f, "name"), 255)).Where(n => n.Length > 0).ToList();
            var number = table != null ? Whole(table, "id", 1) ?? 1 : 0;
            var kept = Flag(refresh, "preserveSortFilterLayout", true) ? 7 : 0;
            // The columns the query fills: those of the user beside them, left and right, are not among them (measured).
            var (left, right) = (Whole(refresh, "unboundColumnsLeft", 0, range.Columns - 1) ?? 0, Whole(refresh, "unboundColumnsRight", 0, range.Columns - 1) ?? 0);
            Output.Begin(Rt.Qsir, Rt.ContinueFrt).U16(Rt.Qsir).U16(1).U16(range.Row).U16(range.LastRow).U16(range.Column + left).U16(Math.Max(range.LastColumn - right, range.Column + left));
            // The sizes of what follows here, and of each of the columns' records without its name.
            Output.U16(28).U16(12).I32(kept | (Flag(refresh, "fieldIdWrapped") ? 0x80_0000 : 0) | (Flag(refresh, "headersInLastRefresh", true) ? 0x200_0000 : 0)).I32(0);
            Output.I32(fields.Count).I32(deleted.Count).I32(Whole(refresh, "nextId", 1, 0xFFFF) ?? 1);
            Output.U16(left).U16(right).I32(number);
            foreach (var name in deleted)
                Output.Text(name);
            Output.End();
            foreach (var field in fields)
            {
                Output.Begin(Rt.Qsif).U16(Rt.Qsif).U16(0).I32((Flag(field, "dataBound", true) ? 0 : 1) | Marks(field, ("fillFormulas", 2, false), ("rowNumbers", 0x800, false), ("clipped", 0x1_0000, false)));
                Output.I32(Whole(field, "id", 1, 0xFFFF) ?? 1).I32(Whole(field, "tableColumnId") ?? 0).Text(Cut(Words(field, "name"), 255)).End();
            }
        }
    }
}
