using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

// Excel's commands on cells that work things out by themselves: filling by example.
sealed partial class RangeObject
{
    static void DescribeCommands(VbaTypeBuilder<RangeObject> t)
    {
        // Error 1004 where no rule explains the examples, and where several columns are asked for (measured).
        t.Method("FlashFill", async (o, _) =>
        {
            if (o.HasSeveral || !o.Sheet.FlashFill(o.Area))
                throw ExcelErrors.MethodFailed("FlashFill", "Range");
            await o.Excel.Affected(o.Book);
            return VbaValue.Empty;
        });

        // The arrows of Formula Auditing: only the first cell counts, the result is True even where there is nothing to show (measured).
        t.Method("ShowPrecedents([Remove])", (o, a) => o.Traced("ShowPrecedents", () => o.Sheet.ShowPrecedents(o.Area.Row, o.Area.Column, Removes(a))));
        t.Method("ShowDependents([Remove])", (o, a) => o.Traced("ShowDependents", () => o.Sheet.ShowDependents(o.Area.Row, o.Area.Column, Removes(a))));
        t.Method("ShowErrors", (o, _) =>
        {
            // The range itself where its first cell holds no error or no arrow is new.
            CellRef first = new(o.Area.Row, o.Area.Column), from = default;
            o.Traced("ShowErrors", () => from = o.Sheet.ShowErrors(first.Row, first.Column));
            return from == first ? o : new RangeObject(o.Sheet, new RangeRef(from));
        });
        t.Method("NavigateArrow([TowardPrecedent], [ArrowNumber], [LinkNumber])", async (o, a) =>
        {
            if (a[0].IsMissing || a[1].IsMissing || Editing.Refusals.Protection(o.Sheet) != null)
                throw ExcelErrors.MethodFailed("NavigateArrow", "Range");
            SheetRange? place;
            try
            {
                place = o.Sheet.NavigateArrow(new CellRef(o.Area.Row, o.Area.Column), a[0].ToBoolean(), a[1].ToInt32(), a[2].IsMissing ? 1 : a[2].ToInt32());
            }
            catch (ArgumentOutOfRangeException)
            {
                throw ExcelErrors.MethodFailed("NavigateArrow", "Range");
            }
            var target = place is { } found ? new RangeObject(found.Sheet, found.Range) : o;
            if (!ReferenceEquals(target.Sheet, o.Excel.ActiveSheet))
                await o.Excel.ActivateAsync(target.Sheet);
            await target.SelectAsync();
            return target;
        });

        // Excel asks before the text goes below the range; what is said with alerts off, and by most people, is yes.
        t.Method("Justify", async (o, _) =>
        {
            try
            {
                if (o.HasSeveral)
                    throw new InvalidOperationException();
                o.Sheet.Justify(o.Area, below: true);
            }
            catch (InvalidOperationException)
            {
                throw ExcelErrors.MethodFailed("Justify", "Range");
            }
            await o.Excel.Affected(o.Book);
            return true;
        });

        t.Method("ApplyNames([Names], [IgnoreRelativeAbsolute], [UseRowColumnNames], [OmitColumn], [OmitRow], [Order], [AppendLast])", async (o, a) =>
        {
            bool Given(int i, bool standard) => a[i].IsMissing ? standard : a[i].ToBoolean();
            var latest = o.Book.Names.LatestOn(o.Sheet);
            IReadOnlyList<string> names = a[0].IsMissing ? latest : [.. a[0].AsArray is { } list ? Enumerable.Range(0, list.Length).Select(i => list.ElementAt(i).ToText()) : [a[0].ToText()], .. Given(6, false) ? latest : []];
            var use = new NameUse
            {
                IgnoreRelativeAbsolute = Given(1, true), UseRowAndColumnNames = Given(2, true), OmitColumn = Given(3, true), OmitRow = Given(4, true),
                ColumnFirst = !a[5].IsMissing && a[5].ToInt32() == 2,
            };
            bool done, known;
            try
            {
                done = o.Sheet.ApplyNames(o.Areas, names, use, out known);
            }
            catch (InvalidOperationException)
            {
                throw ExcelErrors.MethodFailed("ApplyNames", "Range");
            }
            o.Book.Names.Latest(o.Sheet, names);
            // Names nobody knows are no error, references nobody finds are (measured); nor is it one that a sheet has no names defined last.
            if (!done && (known || o.Book.Names.Count == 0))
                throw ExcelErrors.MethodFailed("ApplyNames", "Range");
            if (done)
                await o.Excel.Affected(o.Book);
            return true;
        });
    }

    static bool Removes(VbaArguments a) => !a[0].IsMissing && a[0].ToBoolean();

    VbaValue Traced(string method, Action trace)
    {
        Excel.Settle(Book);
        try
        {
            trace();
        }
        catch (InvalidOperationException)
        {
            throw ExcelErrors.MethodFailed(method, "Range");
        }
        return true;
    }
}
