using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    // Scenarios, phonetic text, watched cells.
    sealed partial class SheetRecords
    {
        /// <summary>The values cells take by turns ([MS-XLS] 2.4.244, 2.4.246).</summary>
        void Scenarios()
        {
            const int Most = 32;
            var section = Section("scenarios");
            var all = Children(section, "scenario").Select(s => (Scenario: s, Cells: Children(s, "inputCells")
                .Select(c => CellRef.TryParse(Text(c, "r") ?? "", out var cell) && cell.Row < BookWriter.Rows && cell.Column < BookWriter.Columns && !Flag(c, "deleted")
                    ? (Cell: cell, Value: XString.Decode(Text(c, "val") ?? ""), Format: Whole(c, "numFmtId") ?? 0) : ((CellRef Cell, string Value, int Format)?)null)
                .Where(c => c != null).Select(c => c!.Value).Take(Most).ToList())).Where(s => s.Cells.Count > 0).ToList();
            if (all.Count == 0)
                return;
            var results = Ranges(Text(section, "sqref")).Take(Most).ToList();
            Output.Begin(Rt.ScenMan).U16(all.Count).U16(Whole(section, "current", 0, all.Count - 1) ?? -1).U16(Whole(section, "show", 0, all.Count - 1) ?? -1).U16(results.Count);
            foreach (var range in results)
                Ref8(range);
            Output.End();
            foreach (var (scenario, cells) in all)
            {
                // The format keeps who made a scenario; the engine writes only what the workbook says. A blank stands for nobody:
                // Excel 16 opens scenarios without a user, but ends when it is to save them as .xlsx (measured).
                var (name, user, comment) = (Cut(XString.Decode(Text(scenario, "name") ?? ""), 255), Cut(XString.Decode(Text(scenario, "user") ?? ""), 52), Cut(XString.Decode(Text(scenario, "comment") ?? ""), 255));
                if (user.Length == 0)
                    user = " ";
                Output.Begin(Rt.Scenario).U16(cells.Count).U8(Flag(scenario, "locked") ? 1 : 0).U8(Flag(scenario, "hidden") ? 1 : 0).U8(name.Length).U8(comment.Length).U8(user.Length);
                Output.Uncounted(name).Text(user);
                if (comment.Length > 0)
                    Output.Text(comment);
                foreach (var (cell, _, _) in cells)
                    Output.U16(cell.Row).U16(cell.Column);
                foreach (var (_, value, _) in cells)
                    Output.Text(Cut(value, 218));
                // The specification calls these words unused; they are the number formats (measured).
                foreach (var (_, _, format) in cells)
                    Output.U16(owner.styles.FormatPlace(format));
                Output.End();
            }
        }

        /// <summary>How phonetic text is shown on the sheet, and the cells whose is shown.</summary>
        void Phonetics()
        {
            var properties = Section("phoneticPr");
            var shown = new List<RangeRef>();
            foreach (var (key, extra) in sheet.Extras)
            {
                if (extra.Phonetic && Grid.Cell(key) is var cell && cell.Row < BookWriter.Rows && cell.Column < BookWriter.Columns)
                    shown.Add(new RangeRef(cell.Row, cell.Column, cell.Row, cell.Column));
            }
            if (properties == null && shown.Count == 0)
                return;
            shown.Sort((a, b) => a.Row != b.Row ? a.Row.CompareTo(b.Row) : a.Column.CompareTo(b.Column));
            // Cells beside each other in a row are one range.
            for (var i = shown.Count - 1; i > 0; i--)
            {
                if (shown[i - 1].Row == shown[i].Row && shown[i - 1].LastColumn + 1 == shown[i].Column)
                {
                    shown[i - 1] = shown[i - 1] with { LastColumn = shown[i].LastColumn };
                    shown.RemoveAt(i);
                }
            }
            const int Most = 1020;
            Output.Begin(Rt.PhoneticInfo).U16(owner.strings.PhoneticFont(properties)).U16(StringTable.PhoneticLook(properties)).U16(Math.Min(Most, shown.Count));
            foreach (var range in shown.Take(Most))
                Ref8(range);
            Output.End();
        }

        /// <summary>The cells the watch window shows.</summary>
        void Watches()
        {
            foreach (var watch in Children(Section("cellWatches"), "cellWatch"))
            {
                if (CellRef.TryParse(Text(watch, "r") ?? "", out var cell) && cell.Row < BookWriter.Rows && cell.Column < BookWriter.Columns)
                    Output.BeginFuture(Rt.CellWatch, new RangeRef(cell.Row, cell.Column, cell.Row, cell.Column)).U32(0).End();
            }
        }
    }
}
