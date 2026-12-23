using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    // How a sheet is shown: one group of records for each window of the workbook.
    sealed partial class SheetRecords
    {
        void Windows()
        {
            var count = Math.Max(1, Children(Child(owner.root, "bookViews"), "workbookView").Count());
            for (var i = 0; i < count; i++)
                Window(View(i), i);
        }

        void Window(XElement? view, int window)
        {
            var pane = Child(view, "pane");
            var kind = Text(view, "view");
            var frozen = Text(pane, "state") is "frozen" or "frozenSplit";
            CellRef.TryParse(Text(view, "topLeftCell") ?? "A1", out var top);
            var standard = Flag(view, "defaultGridColor", true);
            // The sheet a window shows is one of those selected, whatever the markup says.
            var active = Active(window) == Index;
            var selected = active || Flag(view, "tabSelected");
            var flags = (Flag(view, "showFormulas") ? 1 : 0) | (Flag(view, "showGridLines", true) ? 2 : 0) | (Flag(view, "showRowColHeaders", true) ? 4 : 0) | (frozen ? 8 : 0)
                | (Flag(view, "showZeros", true) ? 0x10 : 0) | (standard ? 0x20 : 0) | (Flag(view, "rightToLeft") ? 0x40 : 0)
                | (Flag(view, "showOutlineSymbols", true) && Flag(Child(Section("sheetPr"), "outlinePr"), "showOutlineSymbols", true) ? 0x80 : 0)
                | (Text(pane, "state") == "frozen" ? 0x100 : 0) | (selected ? 0x200 : 0) | (active ? 0x400 : 0) | (kind == "pageBreakPreview" ? 0x800 : 0);
            var zoom = Whole(view, "zoomScale", 10, 400) ?? 100;
            var normal = Whole(view, "zoomScaleNormal", 0, 400) ?? 0;
            var preview = Whole(view, "zoomScaleSheetLayoutView", 0, 400) ?? 0;
            var layout = Whole(view, "zoomScalePageLayoutView", 0, 400) ?? 0;
            Output.Begin(Rt.Window2).U16(flags).U16(Math.Min(top.Row, BookWriter.Rows - 1)).U16(Math.Min(top.Column, BookWriter.Columns - 1));
            Output.U16(standard ? 64 : Whole(view, "colorId", 0, 64) ?? 64).U16(0).U16(preview).U16(normal).U32(0).End();
            Output.BeginFuture(Rt.Plv).U16(layout).U16((kind == "pageLayout" ? 1 : 0) | (Flag(view, "showRuler", true) ? 2 : 0) | (Flag(view, "showWhiteSpace", true) ? 0 : 4)).End();
            if (zoom != 100)
            {
                var divisor = (int)System.Numerics.BigInteger.GreatestCommonDivisor(zoom, 100);
                Output.Begin(Rt.Scl).U16(zoom / divisor).U16(100 / divisor).End();
            }
            Selections(view, Panes(pane, frozen));
        }

        /// <summary>The place of the sheet a window shows.</summary>
        int Active(int window) => Whole(Children(Child(owner.root, "bookViews"), "workbookView").ElementAtOrDefault(window), "activeTab", 0, Math.Max(0, sheet.Workbook.Sheets.Count - 1)) ?? 0;

        /// <summary>The number of a pane, by its name.</summary>
        static int PaneOf(XElement? element, string name) => Text(element, name) switch { "bottomRight" => 0, "topRight" => 1, "bottomLeft" => 2, _ => 3 };

        /// <summary>Writes how a window is split; gives the panes it has, in the order their selections are written.</summary>
        int[] Panes(XElement? pane, bool frozen)
        {
            if (pane == null)
                return [3];
            var x = Whole(pane, "xSplit", 0, frozen ? BookWriter.Columns - 1 : short.MaxValue) ?? 0;
            var y = Whole(pane, "ySplit", 0, frozen ? BookWriter.Rows - 1 : short.MaxValue) ?? 0;
            if (x == 0 && y == 0)
                return [3];
            CellRef.TryParse(Text(pane, "topLeftCell") ?? "A1", out var top);
            Output.Begin(Rt.Pane).U16(x).U16(y).U16(Math.Min(top.Row, BookWriter.Rows - 1)).U16(Math.Min(top.Column, BookWriter.Columns - 1)).U8(PaneOf(pane, "activePane")).U8(0).End();
            return y == 0 ? [3, 1] : x == 0 ? [3, 2] : [3, 1, 2, 0];
        }

        /// <summary>The cells selected in each pane, the active one among them; A1 in a pane the markup says nothing of.</summary>
        void Selections(XElement? view, int[] panes)
        {
            const int Most = 1369;
            foreach (var pane in panes)
            {
                if (Children(view, "selection").FirstOrDefault(s => PaneOf(s, "pane") == pane) is not { } selection)
                {
                    Selection(pane, default, 0, [new RangeRef(0, 0, 0, 0)]);
                    continue;
                }
                if (!CellRef.TryParse(Text(selection, "activeCell") ?? "A1", out var active) || active.Row >= BookWriter.Rows || active.Column >= BookWriter.Columns)
                    active = default;
                var ranges = Ranges(Text(selection, "sqref") ?? "A1");
                var number = Whole(selection, "activeCellId", 0, Math.Max(0, ranges.Count - 1)) ?? 0;
                if (ranges.Count == 0 || !ranges[number].Contains(active.Row, active.Column))
                {
                    number = ranges.FindIndex(r => r.Contains(active.Row, active.Column));
                    if (number < 0)
                    {
                        ranges.Clear();
                        ranges.Add(new RangeRef(active.Row, active.Column, active.Row, active.Column));
                        number = 0;
                    }
                }
                for (var i = 0; i < ranges.Count; i += Most)
                    Selection(pane, active, number, ranges.GetRange(i, Math.Min(Most, ranges.Count - i)));
            }
        }

        void Selection(int pane, CellRef active, int number, List<RangeRef> ranges)
        {
            Output.Begin(Rt.Selection).U8(pane).U16(active.Row).U16(active.Column).U16(number).U16(ranges.Count);
            foreach (var range in ranges)
                Output.U16(range.Row).U16(range.LastRow).U8(range.Column).U8(range.LastColumn);
            Output.End();
        }

        /// <summary>The color of the sheet's tab, and whether its conditional formats are worked out and the sheet is published.</summary>
        void Extension()
        {
            var properties = Section("sheetPr");
            var tab = Child(properties, "tabColor");
            var conditions = Flag(properties, "enableFormatConditionsCalculation", true);
            var published = Flag(properties, "published", true);
            if (tab == null && conditions && published)
                return;
            var color = tab == null ? default : Styles.Stylesheet.ReadColor(tab) ?? default;
            var index = tab == null ? 0x7F : owner.styles.Tab(color);
            Output.BeginFuture(Rt.SheetExt).I32(40).I32(index).I32(index | (conditions ? 0x80 : 0) | (published ? 0 : 0x100));
            StyleTable.LongColor(Output, color);
            Output.End();
        }

        static string Id(int number) => number.ToString(CultureInfo.InvariantCulture);
    }
}
