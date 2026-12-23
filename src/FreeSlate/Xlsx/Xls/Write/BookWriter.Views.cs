using System.Xml.Linq;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Xls;

// The workbook's custom views, and what each says of a sheet.
sealed partial class BookWriter
{
    /// <summary>The custom views, by the number each has in the sheets.</summary>
    IEnumerable<XElement> CustomViews => Children(Child(root, "customWorkbookViews"), "customWorkbookView");

    static Guid Identity(XElement? element, string name = "guid") => Guid.TryParse(Text(element, name), out var number) ? number : default;

    /// <summary>Writes the custom views ([MS-XLS] 2.4.333 UserBView), the last first, as Excel does.</summary>
    void Views()
    {
        foreach (var view in CustomViews.Reverse())
        {
            var personal = Flag(view, "personalView");
            var updated = personal && Flag(view, "autoUpdate");
            output.Begin(Rt.UserBView).U32(0).U16(Whole(view, "activeSheetId", 0, 0xFFFF) ?? 0).U16(0);
            Guid16(output, Identity(view));
            output.I32(Whole(view, "xWindow", int.MinValue) ?? 0).I32(Whole(view, "yWindow", int.MinValue) ?? 0).I32(Whole(view, "windowWidth") ?? 0).I32(Whole(view, "windowHeight") ?? 0);
            output.U16(Whole(view, "tabRatio", 0, 1000) ?? 600);
            output.U16((Flag(view, "showFormulaBar", true) ? 1 : 0) | (Flag(view, "showStatusbar", true) ? 2 : 0)
                | Text(view, "showComments") switch { "commNone" => 0, "commIndAndComment" => 2, _ => 1 } << 2
                | (Flag(view, "showHorizontalScroll", true) ? 0x10 : 0) | (Flag(view, "showVerticalScroll", true) ? 0x20 : 0) | (Flag(view, "showSheetTabs", true) ? 0x40 : 0)
                | (Flag(view, "maximized") ? 0x80 : 0) | Text(view, "showObjects") switch { "placeholders" => 1, "none" => 2, _ => 0 } << 8
                | (Flag(view, "includePrintSettings", true) ? 0x400 : 0) | (Flag(view, "includeHiddenRowCol", true) ? 0x800 : 0)
                | (updated ? 0x2000 : 0) | (updated && Flag(view, "changesSavedWin") ? 0x4000 : 0) | (personal && Flag(view, "onlySync") ? 0x8000 : 0));
            output.U16(0).U16((personal ? 1 : 0) | (Flag(view, "minimized") && !Flag(view, "maximized") ? 2 : 0));
            output.U16(updated ? Whole(view, "mergeInterval", 5, 1440) ?? 5 : personal ? 0 : 0xFFFF).Text(SheetRecords.Cut(XString.Decode(Text(view, "name") ?? ""), 255)).End();
        }
    }

    static void Guid16(BiffWriter output, Guid number)
    {
        Span<byte> bytes = stackalloc byte[16];
        number.TryWriteBytes(bytes);
        output.Bytes(bytes);
    }

    sealed partial class SheetRecords
    {
        /// <summary>How each custom view shows this sheet ([MS-XLS] 2.4.334 UserSViewBegin): what stands between its two records is as the sheet has it itself.</summary>
        void CustomViews()
        {
            var views = Children(Section("customSheetViews"), "customSheetView").Reverse().ToList();
            foreach (var view in views)
            {
                var number = Identity(view);
                if (owner.CustomViews.FirstOrDefault(v => Identity(v) == number) is not { } whole)
                    continue;
                var pane = Child(view, "pane");
                var options = Child(view, "printOptions");
                var kind = Text(view, "view");
                CellRef.TryParse(Text(view, "topLeftCell") ?? "A1", out var top);
                var frozen = Text(pane, "state") is "frozen" or "frozenSplit";
                var (across, down) = (Number(pane, "xSplit") ?? 0, Number(pane, "ySplit") ?? 0);
                CellRef.TryParse(Text(pane, "topLeftCell") ?? "A1", out var corner);
                if (!frozen)
                    (across, down) = (Across(across, Math.Min(top.Column, BookWriter.Columns - 1)), Down(down, Math.Min(top.Row, BookWriter.Rows - 1)));
                var filter = Child(view, "autoFilter");
                Output.Begin(Rt.UserSViewBegin);
                Guid16(Output, number);
                Output.I32(owner.SheetId(Index)).I32(Whole(view, "scale", 10, 400) ?? 100).I32(Whole(view, "colorId", 0, 64) ?? 64).I32(PaneOf(pane, "activePane"));
                Output.I32((Flag(view, "showPageBreaks") ? 1 : 0) | (Flag(view, "showFormulas") ? 2 : 0) | (Flag(view, "showGridLines", true) ? 4 : 0) | (Flag(view, "showRowCol", true) ? 8 : 0)
                    | (Flag(view, "outlineSymbols", true) ? 0x10 : 0) | (Flag(view, "zeroValues", true) ? 0x20 : 0) | (Flag(options, "horizontalCentered") ? 0x40 : 0)
                    | (Flag(options, "verticalCentered") ? 0x80 : 0) | (Flag(options, "headings") ? 0x100 : 0) | (Flag(options, "gridLines") ? 0x200 : 0)
                    | (Flag(view, "fitToPage") ? 0x400 : 0) | (Flag(view, "printArea") ? 0x800 : 0) | (Flag(view, "filter") ? 0x2000 : 0) | (Flag(view, "showAutoFilter") ? 0x4000 : 0)
                    | (frozen ? 0x8000 : 0) | (Text(pane, "state") == "frozen" ? 0x1_0000 : 0) | (across > 0 ? 0x2_0000 : 0) | (down > 0 ? 0x4_0000 : 0)
                    | (Flag(view, "hiddenRows") ? 0x8_0000 : 0) | (Flag(view, "hiddenColumns") ? 0x20_0000 : 0)
                    // Whether the view hides the sheet stands where it does for charts; Excel sets the last of these bits in every one.
                    | Text(view, "state") switch { "hidden" => 1, "veryHidden" => 2, _ => 0 } << 22 | 0x100_0000 | (Flag(view, "filterUnique") ? 0x200_0000 : 0)
                    | (kind == "pageBreakPreview" ? 0x400_0000 : 0) | (kind == "pageLayout" ? 0x800_0000 : 0) | (Flag(view, "showRuler", true) ? 0x2000_0000 : 0));
                var (row, column) = (Math.Min(top.Row, BookWriter.Rows - 1), Math.Min(top.Column, BookWriter.Columns - 1));
                Output.U16(row).U16(row).U16(column).U16(column).F64(across).F64(down);
                Output.U16(pane == null ? 0 : Math.Min(corner.Column, BookWriter.Columns - 1)).U16(pane == null ? 0 : Math.Min(corner.Row, BookWriter.Rows - 1)).End();
                if (Child(view, "selection") != null)
                    Selections(view, across == 0 && down == 0 ? [3] : [.. Children(view, "selection").Select(s => PaneOf(s, "pane")).Distinct()]);
                if (Flag(whole, "includePrintSettings", true))
                {
                    Breaks(Rt.HorizontalPageBreaks, Child(view, "rowBreaks"), 1026, BookWriter.Rows - 1, BookWriter.Columns - 1);
                    Breaks(Rt.VerticalPageBreaks, Child(view, "colBreaks"), 255, BookWriter.Columns - 1, BookWriter.Rows - 1);
                    PageSettings(options, Child(view, "headerFooter"), Child(view, "pageMargins") ?? new XElement("pageMargins"), Child(view, "pageSetup"), number);
                }
                if (filter != null && RangeRef.TryParse(Text(filter, "ref") ?? "", out var range) && range.LastRow < BookWriter.Rows && range.LastColumn < BookWriter.Columns)
                {
                    Output.Record(Rt.AutoFilterInfo, range.LastColumn - range.Column + 1);
                    foreach (var one in Children(filter, "filterColumn"))
                        FilterRecords(one, range, null, number);
                }
                Output.Record(Rt.UserSViewEnd, 1);
            }
        }

        /// <summary>How many columns, with a part of the last, a width in twentieths of a point covers from a column on: what a window split between cells says in the format.</summary>
        double Across(double twips, int first)
        {
            var columns = 0.0;
            for (var c = first; twips > 0 && c < BookWriter.Columns; c++)
            {
                var width = sheet.ColumnPixels(c) * 15;
                if (width >= twips)
                    return columns + twips / width;
                (twips, columns) = (twips - width, columns + 1);
            }
            return columns;
        }

        double Down(double twips, int first)
        {
            var rows = 0.0;
            for (var r = first; twips > 0 && r < BookWriter.Rows; r++)
            {
                var height = sheet.RowHeight(r) * 20;
                if (height >= twips)
                    return rows + twips / height;
                (twips, rows) = (twips - height, rows + 1);
            }
            return rows;
        }
    }
}
