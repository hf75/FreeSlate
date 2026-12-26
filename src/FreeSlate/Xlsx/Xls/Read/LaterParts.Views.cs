using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.IO;

namespace FreeSlate.Xlsx.Xls;

// The workbook's custom views, and what each says of a sheet.
sealed partial class LaterParts
{
    /// <summary>The custom views by their numbers.</summary>
    readonly List<Guid> views = [];

    /// <summary>The workbook the package makes, for what only its columns and rows say.</summary>
    Workbook? finished;

    static Guid Identity(BiffRecord record) => new(record.Bytes(16));

    /// <summary>A number as the markup has it: {0123ABCD-…}.</summary>
    static string Braced(Guid number) => number.ToString("B").ToUpperInvariant();

    /// <summary>
    /// The sheets' own numbers ([MS-XLS] 2.4.241 RRTabId), which stay with a sheet wherever it is moved: custom views and
    /// connections name sheets by them.
    /// </summary>
    void SheetNumbers()
    {
        if (globals.Find(r => r.Type == Rt.RrTabId) is not { } record || Workbook.Element(Main + "sheets") is not { } sheets)
            return;
        record.Position = 0;
        var elements = sheets.Elements().ToList();
        var numbers = new int[Math.Min(record.Length / 2, elements.Count + 1)];
        for (var i = 0; i < numbers.Length; i++)
            numbers[i] = record.U16();
        if (numbers.Length != elements.Count || elements.Count != book.Sheets.Count || numbers.Contains(0) || numbers.Distinct().Count() != numbers.Length)
            return;
        for (var i = 0; i < numbers.Length; i++)
        {
            if (numbers[i] != i + 1)
            {
                elements[i].SetAttributeValue("sheetId", numbers[i]);
                changed = true;
            }
        }
    }

    /// <summary>Whether Excel suggests opening the file for reading, and who keeps it for those who know a password ([MS-XLS] 2.4.118 FileSharing).</summary>
    void Sharing()
    {
        if (globals.Find(r => r.Type == Rt.FileSharing) is not { } record)
            return;
        record.Position = 0;
        var (recommended, password) = (record.U16() != 0, record.U16());
        if (!recommended && password == 0)
            return;
        Put(Workbook, Element("fileSharing", ("readOnlyRecommended", recommended ? true : null), ("userName", password != 0 && record.Remaining >= 3 ? Given(record.XLUnicodeString()) : null),
            ("reservationPassword", password == 0 ? null : password.ToString("X4", CultureInfo.InvariantCulture))), WorkbookOrder);
        changed = true;
    }

    /// <summary>The custom views ([MS-XLS] 2.4.333 UserBView).</summary>
    void Views()
    {
        var all = Element("customWorkbookViews");
        foreach (var record in globals.Where(r => r.Type == Rt.UserBView).Reverse())
        {
            record.Position = 4;
            var active = record.U16();
            record.Skip(2);
            var number = Identity(record);
            var (x, y, width, height, tabs, flags) = (record.I32(), record.I32(), record.I32(), record.I32(), record.U16(), record.U16());
            record.Skip(2);
            var (more, interval) = (record.U16(), record.U16());
            var personal = (more & 1) != 0;
            var updated = (flags & 0x2000) != 0;
            views.Add(number);
            all.Add(Element("customWorkbookView", ("name", record.XLUnicodeString()), ("guid", Braced(number)), ("autoUpdate", Bit(flags, 0x2000)), ("mergeInterval", personal ? interval : null),
                ("changesSavedWin", updated ? Bit(flags, 0x4000) : null), ("onlySync", Bit(flags, 0x8000)), ("personalView", personal ? true : null), ("includePrintSettings", Bit(flags, 0x400, true)),
                ("includeHiddenRowCol", Bit(flags, 0x800, true)), ("maximized", Bit(flags, 0x80)), ("minimized", Bit(more, 2)), ("showHorizontalScroll", Bit(flags, 0x10, true)),
                ("showVerticalScroll", Bit(flags, 0x20, true)), ("showSheetTabs", Bit(flags, 0x40, true)), ("xWindow", Unless(x, 0)), ("yWindow", Unless(y, 0)), ("windowWidth", width),
                ("windowHeight", height), ("tabRatio", Unless(tabs, 600)), ("activeSheetId", active), ("showFormulaBar", Bit(flags, 1, true)), ("showStatusbar", Bit(flags, 2, true)),
                ("showComments", (flags >> 2 & 3) switch { 0 => "commNone", 2 or 3 => "commIndAndComment", _ => null }), ("showObjects", (flags >> 8 & 3) switch { 1 => "placeholders", 2 or 3 => "none", _ => null })));
        }
        if (!all.HasElements)
            return;
        Put(Workbook, all, WorkbookOrder);
        changed = true;
    }

    sealed partial class SheetRecords
    {
        static readonly string[] Panes = ["bottomRight", "topRight", "bottomLeft", "topLeft"];

        static readonly string[] ViewOrder = ["pane", "selection", "rowBreaks", "colBreaks", "pageMargins", "printOptions", "pageSetup", "headerFooter", "autoFilter"];

        /// <summary>How the custom views show the sheet ([MS-XLS] 2.4.334 UserSViewBegin): what stands between its two records is as the sheet has it itself.</summary>
        void CustomViews()
        {
            var all = Element("customSheetViews");
            for (var at = records.Count - 1; at >= 0; at--)
            {
                if (records[at].Type != Rt.UserSViewBegin)
                    continue;
                var end = records.FindIndex(at, r => r.Type == Rt.UserSViewEnd);
                if (end >= 0 && CustomView(records[at], records.GetRange(at + 1, end - at - 1)) is { } view)
                    all.Add(view);
            }
            if (all.HasElements)
                Put(all);
        }

        XElement? CustomView(BiffRecord record, List<BiffRecord> inside)
        {
            record.Position = 0;
            var number = Identity(record);
            if (!owner.views.Contains(number))
                return null;
            record.Skip(4);
            var (scale, color, active, flags) = (record.I32(), record.I32(), record.I32(), record.U32());
            var (row, _, column, _, across, down, right, below) = (record.U16(), record.U16(), record.U16(), record.U16(), record.F64(), record.F64(), record.U16(), record.U16());
            var frozen = (flags & 0x8000) != 0;
            var view = Element("customSheetView", ("guid", Braced(number)), ("scale", Unless(scale, 100)), ("colorId", Unless(color, 64)), ("showPageBreaks", Bit(flags, 1)), ("showFormulas", Bit(flags, 2)),
                ("showGridLines", Bit(flags, 4, true)), ("showRowCol", Bit(flags, 8, true)), ("outlineSymbols", Bit(flags, 0x10, true)), ("zeroValues", Bit(flags, 0x20, true)), ("fitToPage", Bit(flags, 0x400)),
                ("printArea", Bit(flags, 0x800)), ("filter", Bit(flags, 0x2000)), ("showAutoFilter", Bit(flags, 0x4000)), ("hiddenRows", Bit(flags, 0x8_0000)), ("hiddenColumns", Bit(flags, 0x20_0000)),
                ("state", (flags >> 22 & 3) switch { 1 => "hidden", 2 or 3 => "veryHidden", _ => null }), ("filterUnique", Bit(flags, 0x200_0000)),
                ("view", (flags & 0x800_0000) != 0 ? "pageLayout" : (flags & 0x400_0000) != 0 ? "pageBreakPreview" : null), ("showRuler", Bit(flags, 0x2000_0000, true)),
                ("topLeftCell", row + column > 0 ? new CellRef(row, column).ToString() : null));
            if (across > 0 || down > 0)
            {
                // A window split between cells is said in columns and rows here, in twentieths of a point there.
                if (!frozen)
                    (across, down) = (Wide(across, column), High(down, row));
                // Along a side that is not split the record has no cell; the markup has the first one shown.
                view.Add(Element("pane", ("xSplit", across > 0 ? across : null), ("ySplit", down > 0 ? down : null),
                    ("topLeftCell", new CellRef(down > 0 ? below : row, Math.Min(across > 0 ? right : column, (ushort)255)).ToString()),
                    ("activePane", active is >= 0 and < 3 ? Panes[active] : null), ("state", !frozen ? null : (flags & 0x1_0000) != 0 ? "frozen" : "frozenSplit")));
            }
            // The page's records are those of a sheet: what is made of them there is made of them here.
            var page = new XlsSheet { HCenter = (flags & 0x40) != 0, VCenter = (flags & 0x80) != 0, PrintHeadings = (flags & 0x100) != 0, PrintGridlines = (flags & 0x200) != 0 };
            var printed = false;
            XElement? filter = null;
            RangeRef? filtered = null;
            for (var i = 0; i < inside.Count; i++)
            {
                var one = inside[i];
                one.Position = 0;
                switch (one.Type)
                {
                    case Rt.Selection:
                        view.Add(Selection(one));
                        break;
                    case Rt.HorizontalPageBreaks or Rt.VerticalPageBreaks:
                        for (var count = one.U16(); count > 0 && one.Remaining >= 6; count--)
                            (one.Type == Rt.HorizontalPageBreaks ? page.RowBreaks : page.ColumnBreaks).Add((one.U16(), one.U16(), one.U16()));
                        break;
                    case Rt.Header:
                        page.Header = one.Length > 0 ? one.XLUnicodeString() : null;
                        break;
                    case Rt.Footer:
                        page.Footer = one.Length > 0 ? one.XLUnicodeString() : null;
                        break;
                    case Rt.LeftMargin:
                        page.LeftMargin = one.F64();
                        break;
                    case Rt.RightMargin:
                        page.RightMargin = one.F64();
                        break;
                    case Rt.TopMargin:
                        page.TopMargin = one.F64();
                        break;
                    case Rt.BottomMargin:
                        page.BottomMargin = one.F64();
                        break;
                    case Rt.Setup:
                        page.Setup = one.ToArray();
                        printed = true;
                        break;
                    case Rt.HeaderFooter when one.Length >= 38:
                        page.HeaderFooter = one.ToArray();
                        // It names the view it belongs to, where the sheet's own names none.
                        page.HeaderFooter.AsSpan(12, 16).Clear();
                        break;
                    case Rt.AutoFilterInfo when Filtered(number) is { } range:
                        filtered = range;
                        filter = Element("autoFilter", ("ref", range.ToString()));
                        break;
                    case Rt.AutoFilter when filter != null:
                        if (FilterColumn(one, one.U16(), false) is { } column1)
                            PutColumn(filter, column1);
                        break;
                    case Rt.AutoFilter12 when filter != null:
                        if (LaterFilter(inside, i) is { } column2)
                            PutColumn(filter, column2);
                        break;
                }
            }
            foreach (var element in owner.parts.Page(page, index))
            {
                if (printed || element.Name.LocalName == "printOptions")
                    view.Add(element);
            }
            if (filter != null)
                view.Add(filter);
            var ordered = view.Elements().OrderBy(e => Array.IndexOf(ViewOrder, e.Name.LocalName)).ToArray();
            view.RemoveNodes();
            view.Add(ordered);
            return view;
        }

        /// <summary>What is chosen in one of the panes ([MS-XLS] 2.4.248 Selection); A1 alone in the first goes without saying.</summary>
        static XElement? Selection(BiffRecord record)
        {
            var (pane, cell, active) = (record.U8(), new CellRef(record.U16(), record.U16()).ToString(), record.U16());
            var ranges = new List<string>();
            for (var count = record.U16(); count > 0 && record.Remaining >= 6; count--)
            {
                var (row, last, column, lastColumn) = (record.U16(), record.U16(), record.U8(), record.U8());
                ranges.Add(new RangeRef(row, column, Math.Max(row, last), Math.Max(column, lastColumn)).ToString());
            }
            var all = ranges.Count > 0 ? string.Join(' ', ranges) : cell;
            if (pane == 3 && cell == "A1" && all == "A1")
                return null;
            return Element("selection", ("pane", pane < 3 ? Panes[pane] : null), ("activeCell", cell == "A1" ? null : cell), ("activeCellId", Unless(active, 0)), ("sqref", all == "A1" ? null : all));
        }

        /// <summary>
        /// The cells a view filters: Excel keeps them as a hidden name of the sheet that is called after the view's number,
        /// Z_0123ABCD_…_.wvu.FilterData; without it they are those the sheet itself filters.
        /// </summary>
        RangeRef? Filtered(Guid view)
        {
            var name = "Z_" + view.ToString("D").ToUpperInvariant().Replace('-', '_') + "_.wvu.FilterData";
            var names = owner.book.Names.Where(n => n.Sheet == index + 1).ToList();
            if ((names.Find(n => string.Equals(n.Name, name, StringComparison.OrdinalIgnoreCase)) ?? names.Find(n => n.BuiltIn && n.Name is "_FilterDatabase" or "\u000D")) is not { } found)
                return null;
            var text = owner.Decoder.Text(found.Formula, FormulaPlace.Name, index, 0, 0) ?? "";
            return RangeRef.TryParse(text[(text.LastIndexOf('!') + 1)..].Replace("$", ""), out var range) ? range : null;
        }

        Worksheet Finished => (owner.finished ??= FreeSlate.Workbook.Open(owner.before, fonts: owner.parts.Fonts.Locator)).Sheets.First(s => s.Name == Sheet.Name);

        /// <summary>How many twentieths of a point a number of columns with a part of the last is wide, from a column on.</summary>
        double Wide(double columns, int first)
        {
            var (sheet, twips) = (Finished, 0.0);
            for (var c = first; columns > 0 && c < 256; c++, columns--)
                twips += sheet.ColumnPixels(c) * 15 * Math.Min(1, columns);
            return Math.Round(twips);
        }

        double High(double rows, int first)
        {
            var (sheet, twips) = (Finished, 0.0);
            for (var r = first; rows > 0 && r < 65_536; r++, rows--)
                twips += sheet.RowHeight(r) * 20 * Math.Min(1, rows);
            return Math.Round(twips);
        }
    }
}
