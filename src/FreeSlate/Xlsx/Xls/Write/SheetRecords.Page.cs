using System.Xml.Linq;

namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    // What a sheet says of its pages: outline, breaks, headers and footers, margins, paper.
    sealed partial class SheetRecords
    {
        void Page()
        {
            var options = Section("printOptions");
            Output.Record(Rt.PrintRowCol, Flag(options, "headings"));
            Output.Record(Rt.PrintGrid, Flag(options, "gridLines"));
            Output.Record(Rt.GridSet, 1);
            Guts();
            DefaultHeight();
            SheetFlags();
            Breaks(Rt.HorizontalPageBreaks, Section("rowBreaks"), 1026, BookWriter.Rows - 1, BookWriter.Columns - 1);
            Breaks(Rt.VerticalPageBreaks, Section("colBreaks"), 255, BookWriter.Columns - 1, BookWriter.Rows - 1);
            PageSettings(options, Section("headerFooter"), Section("pageMargins"), Section("pageSetup"), default);
        }

        /// <summary>The settings of pages a sheet has once and each custom view of it once more.</summary>
        /// <param name="view">The number of the custom view; none for the sheet itself.</param>
        /// <param name="between">Writes what a chart has between its setup and the later headers.</param>
        void PageSettings(XElement? options, XElement? texts, XElement? margins, XElement? setup, Guid view, Action? between = null)
        {
            HeaderText(Rt.Header, Child(texts, "oddHeader"));
            HeaderText(Rt.Footer, Child(texts, "oddFooter"));
            Output.Record(Rt.HCenter, Flag(options, "horizontalCentered"));
            Output.Record(Rt.VCenter, Flag(options, "verticalCentered"));
            double Margin(string name, double usual) => Number(margins, name) is >= 0 and < 49 and { } value ? value : usual;
            // A sheet that says none has those of a new one, which are not those the format takes for granted; Excel writes them, too.
            if (margins != null || view == default)
            {
                Output.Record(Rt.LeftMargin, Margin("left", 0.7));
                Output.Record(Rt.RightMargin, Margin("right", 0.7));
                Output.Record(Rt.TopMargin, Margin("top", owner.book.Culture.Words.PageMargin));
                Output.Record(Rt.BottomMargin, Margin("bottom", owner.book.Culture.Words.PageMargin));
            }
            Printer(setup);
            Setup(setup, Margin("header", 0.3), Margin("footer", 0.3));
            between?.Invoke();
            LaterHeaders(texts, view);
        }

        void HeaderText(ushort type, XElement? text)
        {
            Output.Begin(type);
            if (text is { Value.Length: > 0 })
                Output.Text(Kept(Strings.XString.Decode(text.Value), 255));
            Output.End();
        }

        public static string Cut(string text, int most) => text.Length > most ? text[..most] : text;

        /// <summary>The settings of the printer as its driver keeps them, in the part the page setup names.</summary>
        void Printer(XElement? setup)
        {
            if (RelationshipId(setup) is not { } id || sheet.Part == null || sheet.Workbook.Package.Relationship(sheet.Part, id) is not { External: false } relationship || !owner.Exists(relationship.Target))
                return;
            Output.Begin(Rt.Pls).U16(0).Bytes(owner.Bytes(relationship.Target)).End();
        }

        void Setup(XElement? setup, double header, double footer)
        {
            var orientation = Text(setup, "orientation");
            // Without a setup the paper, the scale and the resolutions say nothing (the flag 4). Excel sets the flag, too, and
            // loses the paper, where the .xlsx says usePrinterDefaults="0" and has no settings of a printer (LibreOffice's do); here it stays.
            var flags = (Text(setup, "pageOrder") == "overThenDown" ? 1 : 0) | (orientation == "portrait" ? 2 : 0) | (setup == null ? 4 : 0)
                | (Flag(setup, "blackAndWhite") ? 8 : 0) | (Flag(setup, "draft") ? 0x10 : 0) | (Text(setup, "cellComments") is "asDisplayed" or "atEnd" ? 0x20 : 0)
                | (setup != null && orientation is null or "default" ? 0x40 : 0) | (Flag(setup, "useFirstPageNumber") ? 0x80 : 0) | (Text(setup, "cellComments") == "atEnd" ? 0x200 : 0)
                | (Text(setup, "errors") switch { "blank" => 1, "dash" => 2, "NA" => 3, _ => 0 }) << 10;
            Output.Begin(Rt.Setup).U16(Whole(setup, "paperSize", 0, 0xFFFF) ?? 1).U16(Whole(setup, "scale", 10, 400) ?? 100).U16(Whole(setup, "firstPageNumber", short.MinValue, short.MaxValue) ?? 1);
            Output.U16(Whole(setup, "fitToWidth", 0, 32_767) ?? 1).U16(Whole(setup, "fitToHeight", 0, 32_767) ?? 1).U16(flags);
            // The lower half of numbers such as 4294967293, which stand for a printer's settings such as "draft".
            static int Dots(XElement? setup, string name) => Number(setup, name) is >= 0 and <= uint.MaxValue and { } dots ? (int)((long)dots & 0xFFFF) : 600;
            Output.U16(Dots(setup, "horizontalDpi")).U16(Dots(setup, "verticalDpi")).F64(header).F64(footer).U16(Whole(setup, "copies", 1, 0x7FFF) ?? 1).End();
        }

        /// <summary>The headers and footers of the first and the even pages, and whether they are scaled and stand at the margins, which came with Excel 2007.</summary>
        void LaterHeaders(XElement? texts, Guid view)
        {
            var (even, first) = (Flag(texts, "differentOddEven"), Flag(texts, "differentFirst"));
            // Those that are not in use are kept, too.
            string Of(string name) => Kept(Strings.XString.Decode(Child(texts, name)?.Value ?? ""), 255);
            string[] all = [Of("evenHeader"), Of("evenFooter"), Of("firstHeader"), Of("firstFooter")];
            Guid16(Output.BeginFuture(Rt.HeaderFooter), view);
            Output.U16((even ? 1 : 0) | (first ? 2 : 0) | (Flag(texts, "scaleWithDoc", true) ? 4 : 0) | (Flag(texts, "alignWithMargins", true) ? 8 : 0));
            foreach (var text in all)
                Output.U16(text.Length);
            foreach (var text in all)
            {
                // Each once more with its length.
                if (text.Length > 0)
                    Output.Text(text);
            }
            Output.End();
        }

        /// <summary>How deep the outlines of rows and columns go: the room beside the sheet the buttons take, as the format counts it.</summary>
        void Guts()
        {
            var format = Section("sheetFormatPr");
            static int Room(int level) => level == 0 ? 0 : Math.Min(level, 7) + 1;
            Output.Begin(Rt.Guts).U32(0).U16(Room(Whole(format, "outlineLevelRow", 0, 7) ?? 0)).U16(Room(Whole(format, "outlineLevelCol", 0, 7) ?? 0)).End();
        }

        void DefaultHeight()
        {
            var format = Section("sheetFormatPr");
            Output.Begin(Rt.DefaultRowHeight).U16((Flag(format, "customHeight") ? 1 : 0) | (Flag(format, "zeroHeight") ? 2 : 0) | (Flag(format, "thickTop") ? 4 : 0) | (Flag(format, "thickBottom") ? 8 : 0));
            Output.U16(Twips(Number(format, "defaultRowHeight") ?? 15)).End();
        }

        void SheetFlags()
        {
            var properties = Section("sheetPr");
            var outline = Child(properties, "outlinePr");
            var page = Child(properties, "pageSetUpPr");
            Output.Record(Rt.WsBool, (Flag(page, "autoPageBreaks", true) ? 1 : 0) | (sheet.Kind == SheetKind.Dialog ? 0x10 : 0) | (Flag(outline, "applyStyles") ? 0x20 : 0)
                | (Flag(outline, "summaryBelow", true) ? 0x40 : 0) | (Flag(outline, "summaryRight", true) ? 0x80 : 0) | (Flag(page, "fitToPage") ? 0x100 : 0) | 0x400
                | (Flag(properties, "syncHorizontal") ? 0x1000 : 0) | (Flag(properties, "syncVertical") ? 0x2000 : 0)
                | (Flag(properties, "transitionEvaluation") ? 0x4000 : 0) | (Flag(properties, "transitionEntry") ? 0x8000 : 0));
            if ((Flag(properties, "syncHorizontal") || Flag(properties, "syncVertical")) && CellRef.TryParse(Text(properties, "syncRef") ?? "", out var cell) && cell.Row < BookWriter.Rows && cell.Column < BookWriter.Columns)
                Output.Begin(Rt.Sync).U16(cell.Row).U16(cell.Column).End();
        }

        void Breaks(ushort type, XElement? breaks, int most, int last, int across)
        {
            var places = new SortedDictionary<int, (int From, int To)>();
            foreach (var one in Children(breaks, "brk"))
            {
                // Only the breaks set by hand; Excel finds the others itself.
                if (Flag(one, "man") && Whole(one, "id", 0, int.MaxValue) is { } place && place > 0 && place <= last)
                    places[place] = (Math.Min(across, Whole(one, "min", 0, int.MaxValue) ?? 0), Math.Min(across, Whole(one, "max", 0, int.MaxValue) ?? 0));
            }
            if (places.Count == 0)
                return;
            Output.Begin(type).U16(Math.Min(most, places.Count));
            foreach (var (place, (from, to)) in places.Take(most))
                Output.U16(place).U16(from).U16(Math.Max(from, to));
            Output.End();
        }
    }
}
