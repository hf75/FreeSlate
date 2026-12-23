using System.Xml.Linq;
using FreeSlate.Xlsx.Printing;

namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    // Charts: a sheet's own, and those that lie on one, whose records are the same.
    sealed partial class SheetRecords
    {
        const ushort PrintSize = 0x0033, ChartInfo = 0x0850;
        const int ChartStream = 0x20;

        /// <summary>
        /// What the list of the sheets says the sheet is: 0 a worksheet (or a dialog), 1 a macro sheet, 2 a chart. It has to
        /// be what the sheet's first record says, or Excel refuses the file.
        /// </summary>
        public int Type => sheet.Kind switch { SheetKind.Macro => 1, SheetKind.Chart when SheetChart != null => 2, _ => 0 };

        string? sheetChart;

        /// <summary>The part of the chart that is the sheet; null for a sheet without one.</summary>
        string? SheetChart => sheetChart ??= PartOf("drawing") is { } drawing && owner.Markup(drawing) is { } root ? owner.ChartIn(drawing, root) : null;

        /// <summary>
        /// A sheet that is a chart ([MS-XLS] 2.1.7.20.1): its first record is of the kind 0x20, what follows is a chart's. One
        /// whose chart cannot be read stays an empty worksheet of the name.
        /// </summary>
        void ChartSheet()
        {
            const int FillsPage = 1;
            if (SheetChart is not { } part || owner.Markup(part) is not { } space)
            {
                if (PartOf("drawing") != null)
                    Lost(CompatibilityProblem.LaterCharts, CompatibilityLoss.Content);
                Worksheet();
                return;
            }
            Beginning(Output, ChartStream);
            Extension();
            Info();
            ChartPage(Section("printOptions"), Section("headerFooter"), Section("pageMargins"), Section("pageSetup"), FillsPage);
            if (Child(Section("sheetProtection"), "nothing") == null && Section("sheetProtection") is { } protection)
                Output.Record(Rt.Protect, Flag(protection, "content"));
            var (width, height) = Sheet(Section("pageMargins"), Section("pageSetup"));
            PivotLink(space);
            Shapes(part, space, width, height);
            var chart = new ChartRecords(owner, part, space, index, Output, alone: true, Whole(View(0), "zoomScale", 10, 400) ?? 100);
            chart.Write(width, height);
            var windows = Math.Max(1, Children(Child(owner.root, "bookViews"), "workbookView").Count());
            for (var i = 0; i < windows; i++)
            {
                const int Selected = 0x200, Shown = 0x400;
                var view = View(i);
                var active = Active(i) == index;
                Output.Begin(Rt.Window2).U16((active || Flag(view, "tabSelected") ? Selected : 0) | (active ? Shown : 0)).Zeros(8).End();
                if (Whole(view, "zoomScale", 10, 400) is { } zoom and not 100)
                {
                    var divisor = (int)System.Numerics.BigInteger.GreatestCommonDivisor(zoom, 100);
                    Output.Begin(Rt.Scl).U16(zoom / divisor).U16(100 / divisor).End();
                }
            }
            if (Text(Section("sheetPr"), "codeName") is { Length: > 0 and <= 31 } codeName)
                Output.Begin(Rt.CodeName).Text(codeName).End();
            chart.Last();
            Output.Record(Rt.Eof);
        }

        /// <summary>How large the chart of a sheet is, in points: the paper without its margins, lying unless the setup says otherwise.</summary>
        (double Width, double Height) Sheet(XElement? margins, XElement? setup)
        {
            const int A4 = 9;
            const double Inch = 25.4, Point = 72, Edge = 2;
            var usual = owner.book.Culture.Words.PageMargin;
            var (across, along) = Paper.Size(Whole(setup, "paperSize", 1, 1000) ?? A4);
            if (Text(setup, "orientation") != "portrait")
                (across, along) = (along, across);
            double Margin(string name, double other) => Number(margins, name) is >= 0 and < 49 and { } value ? value : other;
            return (Math.Max(72, (across / Inch - Margin("left", 0.7) - Margin("right", 0.7)) * Point - Edge), Math.Max(72, (along / Inch - Margin("top", usual) - Margin("bottom", usual)) * Point - Edge));
        }

        /// <summary>The records of a chart that lies on the sheet, from its beginning to its end.</summary>
        /// <param name="width">How wide it is, in points.</param>
        /// <param name="height">How high.</param>
        public byte[] Embedded(string part, XElement space, double width, double height)
        {
            const int AsShown = 3;
            Beginning(Output, ChartStream);
            Info();
            var print = Child(space, "printSettings");
            // The names of the margins are shorter here.
            var margins = Child(print, "pageMargins");
            var named = new XElement("pageMargins", ((string, string)[])[("l", "left"), ("r", "right"), ("t", "top"), ("b", "bottom"), ("header", "header"), ("footer", "footer")] is var names
                ? names.Where(n => margins?.Attribute(n.Item1) != null).Select(n => new XAttribute(n.Item2, Text(margins, n.Item1)!)) : []);
            ChartPage(null, Child(print, "headerFooter"), named, Child(print, "pageSetup"), AsShown);
            Output.Record(Rt.Protect, false);
            PivotLink(space);
            Shapes(part, space, width, height);
            var chart = new ChartRecords(owner, part, space, index, Output);
            chart.Write(width, height);
            chart.Last();
            Output.Record(Rt.Eof);
            return Output.ToArray();
        }

        /// <summary>The pivot table a chart shows, by its name behind that of its workbook and sheet, and whether the chart has buttons for its fields.</summary>
        void PivotLink(XElement space)
        {
            const ushort PivotName = 0x0858, PivotMarks = 0x0859;
            if (Child(Child(space, "pivotSource"), "name")?.Value is not { Length: > 0 and <= 255 } name)
                return;
            Output.Begin(PivotName).U16(PivotName).U16(0).U16(0).ShortText(name, true).End();
            var buttons = Flag(space.Descendants().FirstOrDefault(e => e.Name.LocalName == "dropZonesVisible"), "val");
            Output.Begin(PivotMarks).U16(PivotMarks).U16(0).U16(buttons ? 0 : 1).Zeros(6).End();
        }

        /// <summary>The shapes that lie on a chart, a drawing before the chart itself.</summary>
        void Shapes(string part, XElement space, double width, double height)
        {
            var art = new SheetArt(owner, sheet, index, owner.art);
            art.OnChart(part, space, width, height);
            art.Write(Output);
        }

        /// <summary>Which records of the later versions a chart may have, as Excel says it ([MS-XLS] 2.4.49 ChartFrtInfo).</summary>
        void Info()
        {
            const int Version = 14;
            Output.Begin(ChartInfo).U16(ChartInfo).U16(0).U8(Version).U8(Version);
            (int First, int Last)[] ranges = [(0x0850, 0x085A), (0x0861, 0x0861), (0x086A, 0x086B), (0x089D, 0x08A6)];
            Output.U16(ranges.Length);
            foreach (var (first, last) in ranges)
                Output.U16(first).U16(last);
            Output.End();
        }

        /// <summary>The settings of a chart's page: those of a sheet's, with the size it is printed in.</summary>
        void ChartPage(XElement? options, XElement? texts, XElement? margins, XElement? setup, int size) =>
            PageSettings(options, texts, margins ?? new XElement("pageMargins"), setup, default, () => Output.Record(PrintSize, size));
    }

    int? programVersion;

    /// <summary>The main version of the program that wrote the workbook, as its properties say it: 12 is Office 2007; 0 where nothing does.</summary>
    int ProgramVersion => programVersion ??=
        Exists("/docProps/app.xml") && Child(Root("/docProps/app.xml"), "AppVersion")?.Value is { } version && int.TryParse(version.Split('.')[0], System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out var main) ? main : 0;

    /// <summary>The part of the first chart a drawing shows; null for none that is there, or a newer one, whose element is called alike.</summary>
    string? ChartIn(string drawing, XElement root) =>
        root.Descendants().FirstOrDefault(e => e.Name.LocalName == "chart" && RelationshipId(e) != null) is { } chart && book.Package.Relationship(drawing, RelationshipId(chart)!) is { External: false } relationship && relationship.Is("chart") && Exists(relationship.Target)
            ? relationship.Target : null;
}
