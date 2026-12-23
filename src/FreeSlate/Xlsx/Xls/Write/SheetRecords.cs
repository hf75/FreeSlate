using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    /// <summary>
    /// The records of a sheet, in the order Excel writes them ([MS-XLS] 2.1.7.20.5). Places in the file (of the blocks of
    /// rows, which let a program find a cell) are counted from the sheet's first record and moved when it is known where the
    /// sheet stands.
    /// </summary>
    sealed partial class SheetRecords(BookWriter owner, Worksheet sheet, int index)
    {
        /// <summary>The sheet's records.</summary>
        public readonly BiffWriter Output = new();

        /// <summary>Where the globals name the place of the sheet's first record.</summary>
        public int Listed;

        /// <summary>The places in the sheet's records that name places in the file.</summary>
        readonly List<int> placed = [];
        readonly Dictionary<string, XElement?> sections = [];

        /// <summary>The sheet's place among the workbook's sheets.</summary>
        int Index => index;

        /// <summary>A part of the sheet beside its cells, by the name of its element; null where the sheet has none.</summary>
        XElement? Section(string name)
        {
            if (!sections.TryGetValue(name, out var section))
                sections[name] = section = SheetSections.Find(sheet, name) ?? Kept(name);
            return section;
        }

        IEnumerable<XElement> SectionsOf(string name)
        {
            sheet.Load();
            foreach (var section in sheet.Sections)
            {
                if (section.Name == name && section.Markup is { } markup && SheetMarkup.Parse(markup) is { } element)
                    yield return element;
            }
        }

        /// <summary>An extension of the sheet by the number of its kind.</summary>
        XElement? SheetExtension(string uri) =>
            Children(Section("extLst"), "ext").FirstOrDefault(e => string.Equals(Text(e, "uri"), uri, StringComparison.OrdinalIgnoreCase));

        /// <summary>Whether the sheet is one of those selected in a window of the workbook.</summary>
        public bool IsSelected(int window) => View(window) is { } view && Flag(view, "tabSelected");

        XElement? View(int window) =>
            Children(Section("sheetViews"), "sheetView").FirstOrDefault(v => (Whole(v, "workbookViewId") ?? 0) == window);

        /// <summary>Adds where the sheet stands to every place its records name.</summary>
        public void Move(int offset)
        {
            foreach (var at in placed)
                Output.PutI32(at, Output.I32At(at) + offset);
        }

        public void Write()
        {
            sheet.Load();
            switch (sheet.Kind)
            {
                case SheetKind.Chart:
                    ChartSheet();
                    break;
                default:
                    Worksheet();
                    break;
            }
        }

        void Worksheet()
        {
            Losses();
            var bounds = Used();
            Beginning(Output, sheet.Kind == SheetKind.Macro ? 0x40 : 0x10);
            if (Flag(Child(owner.root, "calcPr"), "fullCalcOnLoad"))
                Output.Record(Rt.Uncalced, 0);
            var widths = IndexRecord(bounds);
            Calculation();
            Page();
            Background();
            Protection();
            Columns(widths);
            Scenarios();
            Filters();
            var dimensions = Output.Begin(Rt.Dimensions);
            if (bounds is { } used)
                dimensions.I32(used.Row).I32(used.LastRow + 1).U16(used.Column).U16(used.LastColumn + 1);
            else
                dimensions.Zeros(12);
            Output.U16(0).End();
            Cells(bounds);
            Drawings();
            Pivots();
            Consolidation();
            Windows();
            CustomViews();
            StandardWidth();
            Merged();
            QueryTables();
            Phonetics();
            Conditions();
            HyperlinkRecords();
            Validations();
            if (Text(Section("sheetPr"), "codeName") is { Length: > 0 and <= 31 } codeName)
                Output.Begin(Rt.CodeName).Text(codeName).End();
            WebPages();
            Watches();
            Extension();
            Features();
            Tables();
            Output.Record(Rt.Eof);
        }

        /// <summary>
        /// The place of a sheet's drawing: the drawing's records (MsoDrawing with Obj and TxO, the shapes of notes among them),
        /// a picture behind the sheet and the notes (Note) follow the cells. What the drawings of all sheets share is written
        /// afterwards (<see cref="DrawingGroup"/>).
        /// </summary>
        partial void Drawings();

        /// <summary>The place of a picture behind the sheet.</summary>
        partial void Background();

        /// <summary>What a sheet says about calculation, which is the workbook's: every sheet repeats it.</summary>
        void Calculation()
        {
            var settings = Child(owner.root, "calcPr");
            Output.Record(Rt.CalcMode, Text(settings, "calcMode") switch { "manual" => 0, "autoNoTable" => 2, _ => 1 });
            Output.Record(Rt.CalcCount, Whole(settings, "iterateCount", 1, 32_767) ?? 100);
            Output.Record(Rt.CalcRefMode, Text(settings, "refMode") == "R1C1" ? 0 : 1);
            Output.Record(Rt.CalcIter, Flag(settings, "iterate"));
            Output.Record(Rt.CalcDelta, Number(settings, "iterateDelta") is >= 0 and { } delta ? delta : 0.001);
            Output.Record(Rt.CalcSaveRecalc, Flag(settings, "calcOnSave", true));
        }
    }
}
