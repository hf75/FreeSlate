using FreeSlate.Vba;
using FreeSlate.Xlsx.Charts.Looks;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba
{
    // The types of charts, and what sheets, shapes and the application have of them.

    static partial class ExcelLibrary
    {
        static partial void AddCharts(VbaLibrary l)
        {
            foreach (var type in new[]
            {
                ChartObject.Described, ChartFrameObject.Described, ChartFramesObject.Described, ChartFormatObject.Described, ChartFillObject.Described, ChartColorObject.Described, ChartAreaObject.Described,
                PlotAreaObject.Described, ChartWallObject.Walls, ChartWallObject.Floor, CornersObject.Described, DataTableObject.Described, ChartTitleObject.Described, AxisTitleObject.Described,
                DisplayUnitObject.Described, LegendObject.Described, LegendEntriesObject.Described, LegendEntryObject.Described, LegendKeyObject.Described, AxesObject.Described, AxisObject.Described,
                TickLabelsObject.Described, ChartLineObject.Grid, ChartLineObject.HighLow, ChartLineObject.Drop, ChartLineObject.Series, ChartLineObject.Leader, ChartLineObject.Up, ChartLineObject.Down,
                SeriesSetObject.Shown, SeriesSetObject.Full, SeriesObject.Described, PointsObject.Described, PointObject.Described, DataLabelsObject.Described, DataLabelObject.Described,
                TrendlinesObject.Described, TrendlineObject.Described, ErrorBarsObject.Described, ChartGroupsObject.Described, ChartGroupObject.Described, CategoriesObject.Described, CategoryObject.Described,
                DrawnFontObject.Described, DrawnInteriorObject.Described, DrawnBorderObject.Described, DrawnCharactersObject.Described,
            })
            {
                l.Add(type);
            }
        }
    }

    sealed partial class WorksheetObject
    {
        static partial void AddCharts(VbaTypeBuilder<WorksheetObject> t) => t.Method("ChartObjects([Index]) As Object", (o, a) => ChartFramesObject.Of(o.Sheet, a));
    }

    sealed partial class ShapeObject
    {
        static partial void FindArea(SheetDrawing drawing, ref FormatPlace? place) => place = drawing.Chart?.Look.PlaceIn(drawing.Sheet.Workbook);

        static partial void MakeChart(SheetDrawing drawing, ref VbaObject? chart) => chart = ChartObject.Of(drawing);
    }

    sealed partial class ShapesObject
    {
        // Asked of the shapes in a chart they come to lie on its sheet; only embedded files are refused there (measured).
        static partial void DescribeOthers(VbaTypeBuilder<ShapesObject> t)
        {
            t.Method("AddChart([XlChartType], [Left], [Top], [Width], [Height]) As Shape", (o, a) => o.AddChart(a, 0, false));
            t.Method("AddChart2([Style], [XlChartType], [Left], [Top], [Width], [Height], [NewLayout]) As Shape", (o, a) => o.AddChart(a, 1, true));
            t.Method("AddFormControl(Type As XlFormControl, Left As Long, Top As Long, Width As Long, Height As Long) As Shape", (o, a) =>
                new ShapeObject(o.Sheet.Ground.AddControl(ControlMembers.Kinds.TryGet(a[0], out var kind) ? kind : throw ExcelErrors.Failed(), a[1].ToDouble(), a[2].ToDouble(), a[3].ToDouble(), a[4].ToDouble()).Drawing));
            t.Method("AddOLEObject([ClassType], [Filename], [Link], [DisplayAsIcon], [IconFileName], [IconIndex], [IconLabel], [Left], [Top], [Width], [Height]) As Shape", (o, a) =>
                new ShapeObject(o.Sheet.Canvas == null ? EmbeddedObjects.Made(o.Sheet, o.Excel, a) : throw ExcelErrors.Failed()));
        }

        /// <summary>A chart of the cells that are selected, as the recorder writes it for the commands that insert one.</summary>
        VbaValue AddChart(VbaArguments a, int kind, bool isNew)
        {
            var (type, shape) = !a.Has(kind) || a[kind].ToInt32() == -1 ? (ChartKind.Column, null) : ChartChoices.KindOf(a[kind]) ?? throw ExcelErrors.MethodFailed(isNew ? "AddChart2" : "AddChart", "Shapes");
            double? At(int argument) => a.Has(argument) && !a[argument].IsEmpty ? a[argument].ToDouble() : null;
            var made = ChartMaking.FromSelection(Excel, Sheet.Ground, type, At(kind + 1), At(kind + 2), At(kind + 3), At(kind + 4), isNew);
            if (shape is { } body)
            {
                foreach (var series in made.Chart!.Series)
                    series.Shape = body;
            }
            // A new chart has the usual style of its kind already.
            if (isNew && a.Has(0) && a[0].ToInt32() is >= 1 and var style && style != LookTable.Usual(type))
            {
                made.Chart!.Bare();
                ChartObject.Styled(made.Chart, style);
            }
            // With NewLayout there is a title, and a legend only where several series are to be told apart.
            if (isNew && a.Flag(6, true) && made.Chart is { Series.Count: > 0, HasTitle: false } chart)
                chart.MakeTitle();
            return new ShapeObject(made);
        }
    }

    sealed partial class TextFrameObject
    {
        // Of several shapes there are none (measured: vbaexcel3/05, Several 25); TextFrame2 has a text of all.
        static partial void DescribeCharacters(VbaTypeBuilder<TextFrameObject> t) => t.Method("Characters([Start], [Length]) As Characters", (o, a) =>
            o.Texts.Count > 1 ? throw ExcelErrors.Failed() : DrawnCharactersObject.Of(o, o.Book, o.Texts, a));
    }
}

namespace FreeSlate.Xlsx
{
    using FreeSlate.Xlsx.Vba;

    // What the application does with charts: which is the active one, and where new ones come from.
    public sealed partial class ExcelApplication
    {
        static partial void FindChart(VbaObject? selected, ref VbaObject? chart)
        {
            chart = selected switch
            {
                ChartPiece piece when piece.Sheet == piece.Excel.ActiveSheet => piece.Holder,
                ChartFrameObject frame when frame.Sheet == frame.Excel.ActiveSheet => ChartObject.Of(frame.Drawing),
                OldSet { Sheet.Canvas: { } canvas } drawn when drawn.Sheet.Ground == drawn.Excel.ActiveSheet => ChartObject.Of(canvas.Chart),
                _ => null,
            };
        }

        static partial void MakeSheet(Worksheet sheet, ref VbaObject? made)
        {
            if (sheet.Kind == SheetKind.Chart && sheet.Drawings.Any(d => d.Kind == DrawingKind.Chart))
                made = new ChartSheetObject(sheet);
        }

        /// <summary>Charts.Add and Sheets.Add(Type:=xlChart): a sheet that shows a chart of the cells that are selected.</summary>
        static partial void MakeChartSheet(Workbook book, Worksheet? before, Worksheet? after, bool isChart, ref Worksheet? made)
        {
            if (!isChart || Of(book) is not { } excel)
                return;
            var front = book.ActiveSheet;
            var home = front.HasCells ? front : book.Sheets.FirstOrDefault(s => s.HasCells) ?? throw ExcelErrors.Failed();
            var drawing = ChartMaking.FromSelection(excel, home, ChartKind.Column, 0, 0, null, null, false);
            var sheet = drawing.Chart!.MoveToNewSheet();
            if (before != null || after != null)
                book.MoveSheet(sheet, before, after);
            excel.SelectedObject = null;
            made = sheet;
        }

        /// <summary>Selects a piece of a chart, whose chart is the active one then.</summary>
        internal ValueTask SelectPieceAsync(ChartPiece piece)
        {
            if (piece.Sheet != ActiveSheet)
                throw ExcelErrors.MethodFailed("Select", piece.Type.Name);
            SelectedObject = piece;
            return default;
        }

        /// <summary>A piece of a chart went: where it was selected, the chart's area is now.</summary>
        internal void Leave(ChartPiece piece)
        {
            if (SelectedObject is ChartPiece selected && Equals(selected.Identity, piece.Identity))
                SelectedObject = new ChartAreaObject(piece.Holder);
        }

        /// <summary>Writes one of the host's files.</summary>
        internal void WriteFile(string path, byte[] bytes) => Write(FilesNeeded(), path, bytes);
    }
}
