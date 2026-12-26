using FreeSlate.Vba;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Painting;

namespace FreeSlate.Xlsx.Vba;

// What charts and their parts take from what a macro copied, and the templates of charts. The clipboard is the user's, so pasting is written from the documentation; templates are measured
// (tpl.bas), but for what would change Excel's settings: the chart it begins with and the kinds of the user's own.

abstract partial class ChartPiece
{
    /// <summary>What was copied as a picture: a picture, cells of which one was taken, objects as they look.</summary>
    protected byte[] CopiedPicture => Excel.Clipping?.Picture ?? throw ExcelErrors.MethodFailed("Paste", Type.Name);

    /// <summary>Has the signs of a line show the picture they are filled with.</summary>
    protected virtual void Mark()
    {
    }

    /// <summary>Fills the piece with what was copied; lines and points get it for their signs.</summary>
    protected void PastePicture()
    {
        var picture = CopiedPicture;
        Mark();
        new FillObject(this, Signs.Count > 0 ? new LookPlaces(Book, _ => [.. Signs.Select(l => l.PlaceIn(Book))]) : FillPlaces).Paint(picture, false);
    }
}

sealed partial class SeriesSetObject
{
    /// <summary>The cells that were copied, as more series or as more points of those there are.</summary>
    VbaValue Paste(VbaArguments a)
    {
        var cells = chart.Excel.Clipping is { IsCut: false, Cells: { } copied } ? copied : throw ExcelErrors.MethodFailed("Paste", "SeriesCollection");
        var (inRows, names, categories) = ((VbaValue)a.Whole(0, -4105), a.Flag(1, false), a.Flag(2, false));
        if (!a.Flag(4, true))
        {
            Call("Extend", cells, inRows, categories);
            return true;
        }
        Call("Add", cells, inRows, names, categories);
        if (categories && a.Flag(3, true) && chart.Chart.Series is [.., { Categories: { } own }] all)
        {
            foreach (var series in all)
                series.Categories = own;
        }
        return true;
    }
}

partial class ChartObject
{
    static void DescribeTemplates(VbaTypeBuilder<ChartObject> t)
    {
        t.Method("ApplyChartTemplate(Filename As String)", (o, a) =>
        {
            var template = o.Excel.ReadTemplate(a, a[0].ToText()) ?? throw DrawingErrors.Failed();
            o.Take(template);
        });
        t.Method("SaveChartTemplate(Filename As String)", (o, a) =>
        {
            var path = o.Excel.TemplatePath(a, a[0].ToText(), true);
            if (!o.Excel.HasFolderOf(path))
                throw ExcelErrors.MethodFailed("SaveChartTemplate", "Chart");
            o.Excel.WriteFile(path, o.Template("SaveChartTemplate").ToArray());
        });
        t.Method("SetDefaultChart(Name)", (o, a) => o.Excel.SetDefaultChart(a, a[0]));
    }

    internal ChartTemplate Template(string member)
    {
        try
        {
            return Chart.ToTemplate();
        }
        catch (InvalidOperationException)
        {
            throw ExcelErrors.MethodFailed(member, "Chart");
        }
    }

    /// <summary>Takes over a template, or says that the chart cannot.</summary>
    internal void Take(ChartTemplate template)
    {
        try
        {
            Chart.Apply(template);
        }
        catch (Exception e) when (e is InvalidOperationException or ArgumentException)
        {
            throw DrawingErrors.Bad();
        }
    }

    /// <summary>Puts in what was copied: cells and the series of another chart as more series, the looks of one alone where the kind of pasting says so, else an object over the chart.</summary>
    async ValueTask PasteAsync(VbaArguments a)
    {
        var clipping = Excel.Clipping ?? throw ExcelErrors.MethodFailed("Paste", "Chart");
        var type = a.Whole(0, -4104);
        if (clipping.Drawings is [{ Kind: DrawingKind.Chart, Chart: { } other }])
        {
            switch (type)
            {
                case -4122:
                    Take(ChartObject.Of(other.Drawing).Template("Paste"));
                    break;
                case -4123 or -4104:
                    foreach (var series in other.Series)
                        Chart.AddCopy(series, type == -4104);
                    break;
                default:
                    throw ExcelErrors.MethodFailed("Paste", "Chart");
            }
            await CalculatedAsync();
            return;
        }
        if (clipping is { Cells: { } cells })
        {
            if (clipping.IsCut)
                throw ExcelErrors.MethodFailed("Paste", "Chart");
            if (Chart.Series.Count == 0)
                Chart.SetData(Reference(cells));
            else
            {
                foreach (var source in ChartSource.Read(cells.Sheet, cells.Area.ToString(), Chart.Kind == ChartKind.Other ? Chart.Series[^1].Kind : Chart.Kind, null).Series)
                    Chart.AddSeries(source.Values, source.Name is { } name ? "=" + name : null, source.Categories ?? Chart.Series[0].Categories, source.Sizes);
            }
            await CalculatedAsync();
            return;
        }
        await clipping.PasteAsync(Canvas, null, false);

        static string Reference(RangeObject range) => Culture.EnUS.SheetName(range.Sheet.Name) + "!" + range.Area.ToString();
    }
}
