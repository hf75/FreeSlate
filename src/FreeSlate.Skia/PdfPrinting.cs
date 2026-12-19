using FreeSlate.Rendering;
using FreeSlate.Html;

namespace FreeSlate.Skia;

/// <summary>Prepare viewer print pages using the permissions of the opened PDF.
/// Limited-quality printing produces a raster-only copy at 144 dpi.</summary>
public static class PdfPrinting
{
    public static void WritePrintCopy(this PdfDocument source, Stream destination) =>
        WritePrintCopy(source,destination,null);

    /// <summary>Carry the selected controls as presets for a receiving
    /// print dialog. Preserve the full document and its one-based ranges.</summary>
    public static void WritePrintCopy(this PdfDocument source, Stream destination, PdfPrintSettings? settings)
    {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(destination);
        Print(source,destination,settings,Enumerable.Range(1,source.PageCount)
            .Select(i=>source.DisplayPageForUsage(i,"Print",preferred:true).Scene));
    }

    /// <summary>Print tiled or n-up pages. FixedPrint watermarks retain their
    /// size in points and align to the individual portion on each sheet.</summary>
    public static void WritePrintSheets(this PdfDocument source,Stream destination,IEnumerable<PdfPrintSheet> sheets)
    {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(destination);
        ArgumentNullException.ThrowIfNull(sheets);
        var preset=source.PrintPreset with { PrintScaling="None",PrintPageRange=[],PickTrayByPDFSize=true };
        Print(source,destination,preset,sheets.Select((sheet,i)=>source.ArrangeForPrint(sheet,i+1)));
    }

    static void Print(PdfDocument source,Stream destination,PdfPrintSettings? settings,IEnumerable<PageScene> scenes)
    {
        var rights = source.AccessRights;
        if (!rights.CanPrint) throw new UnauthorizedAccessException("PDF permissions prohibit printing.");
        var print = source.PrintPreferences(settings);
        var pages = new List<PageScene>();
        long remaining = 128L << 20;
        foreach (var scene in scenes)
        {
            int i=pages.Count+1;
            if (i>100_000) throw new InvalidDataException("PDF print sheet limit.");
            if (rights.CanPrintHighQuality)
            {
                pages.Add(scene);
                continue;
            }
            int width = checked((int)Math.Ceiling(scene.Width * 2));
            int height = checked((int)Math.Ceiling(scene.Height * 2));
            if ((long)width * height > 40_000_000)
                throw new NotSupportedException("PDF print raster pixel limit.");
            var pixels = SkiaScene.Png(scene, 1.5, width, height);
            if ((remaining -= pixels.Length) < 0) throw new NotSupportedException("PDF print raster byte limit.");
            var page = new PageScene { Number = i, Paper = scene.Paper, Width = scene.Width, Height = scene.Height };
            var image = new VectorImage(Matrix.Scale(scene.Width, scene.Height), pixels, false, false, 1);
            page.Items.Add(new VectorCanvas(scene.Width, scene.Height, i, [image]));
            pages.Add(page);
        }
        if (pages.Count==0) throw new ArgumentException("Expected a PDF print sheet.");
        SkiaScene.PrintPages(pages,destination,source.Version == "2.0" ? "2.0" : "1.7",print);
    }
}

public static partial class SkiaScene
{
    internal static void PrintPages(IEnumerable<PageScene> pages, Stream destination, string version,
        global::FreeSlate.Pdf.Dict print) =>
        PdfPages(pages,destination,StaticMetadata(),true,version,null,print:print);
}
