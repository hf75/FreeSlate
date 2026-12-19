using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>12.2. Defaults for the receiving print dialog. Empty page ranges
/// select the application default. Presets never issue a print command.</summary>
public sealed record PdfPrintSettings
{
    public string PrintScaling { get; init; } = "AppDefault";
    public string? Duplex { get; init; }
    public bool? PickTrayByPDFSize { get; init; }
    public IReadOnlyList<PdfPrintPageRange> PrintPageRange { get; init; } = [];
    public int NumCopies { get; init; } = 1;
}

public sealed partial class PdfDocument
{
    // Use this option only on the interactive viewer's session. Copy and
    // revision operations work on the original page dictionaries.
    readonly record struct PresentationFrame(PdfPageBox Area, PdfPageBox Clip);
    PresentationFrame? viewerFrame;

    PresentationFrame PreferredFrame(bool print)
    {
        if (file.Suppresses(Pdf20ReadingPolicy.IgnoreLegacyPagePreferences)) return default;
        var settings = file.Dictionary(file.Catalog.Get("ViewerPreferences"));
        PdfPageBox Get(string key) => file.Name(settings?.Get(key)) switch
        {
            "ArtBox" => PdfPageBox.ArtBox, "TrimBox" => PdfPageBox.TrimBox,
            "BleedBox" => PdfPageBox.BleedBox, "MediaBox" => PdfPageBox.MediaBox,
            _ => PdfPageBox.CropBox
        };
        return print ? new(Get("PrintArea"),Get("PrintClip")) : new(Get("ViewArea"),Get("ViewClip"));
    }

    internal void UseViewerFrame()
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        var frame = PreferredFrame(false);
        viewerFrame = frame == default ? null : frame;
    }

    PdfPage PresentedPage(int number, PresentationFrame frame)
    {
        var original = SourcePage(number);
        if (original.Xfa != null || frame == default) return original;
        // A missing trim, bleed or art box must inherit the original crop,
        // even when a wider area was requested for display.
        var area = Boundary(original,frame.Area).Bounds;
        var page = area == null ? original : FramedPage(number,frame.Area);
        if (Boundary(original,frame.Clip).Bounds is not { } clip) return page with { PresentationClip = (0,0,0,0) };
        var coords = new PdfPageCoordinates(page.Transform,72);
        var (a,b) = coords.ToDevice(clip.Left,clip.Bottom);
        var (c,d) = coords.ToDevice(clip.Right,clip.Top);
        double x = Math.Max(0,Math.Min(a,c)), y = Math.Max(0,Math.Min(b,d));
        double r = Math.Min(page.Width,Math.Max(a,c)), t = Math.Min(page.Height,Math.Max(b,d));
        if (x==0 && y==0 && r==page.Width && t==page.Height) return page;
        return page with { PresentationClip = (x,y,Math.Max(x,r),Math.Max(y,t)) };
    }

    /// <summary>Render the requested screen or print area with its independent
    /// clip, layer event and annotation flags. Ordinary ReadPage retains CropBox.</summary>
    public PdfPageResult ReadPreferredPage(int number, bool printing = false)
    {
        CheckExtraction();
        return DisplayPageForUsage(number,printing ? "Print" : "View",preferred:true);
    }

    /// <summary>Initial print dialog values before any interactive edits.</summary>
    public PdfPrintSettings PrintPreset
    {
        get
        {
            var p = ViewerPreferences;
            return new()
            {
                PrintScaling = p.PrintScaling, Duplex = p.Duplex, PickTrayByPDFSize = p.PickTrayByPDFSize,
                NumCopies = p.NumCopies ?? 1, PrintPageRange = p.PrintPageRange.ToArray()
            };
        }
    }

    // Only copy supported print controls to the new catalog. In particular
    // ignore unknown extensions and presentation flags that could hide UI.
    internal Dict PrintPreferences(PdfPrintSettings? options)
    {
        var preset = options ?? PrintPreset;
        if (preset.PrintScaling is not ("None" or "AppDefault") ||
            preset.Duplex is not (null or "Simplex" or "DuplexFlipLongEdge" or "DuplexFlipShortEdge") ||
            preset.NumCopies < 1 || preset.PrintPageRange == null)
            throw new ArgumentException("Invalid PDF print options.",nameof(options));
        bool locked = ViewerPreferences.EnforcePrintScaling;
        if (locked && preset.PrintScaling != "None")
            throw new ArgumentException("This PDF enforces printing without scaling.",nameof(options));
        var settings = new Dict
        {
            ["PrintScaling"] = preset.PrintScaling, ["NumCopies"] = preset.NumCopies
        };
        if (locked) settings["Enforce"] = new object[] { "PrintScaling" };
        if (preset.Duplex != null) settings["Duplex"] = preset.Duplex;
        if (preset.PickTrayByPDFSize is bool size) settings["PickTrayByPDFSize"] = size;
        List<object> ranges = [];
        foreach (var range in preset.PrintPageRange)
        {
            if (range == null || range.First < 1 || range.Last > PageCount || range.First > range.Last)
                throw new ArgumentOutOfRangeException(nameof(options),"Invalid PDF print range.");
            if (ranges.Count >= 1_000_000) throw new InvalidDataException("PDF print range limit.");
            ranges.Add(range.First);
            ranges.Add(range.Last);
        }
        if (ranges.Count != 0) settings["PrintPageRange"] = ranges.ToArray();
        return settings;
    }
}
