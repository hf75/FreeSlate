using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Inclusive, one-based page numbers from a print dialog preset.</summary>
public sealed record PdfPrintPageRange(int First, int Last);

/// <summary>ISO 32000-1, 7.7.2 and 12.2. Inert hints for a viewer or print dialog.
/// A null printer option and an empty page range list leave the decision to the application.</summary>
public sealed record PdfViewerPreferences
{
    public string PageMode { get; init; } = "UseNone";
    public string PageLayout { get; init; } = "SinglePage";
    public bool HideToolbar { get; init; }
    public bool HideMenubar { get; init; }
    public bool HideWindowUI { get; init; }
    public bool FitWindow { get; init; }
    public bool CenterWindow { get; init; }
    public bool DisplayDocTitle { get; init; }
    public string NonFullScreenPageMode { get; init; } = "UseNone";
    public string Direction { get; init; } = "L2R";
    public string ViewArea { get; init; } = "CropBox";
    public string ViewClip { get; init; } = "CropBox";
    public string PrintArea { get; init; } = "CropBox";
    public string PrintClip { get; init; } = "CropBox";
    public string PrintScaling { get; init; } = "AppDefault";
    public string? Duplex { get; init; }
    public bool? PickTrayByPDFSize { get; init; }
    public IReadOnlyList<PdfPrintPageRange> PrintPageRange { get; init; } = [];
    public int? NumCopies { get; init; }
    public bool EnforcePrintScaling { get; init; }
}

/// <summary>12.4.4. DurationSeconds is the effect duration, separate from the page's Dur.
/// DirectionDegrees is counterclockwise from left-to-right, null for a directionless Fly.</summary>
public sealed record PdfPageTransition(string Style, double DurationSeconds, string Dimension,
    string Motion, int? DirectionDegrees, double Scale, bool Opaque);

/// <summary>Rect is expressed in the page's default user space. Page is one-based.</summary>
public sealed record PdfArticleBead(int Index, int Page, IReadOnlyList<double> Rect);

/// <summary>12.4.3. Beads follow reading order across pages. Index is zero-based in Threads.
/// IsClosed reports whether following the next links led back to the first bead.</summary>
public sealed record PdfArticle(int Index, string Title, string Author, string Subject, string Keywords,
    string CreationDate, string ModificationDate, bool IsClosed, IReadOnlyList<PdfArticleBead> Beads)
{
    public int? ObjectNumber { get; init; }
    public int? MetadataObjectNumber { get; init; }
    public IReadOnlyDictionary<string,string> Information { get; init; } =
        System.Collections.ObjectModel.ReadOnlyDictionary<string,string>.Empty;
}

public sealed partial class PdfDocument
{
    public PdfViewerPreferences ViewerPreferences
    {
        get
        {
            ObjectDisposedException.ThrowIf(disposed, this);
            var catalog = file.Catalog;
            var prefs = file.Dictionary(catalog.Get("ViewerPreferences"));
            string Name(string key) => file.Name(prefs?.Get(key));
            bool Flag(string key) => file.Resolve(prefs?.Get(key)) is true;
            string Box(string key) => !file.Suppresses(Pdf20ReadingPolicy.IgnoreLegacyPagePreferences) &&
                Name(key) is "MediaBox" or "BleedBox" or "TrimBox" or "ArtBox"
                ? Name(key) : "CropBox";
            var mode = file.Name(catalog.Get("PageMode"));
            var layout = file.Name(catalog.Get("PageLayout"));
            var duplex = Name("Duplex");
            var copies = file.Num(prefs?.Get("NumCopies"));
            var ranges = file.Array(prefs?.Get("PrintPageRange"));
            var print = new List<PdfPrintPageRange>();
            if (ranges.Length % 2 == 0)
                for (int i = 0; i < ranges.Length; i += 2)
                {
                    double first = file.Num(ranges[i]), last = file.Num(ranges[i + 1]);
                    if (first >= 1 && first <= last && last <= PageCount && first == (int)first && last == (int)last)
                        print.Add(new((int)first, (int)last));
                }
            return new()
            {
                PageMode = mode is "UseOutlines" or "UseThumbs" or "FullScreen" or "UseOC" or "UseAttachments"
                    ? mode : "UseNone",
                PageLayout = layout is "OneColumn" or "TwoColumnLeft" or "TwoColumnRight" or "TwoPageLeft" or "TwoPageRight"
                    ? layout : "SinglePage",
                HideToolbar = Flag("HideToolbar"), HideMenubar = Flag("HideMenubar"), HideWindowUI = Flag("HideWindowUI"),
                FitWindow = Flag("FitWindow"), CenterWindow = Flag("CenterWindow"), DisplayDocTitle = Flag("DisplayDocTitle"),
                NonFullScreenPageMode = Name("NonFullScreenPageMode") switch
                {
                    "UseAttachments" when file.Version == "2.0" => "UseAttachments",
                    "UseOutlines" or "UseThumbs" or "UseOC" => Name("NonFullScreenPageMode"),
                    _ => "UseNone"
                },
                Direction = Name("Direction") == "R2L" ? "R2L" : "L2R",
                ViewArea = Box("ViewArea"), ViewClip = Box("ViewClip"),
                PrintArea = Box("PrintArea"), PrintClip = Box("PrintClip"),
                PrintScaling = Name("PrintScaling") == "None" ? "None" : "AppDefault",
                Duplex = duplex is "Simplex" or "DuplexFlipShortEdge" or "DuplexFlipLongEdge" ? duplex : null,
                PickTrayByPDFSize = file.Resolve(prefs?.Get("PickTrayByPDFSize")) as bool?,
                PrintPageRange = print,
                EnforcePrintScaling = file.Version == "2.0" && Name("PrintScaling") == "None" &&
                    file.Array(prefs?.Get("Enforce")).Any(raw => file.Name(raw) == "PrintScaling"),
                NumCopies = copies is >= 1 and <= int.MaxValue && copies == (int)copies ? (int)copies : null
            };
        }
    }

    public PdfPageTransition? PageTransition(int number)
    {
        if (file.Dictionary(Page(number).Page.Get("Trans")) is not { } d) return null;
        return TransitionParameters(d);
    }

    PdfPageTransition TransitionParameters(Dict d)
    {
        var style = file.Name(d.Get("S"), "R");
        int? direction = file.Resolve(d.Get("Di")) switch
        {
            "None" when style == "Fly" => null,
            90d or 180d when style == "Wipe" => (int)file.Num(d.Get("Di")),
            270d => 270,
            315d when style == "Glitter" => 315,
            _ => 0
        };
        double duration = file.Num(d.Get("D"), 1), scale = file.Num(d.Get("SS"), 1);
        return new(style, duration >= 0 ? duration : 1,
            file.Name(d.Get("Dm")) == "V" ? "V" : "H", file.Name(d.Get("M")) == "O" ? "O" : "I",
            direction, scale >= 0 ? scale : 1, file.Resolve(d.Get("B")) is true);
    }

    public IReadOnlyList<PdfArticle> Articles
    {
        get
        {
            ObjectDisposedException.ThrowIf(disposed, this);
            var threads = file.Array(file.Catalog.Get("Threads"));
            var result = new List<PdfArticle>();
            int remaining = PacketLimit;
            var information = new Dictionary<Dict,IReadOnlyDictionary<string,string>>();
            var seen = new HashSet<Dict>();
            for (int index = 0; index < threads.Length; index++)
            {
                if (file.Dictionary(threads[index]) is not { } thread || !seen.Add(thread)) continue;
                var info = file.Dictionary(thread.Get("I"));
                IReadOnlyDictionary<string,string> values =
                    System.Collections.ObjectModel.ReadOnlyDictionary<string,string>.Empty;
                if (info != null && !information.TryGetValue(info,out values!))
                    information[info] = values = InformationEntries(info,ref remaining,"Article");
                string Text(string key) => values.GetValueOrDefault(key,"");
                var first = file.Dictionary(thread.Get("F"));
                var current = first;
                int position = 0;
                var beads = new List<PdfArticleBead>();
                // A well-formed thread is circular. Also stop at broken subcycles,
                // repeated references and beads incorrectly shared between articles.
                while (current != null && seen.Add(current))
                {
                    if (seen.Count > 250000) throw new InvalidDataException("PDF article limit.");
                    if (file.Dictionary(current.Get("P")) is { } page && numbers.TryGetValue(page, out int pageNumber) &&
                        file.Array(current.Get("R")) is { Length: 4 } rect && rect.All(v => file.Resolve(v) is double))
                        beads.Add(new(position, pageNumber, file.Numbers(rect)));
                    current = file.Dictionary(current.Get("N"));
                    position++;
                }
                result.Add(new(index, Text("Title"), Text("Author"), Text("Subject"), Text("Keywords"),
                    Text("CreationDate"), Text("ModDate"), position > 0 && current == first, beads)
                {
                    ObjectNumber=thread.Number, Information=values,
                    MetadataObjectNumber=Version == "2.0" && file.Dictionary(thread.Get("Metadata")) is { Stream:not null } d
                        ? d.Number : null
                });
            }
            return result;
        }
    }
}
