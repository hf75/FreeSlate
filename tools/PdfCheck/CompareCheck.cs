using System.Text.Json;
using System.Text.Json.Serialization;
using FreeSlate;
using FreeSlate.Skia;

// Two versions of a document: what differs, and the comments that show it.
static class CompareCheck
{
    static readonly JsonSerializerOptions Options = new() { PropertyNameCaseInsensitive = true,UnmappedMemberHandling = JsonUnmappedMemberHandling.Disallow,Converters = { new JsonStringEnumConverter() } };

    internal static bool Apply(PdfEditSession session,EditCheck.Change step)
    {
        if (step.Do != "differences") return false;
        using var other = PdfDocument.Open(step.File!,step.FilePassword ?? "");
        bool before = step.By == 1;
        var comparison = before ? PdfComparison.Of(session.Document,other,step.Compare) : PdfComparison.Of(other,session.Document,step.Compare);
        int count = session.MarkDifferences(comparison,before,step.Text == null ? null : d => d.Kind == PdfDifferenceKind.Moved ? null : step.Text).Count;
        if (step.Most != -1 && step.Most != count) throw new InvalidDataException($"Expected {step.Most} marks, not {count}.");
        return true;
    }

    /// <summary>What two pages look like compared with each other, and a picture of both.</summary>
    internal static int Looks(PdfDocument before,int page,PdfDocument after,int other,string picture,string? resolution)
    {
        var result = resolution == null ? before.CompareLooks(page,after,other) : before.CompareLooks(page,after,other,double.Parse(resolution,System.Globalization.CultureInfo.InvariantCulture));
        File.WriteAllBytes(picture,result.Picture);
        Console.WriteLine(JsonSerializer.Serialize(new { result.Same,Share = Math.Round(result.Share,5),Areas = result.Areas.Select(a => new[] { a.Left,a.Top,a.Left+a.Width,a.Top+a.Height }.Select(v => Math.Round(v,1))) }));
        return 0;
    }

    /// <param name="options">What to compare, as JSON or as a file with it.</param>
    internal static int Compare(PdfDocument before,PdfDocument after,string? options)
    {
        try
        {
            var watch = System.Diagnostics.Stopwatch.StartNew();
            var result = PdfComparison.Of(before,after,options == null ? null : JsonSerializer.Deserialize<PdfComparisonOptions>(File.Exists(options) ? File.ReadAllText(options) : options,Options));
            Console.WriteLine(JsonSerializer.Serialize(new
            {
                result.Same,Milliseconds = watch.ElapsedMilliseconds,
                Pages = result.Pages.Select(p => new { p.Before,p.After,p.Moved,p.Changed }),
                Differences = result.Differences.Select(d => new { Kind = d.Kind.ToString(),Content = d.Content.ToString(),Before = Shown(d.Before),After = Shown(d.After),d.Name,d.Repeated })
            }));
            return 0;
        }
        catch (Exception e) when (e is ArgumentException or InvalidDataException or NotSupportedException or UnauthorizedAccessException or JsonException)
        {
            Console.Error.WriteLine($"{e.GetType().Name}: {e.Message}");
            return 2;
        }

        static object? Shown(PdfDifferencePlace? place) => place == null ? null : new
        {
            place.Page,place.Text,Areas = place.Areas.Select(a => new[] { a.TopLeft,a.TopRight,a.BottomLeft,a.BottomRight }.SelectMany(p => new[] { Math.Round(p.X,2),Math.Round(p.Y,2) })),
            Format = place.Format is not { } f ? null : new { f.Font,Size = Math.Round(f.Size,2),f.Bold,f.Italic,f.Underline,f.StrikeOut,Color = f.Color.ToString("x6") }
        };
    }
}
