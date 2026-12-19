namespace FreeSlate.Skia;

/// <summary>A rectangular region in points from the top left of the rotated crop.
/// Two adjacent colours are trapped only if both are in this region.</summary>
public sealed record PdfTrapZone(double Left, double Top, double Width, double Height, double? Spread = null);

/// <summary>Local RIP job parameters. Widths are points, relative ink values
/// range from zero to one. The caller supplies plate densities from its press
/// characterization or uses the defaults for an indicative proof. An empty
/// zone list selects the whole sheet. No embedded jobs are run.</summary>
public sealed record PdfTrapJob(double Width)
{
    public double? BlackWidth { get; init; }
    public double BlackThreshold { get; init; } = 0.9;
    public double InkThreshold { get; init; } = 0.1;
    public double InkFraction { get; init; } = 1;
    public IReadOnlyList<PdfTrapZone> Zones { get; init; } = [];
    public IReadOnlyDictionary<string,double> Densities { get; init; } =
        System.Collections.ObjectModel.ReadOnlyDictionary<string,double>.Empty;
}

public static partial class PdfSeparations
{
    // At a solid edge spread the lighter end under the darker end. Ink that
    // both sides already share is retained. Blank paper contains no source
    // colour. Work from immutable inputs to avoid a secondary edge in the
    // next row or a second zone picking up synthetic trap ink.
    static void Trap(List<Plane> planes, PdfTrapJob job, CancellationToken token)
    {
        static void Check(double value, double maximum = 1, bool allowZero = true)
        {
            if (!double.IsFinite(value) || value < 0 || !allowZero && value == 0 || value > maximum)
                throw new ArgumentOutOfRangeException(nameof(job), "Invalid trap parameters.");
        }
        Check(job.Width, 72);
        Check(job.BlackThreshold);
        Check(job.InkThreshold);
        Check(job.InkFraction);
        if (job.BlackWidth is double bw) Check(bw, 72);
        if (job.Zones.Count > 4096) throw new InvalidDataException("Too many trapping zones.");
        var sheet = planes[0].Plate;
        int w = sheet.Width, h = sheet.Height;
        double scale = sheet.Dpi / 72d;
        int Width(double points) => checked((int)Math.Round(points * scale, MidpointRounding.AwayFromZero));
        int black = planes.FindIndex(p => p.Plate.Colorant == "Black");
        double[] density = planes.Select(p =>
            job.Densities.GetValueOrDefault(p.Plate.Colorant, p.Plate.Colorant switch
            {
                "Cyan" => 0.61, "Magenta" => 0.76, "Yellow" => 0.16, "Black" => 1.7, _ => 1.0
            })).ToArray();
        foreach (var value in density) Check(value, 16, false);
        byte[][] output = planes.Select(p => p.Plate.Ink).ToArray();
        byte[][] input = output.Select(p => (byte[])p.Clone()).ToArray();
        int n = input.Length, threshold = Math.Max(1, (int)Math.Ceiling(job.InkThreshold*255));
        int blackLevel = (int)Math.Ceiling(job.BlackThreshold*255);
        long work = 800_000_000;
        int normal = 0, heavy = 0;

        void Boundary(int a, int b, int countA, int countB)
        {
            work -= n;
            if (work < 0) throw new InvalidDataException("Trapping work limit.");
            if ((work & 65535) < n) token.ThrowIfCancellationRequested();
            double change = 0;
            bool expands = false, recedes = false;
            for (int c = 0; c < n; c++)
            {
                int difference = input[c][b] - input[c][a];
                if (difference >= threshold) expands = true;
                if (difference <= -threshold) recedes = true;
                change += density[c] * difference;
            }
            if (!expands || !recedes) return;
            // Resolve density ties deterministically by colour vector,
            // independent of scan order or which way the edge runs.
            if (Math.Abs(change) < 1e-10)
            {
                for (int c = 0; c < n && Math.Abs(change) < 1e-10; c++)
                    change = input[c][b] - input[c][a];
            }
            if (change < 0)
            {
                (a,b) = (b,a);
                countB = countA;
            }
            int amount = input[black][b] >= blackLevel ? heavy : normal;
            int length = Math.Min(amount, countB);
            int step = b-a;
            for (int k = 0, j = b; k < length; k++, j += step)
            {
                work -= n;
                if (work < 0) throw new InvalidDataException("Trapping work limit.");
                // Stop at the next object or paper. Never bridge a narrow gap.
                if (k > 0)
                    for (int c = 0; c < n; c++)
                        if (input[c][j] != input[c][b]) return;
                for (int c = 0; c < n; c++)
                {
                    if (input[c][a] - input[c][b] < threshold) continue;
                    int extra = (int)Math.Round(job.InkFraction * (input[c][a] - input[c][b]));
                    output[c][j] = Math.Max(output[c][j], (byte)(input[c][b] + extra));
                }
            }
        }

        int Pixel(double point, int limit)
            => (int)Math.Clamp(Math.Ceiling(point * scale - 0.5), 0, limit);
        void Region(int left, int top, int right, int bottom, double spread)
        {
            Check(spread, 72);
            normal = Width(spread);
            heavy = Width(job.BlackWidth ?? spread);
            if (normal == 0 && heavy == 0 || left >= right || top >= bottom) return;
            for (int y = top; y < bottom; y++)
            {
                token.ThrowIfCancellationRequested();
                for (int x = left, i = y*w + left; x < right; x++, i++)
                {
                    if (x + 1 < right) Boundary(i, i+1, x-left+1, right-x-1);
                    if (y + 1 < bottom) Boundary(i, i+w, y-top+1, bottom-y-1);
                }
            }
        }
        if (job.Zones.Count == 0) Region(0,0,w,h,job.Width);
        foreach (var zone in job.Zones)
        {
            Check(zone.Width, 10_000_000, false);
            Check(zone.Height, 10_000_000, false);
            Check(Math.Abs(zone.Left), 10_000_000);
            Check(Math.Abs(zone.Top), 10_000_000);
            Region(Pixel(zone.Left,w), Pixel(zone.Top,h), Pixel(zone.Left+zone.Width,w),
                Pixel(zone.Top+zone.Height,h), zone.Spread ?? job.Width);
        }
    }
}
