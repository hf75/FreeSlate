using System.Collections.Concurrent;
using System.Text.Json;
using FreeSlate;
using FreeSlate.Skia;
using FreeSlate.Xlsx;
using SkiaSharp;
using XlsxCheck.Checks;

namespace XlsxCheck.View;

/// <summary>
/// Holds the window the engine paints of a sheet (<see cref="SheetWindow"/>) against pictures of Excel's
/// (<see cref="ViewReference"/>), tile by tile: a tile is right where its contents lie on the same pixels, whatever the
/// smoothing of the letters. Along the way every cell and object in sight is looked for where the window says it is.
/// </summary>
public static class ViewCheck
{
    /// <summary>The workbooks the check looks at without a filter: those of the window, and what cells and objects of the print check look like.</summary>
    public static readonly string[] Probes = ["view/", "print/c-", "print/d-", "print/f-", "print/l-", "print/v-"];

    public static readonly int[] Zooms = [100, 75, 130, 200];

    public const int Width = 1200, Height = 700;

    /// <summary>How wide the part of Excel's window that shows the sheet was when its pictures were taken (see ViewReference).</summary>
    const int Whole = 1484;

    const int TileWidth = 64, TileHeight = 20, Reach = 3;

    public sealed record Reference(string Hash, string Excel, string Culture);

    public static string Folder(string name) => Path.Combine(Repo.ArtifactsOf(name), "view");

    public static string PictureOf(string name, int sheet, int zoom) => Path.Combine(Folder(name), $"{sheet}-{zoom}.png");

    static string InfoOf(string name) => Path.Combine(Folder(name), "excel.json");

    public static Reference? Info(string name) => File.Exists(InfoOf(name)) ? JsonSerializer.Deserialize<Reference>(File.ReadAllText(InfoOf(name))) : null;

    public static void Write(string name, Reference info) => File.WriteAllText(InfoOf(name), JsonSerializer.Serialize(info));

    public static int Run(List<string> names, bool list, bool keep)
    {
        var results = new ConcurrentDictionary<string, string>(StringComparer.Ordinal);
        var details = new ConcurrentBag<string>();
        var (all, right, missed, places) = (0, 0, 0, 0);
        Parallel.ForEach(names.Where(n => Info(n) != null), new ParallelOptions { MaxDegreeOfParallelism = Math.Max(1, Environment.ProcessorCount / 2) }, name =>
        {
            using var book = Workbook.Open(Repo.File(name), Repo.Password(name));
            book.Culture = Culture.Get(Info(name)!.Culture);
            var (tiles, good) = (0, 0);
            for (var s = 1; s <= book.Sheets.Count; s++)
                foreach (var zoom in Zooms)
                {
                    var file = PictureOf(name, s, zoom);
                    if (!File.Exists(file))
                        continue;
                    var window = new SheetWindow(book.Sheets[s - 1], Width, Height) { Zoom = zoom };
                    // Excel looks for errors in its spare time: a picture taken before that has no green corners.
                    using (var picture = SKBitmap.Decode(file))
                        book.BackgroundChecking = Checked(picture, Corners(window));
                    var png = Picture(book.Sheets[s - 1], zoom);
                    if (keep)
                        File.WriteAllBytes(Path.ChangeExtension(file, ".ours.png"), png);
                    var (count, fits, off) = Compare(Gray(File.ReadAllBytes(file)), Gray(png));
                    tiles += count;
                    good += fits;
                    if (off.Count > 0)
                        details.Add($"  {name} {book.Sheets[s - 1].Name} {zoom} %: {fits} of {count} tiles right; {string.Join(", ", off.Take(12))}{(off.Count > 12 ? " …" : "")}");
                    var (asked, lost) = Hits(window);
                    Interlocked.Add(ref places, asked);
                    Interlocked.Add(ref missed, lost.Count);
                    foreach (var one in lost.Take(5))
                        details.Add($"  {name} {book.Sheets[s - 1].Name} {zoom} %: {one}");
                }
            Interlocked.Add(ref all, tiles);
            Interlocked.Add(ref right, good);
            results[name] = $"{(good >= tiles * 0.97 ? "ok" : "off")}\t{good}/{tiles}";
        });
        if (results.IsEmpty)
        {
            Console.WriteLine("view: no pictures of Excel's; make them with view-reference");
            return 1;
        }
        foreach (var (name, result) in results.OrderBy(r => r.Key, StringComparer.Ordinal))
            Console.WriteLine($"  {name,-28} {result}");
        if (list)
            foreach (var line in details.Order(StringComparer.Ordinal))
                Console.WriteLine(line);
        Console.WriteLine($"view: {results.Count} workbooks, {right} of {all} tiles as Excel's ({100.0 * right / Math.Max(1, all):0.0} %); {places - missed} of {places} places found again");
        Baseline.Update("view", results);
        return missed > 0 ? 1 : 0;
    }

    /// <summary>
    /// A sheet's window as a picture. Those of Excel's sheets from right to left are the right part of a wider window: what begins at
    /// the window's left end, as the picture behind the cells does, begins further left there.
    /// </summary>
    internal static byte[] Picture(Worksheet sheet, int zoom)
    {
        if (!sheet.View.RightToLeft)
            return SkiaScene.Png(new SheetWindow(sheet, Width, Height) { Zoom = zoom }.Paint());
        using var whole = SKBitmap.Decode(SkiaScene.Png(new SheetWindow(sheet, Whole, Height) { Zoom = zoom }.Paint()));
        using var part = new SKBitmap();
        whole.ExtractSubset(part, SKRectI.Create(Whole - Width, 0, Width, Height));
        using var png = part.Encode(SKEncodedImageFormat.Png, 100);
        return png.ToArray();
    }

    /// <summary>
    /// A pixel each of the cells in a window that fail one of the error checks, green where they are marked: the second one
    /// in, as wide borders cover the first; from the right on a sheet from right to left.
    /// </summary>
    internal static List<(int X, int Y)> Corners(SheetWindow window) =>
        [.. window.Sheet.ErrorMarks(window.Visible).Select(m => window.Bounds(window.Sheet.MergedRange(m.Cell.Row, m.Cell.Column) ?? new RangeRef(m.Cell)))
            .Where(b => b is { Width: > 2, Height: > 2, X: >= 0, Y: >= 0 })
            .Select(b => (Place: b!.Value, In: b is { Width: > 6, Height: > 6 } ? 1 : 0))
            .Select(b => ((int)(window.Sheet.View.RightToLeft ? b.Place.Right - 1 - b.In : b.Place.X + b.In), (int)b.Place.Y + b.In)).Where(p => p.Item1 < Width && p.Item2 < Height)];

    /// <summary>Whether a picture shows one of these corners green.</summary>
    internal static bool Checked(SKBitmap picture, List<(int X, int Y)> corners) =>
        corners.Exists(c => c.X < picture.Width && c.Y < picture.Height && picture.GetPixel(c.X, c.Y) is { Red: < 16, Green: > 112 and < 144, Blue: < 16 });

    /// <summary>Every visible cell and object, asked for at the middle of the place the window gives it.</summary>
    static (int Asked, List<string> Lost) Hits(SheetWindow window)
    {
        var (asked, lost) = (0, new List<string>());
        // Between the members of a group the mouse meets the cells: they are asked for one by one.
        static IEnumerable<SheetDrawing> Alone(SheetDrawing drawing) => drawing.Kind == DrawingKind.Group ? drawing.Members.SelectMany(Alone) : [drawing];
        foreach (var drawing in window.Sheet.Drawings.SelectMany(Alone))
            // In the middle of a group box lies what it holds, or the cells, as in the hole of a shape without a fill.
            if (drawing.Control?.Kind != ControlKind.GroupBox && (drawing.Kind != DrawingKind.Shape || drawing.Look.Filled) && window.Bounds(drawing) is { Width: > 2, Height: > 2 } place && Inside(place))
            {
                asked++;
                if (window.HitTest(place.X + place.Width / 2, place.Y + place.Height / 2) is var hit && hit.Part is WindowPart.Cell or WindowPart.None)
                    lost.Add($"object at {place.X},{place.Y} is {hit.Part} {hit.Cell}");
            }
        var seen = window.Visible;
        for (var r = seen.Row; r <= seen.LastRow; r++)
            for (var c = seen.Column; c <= seen.LastColumn; c++)
                if (window.Bounds(new RangeRef(r, c, r, c)) is { Width: > 1, Height: > 1 } place && Inside(place))
                {
                    asked++;
                    var hit = window.HitTest(place.X + place.Width / 2, place.Y + place.Height / 2);
                    if (hit.Part == WindowPart.Cell && (hit.Cell.Row != r || hit.Cell.Column != c) && window.Sheet.MergedRange(r, c) == null || hit.Part is WindowPart.None or WindowPart.RowHeading or WindowPart.ColumnHeading)
                        lost.Add($"{new CellRef(r, c)} at {place.X},{place.Y} is {hit.Part} {hit.Cell}");
                }
        return (asked, lost);

        // Whether the middle of a place shows: the last columns may be cut off, those of a sheet from right to left at the left.
        bool Inside(WindowRect place) => place.X + place.Width / 2 is var x && x >= 0 && x < window.Width && place.Y + place.Height / 2 < window.Height;
    }

    /// <summary>The brightness of a picture's pixels, a little blurred, so that the smoothing of letters counts less than their places.</summary>
    internal static float[] Gray(byte[] png)
    {
        using var picture = new SKBitmap(new SKImageInfo(Width, Height, SKColorType.Bgra8888, SKAlphaType.Premul));
        using (var canvas = new SKCanvas(picture))
        using (var decoded = SKBitmap.Decode(png))
            canvas.DrawBitmap(decoded, 0, 0);
        var bytes = picture.Bytes;
        var gray = new float[Width * Height];
        for (var i = 0; i < gray.Length; i++)
            gray[i] = 0.114f * bytes[4 * i] + 0.587f * bytes[4 * i + 1] + 0.299f * bytes[4 * i + 2];
        return Blurred(Blurred(gray, 1), Width);

        static float[] Blurred(float[] from, int step)
        {
            var to = new float[from.Length];
            for (var i = 0; i < from.Length; i++)
                to[i] = 0.58f * from[i] + 0.21f * (from[Math.Max(0, i - step)] + from[Math.Min(from.Length - 1, i + step)]);
            return to;
        }
    }

    /// <summary>The tiles with something in them, those of them that lie right, and by how much the others would have to move.</summary>
    /// <param name="places">Where to look; null for the whole window.</param>
    internal static (int Count, int Right, List<string> Off) Compare(float[] excel, float[] ours, List<WindowRect>? places = null)
    {
        var (count, right, off) = (0, 0, new List<string>());
        for (var top = 0; top + TileHeight <= Height; top += TileHeight)
            for (var left = 0; left + TileWidth <= Width; left += TileWidth)
            {
                if (places != null && !places.Exists(p => p.X < left + TileWidth && p.Right > left && p.Y < top + TileHeight && p.Bottom > top))
                    continue;
                var (low, ink) = (255f, 0f);
                for (var y = top; y < top + TileHeight; y++)
                    for (var x = left; x < left + TileWidth; x++)
                    {
                        low = Math.Min(low, Math.Min(excel[y * Width + x], ours[y * Width + x]));
                        ink += 255 - excel[y * Width + x];
                    }
                if (low > 200)
                    continue;
                count++;
                ink = Math.Max(1, ink / (TileWidth * TileHeight));
                var (best, across, down, still) = (float.MaxValue, 0, 0, float.MaxValue);
                for (var dy = -Reach; dy <= Reach; dy++)
                    for (var dx = -Reach; dx <= Reach; dx++)
                    {
                        if (top - dy < 0 || left - dx < 0 || top + TileHeight - dy > Height || left + TileWidth - dx > Width)
                            continue;
                        var sum = 0f;
                        for (var y = top; y < top + TileHeight; y++)
                            for (var x = left; x < left + TileWidth; x++)
                                sum += Math.Abs(excel[y * Width + x] - ours[(y - dy) * Width + x - dx]);
                        sum = sum / (TileWidth * TileHeight) + 0.02f * (Math.Abs(dx) + Math.Abs(dy));
                        if (dx == 0 && dy == 0)
                            still = sum;
                        if (sum < best)
                            (best, across, down) = (sum, dx, dy);
                    }
                // Where one color runs into another no place can be told: what is as bright as Excel's within a level of 255 lies right.
                if (across == 0 && down == 0 && best / ink < 0.55 || still < 1)
                    right++;
                else
                    off.Add(across == 0 && down == 0 ? $"{left},{top} differs by {best / ink:0.00}" : $"{left},{top} by {across},{down}");
            }
        return (count, right, off);
    }
}
