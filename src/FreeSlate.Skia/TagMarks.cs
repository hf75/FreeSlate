using FreeSlate.Rendering;
using SkiaSharp;

namespace FreeSlate.Skia;

/// <summary>
/// Says in a page's program of a PDF which part of the document what follows belongs to. Skia writes marks only for a document whose structure
/// it is given, which SkiaSharp does not hand on: so where one part ends and the next begins a figure is drawn whose corners hold the number of
/// the part. PdfFile takes the figures out of the file again and marks the content in their place (see Pdf.PageMarks); they are never seen.
/// </summary>
sealed class TagMarks
{
    /// <summary>The parts of the page's program by the numbers of their figures; what comes before the first figure decorates the page.</summary>
    public List<TagKey> Keys { get; } = [TagKey.Decoration];

    readonly Stack<TagKey> open = new();
    int layers;

    TagKey Now => open.Count > 0 ? open.Peek() : TagKey.Decoration;

    /// <summary>An item that begins or ends a part.</summary>
    public void Meet(TagItem item)
    {
        if (item.Key != null)
            open.Push(item.Key);
        else if (open.Count > 0)
            open.Pop();
    }

    /// <summary>
    /// Items drawn on a layer of their own, which is one piece of the page however many parts of the document it shows: the first of them that is
    /// more than decoration stands for all.
    /// </summary>
    public void Enter(List<SceneItem> items, SKCanvas canvas)
    {
        if (layers == 0)
        {
            open.Push(First(items) ?? Now);
            Settle(canvas);
            open.Pop();
        }
        layers++;
    }

    public void Leave() => layers--;

    static TagKey? First(List<SceneItem> items)
    {
        foreach (var item in items)
        {
            if ((item is TagItem { Key: { Owner: not null } key } ? key : item is IHoldsItems held ? First(held.Items) : null) is { } found)
                return found;
        }
        return null;
    }

    /// <summary>Draws the figure of the part that is to be drawn next, where it is another one than the last.</summary>
    public void Settle(SKCanvas canvas)
    {
        if (layers > 0 || Keys[^1] == Now || Keys.Count > Most || !Figure(canvas, Keys.Count))
            return;
        Keys.Add(Now);
    }

    /// <summary>As many parts as the corners of a figure can count.</summary>
    const int Most = (1 << 21) - 2;

    /// <summary>
    /// A figure of four corners far smaller than a dot, which PageMarks knows by the way from the first to the second: from the first corner 5
    /// units to the right and 1 down, then to the third 9 and the number's lowest 7 bits to the right and 3 and its next 7 down, to the last 1
    /// and its highest 7 bits to the right and 131 down. A unit is a power of two that the eight digits Skia writes of a number tell apart there.
    /// </summary>
    static bool Figure(SKCanvas canvas, int number)
    {
        if (canvas.TotalMatrix is not { Persp0: 0, Persp1: 0, Persp2: 1 })
            return false;
        // Where the page shows what is drawn, as near to the origin as it can be: Skia leaves out what lies elsewhere.
        var clip = canvas.LocalClipBounds;
        if (clip.IsEmpty)
            return false;
        var (x, y) = (Within(clip.Left, clip.Right), Within(clip.Top, clip.Bottom));
        var reach = Math.Max(Math.Max(Math.Abs(x), Math.Abs(y)), 4095) + 1;
        if (!float.IsFinite(reach) || reach > 1 << 24)
            return false;
        var unit = MathF.ScaleB(1, (int)MathF.Ceiling(MathF.Log2(reach)) - 20);
        (x, y) = (MathF.Round(x / unit / 8) * unit * 8, MathF.Round(y / unit / 8) * unit * 8);
        using var path = new SKPath();
        path.MoveTo(x, y);
        path.LineTo(x + 5 * unit, y + unit);
        path.LineTo(x + (9 + (number & 127)) * unit, y + (3 + (number >> 7 & 127)) * unit);
        path.LineTo(x + (1 + (number >> 14 & 127)) * unit, y + 131 * unit);
        path.Close();
        using var paint = new SKPaint { Color = SKColors.Black, Style = SKPaintStyle.Fill, IsAntialias = true };
        canvas.DrawPath(path, paint);
        return true;
    }

    static float Within(float from, float to) => Math.Clamp(0, from + (to - from) / 4, to - (to - from) / 4);
}
