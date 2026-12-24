using System.Globalization;
using FreeSlate.Drawing;

namespace FreeSlate.Rendering;

/// <summary>
/// Gives what a scene holds other colors, in its items as well as in the attributes and definitions HTML writes of them: a page
/// that is drawn in grays, say. Pictures stay as they are (their colors are changed by the effects of their fill, see BlipEffects),
/// and so do the shadows and glows of effects.
/// </summary>
static class SceneColors
{
    /// <summary>A color as a printer without colors shows it: its luminance on the sRGB values (the weights of Rec. 709).</summary>
    public static RgbColor Gray(RgbColor color)
    {
        var y = 0.2126 * color.R + 0.7152 * color.G + 0.0722 * color.B;
        return new RgbColor(y, y, y, color.A);
    }

    /// <summary>Changes the colors of items in place, those of letters by <paramref name="letters"/> where that is given.</summary>
    public static void Change(List<SceneItem> items, Func<RgbColor, RgbColor> color, Func<RgbColor, RgbColor>? letters = null)
    {
        for (var i = 0; i < items.Count; i++)
        {
            items[i] = Changed(items[i], color, letters ?? color);
            if (items[i] is IHoldsItems { Items: { } inner })
                Change(inner, color, letters);
        }
    }

    static SceneItem Changed(SceneItem item, Func<RgbColor, RgbColor> color, Func<RgbColor, RgbColor> letters) => item switch
    {
        RectItem rect => rect with { Color = color(rect.Color) },
        LineItem line => line with { Color = color(line.Color) },
        DashesItem dashes => dashes with { Color = color(dashes.Color) },
        CurveItem curve => curve with { Color = color(curve.Color) },
        PathsItem paths => new PathsItem(paths.Paths.ConvertAll(p => p with { Fill = p.Fill is { } fill ? color(fill) : null, Stroke = p.Stroke is { } stroke ? color(stroke) : null })),
        ShapePathItem path => path with { Fill = Of(path.Fill, color), Outline = Of(path.Outline, color), Attributes = Of(path.Attributes, color), Lead = Of(path.Lead, color) },
        ShapeEllipseItem ellipse => ellipse with { Fill = Of(ellipse.Fill, color), Attributes = Of(ellipse.Attributes, color) },
        ShapeRectItem rect => rect with { Fill = Of(rect.Fill, color), Outline = Of(rect.Outline, color), Attributes = Of(rect.Attributes, color) },
        BackgroundItem ground => ground with { Fill = Of(ground.Fill, color), Defs = Of(ground.Defs, color), Paint = Of(ground.Paint, color) },
        DefsItem defs => new DefsItem(Of(defs.Markup, color)),
        MarkupItem markup => new MarkupItem(Of(markup.Html, color)),
        BoxItem box => box with { Attributes = Of(box.Attributes, color) },
        GroupBoxItem box => box with { Attributes = Of(box.Attributes, color) },
        SvgGroupItem group => group with { Attributes = Of(group.Attributes, color) },
        WrappedItem wrapped => wrapped with { Before = Of(wrapped.Before, color) },
        TextItem text => text with { Color = letters(text.Color), Paint = text.Paint == null ? null : Of(text.Paint, letters) },
        LabelItem label => label with { Color = letters(label.Color) },
        SvgTextItem text => text with { Color = letters(text.Color), Attributes = Of(text.Attributes, letters) },
        GlyphsItem glyphs => glyphs with { Color = letters(glyphs.Color) },
        MathGlyphItem glyph => glyph with { Color = letters(glyph.Color) },
        GlyphRunItem run => run with
        {
            Color = letters(run.Color), FillAttributes = Of(run.FillAttributes, letters), Outline = Of(run.Outline, letters), StrokeAttributes = Of(run.StrokeAttributes, letters),
            Paint = run.Paint == null ? null : Of(run.Paint, letters), PaintAttributes = Of(run.PaintAttributes, letters),
        },
        _ => item,
    };

    static Fill Of(Fill fill, Func<RgbColor, RgbColor> color) => fill switch
    {
        SolidFill solid => new SolidFill(color(solid.Color)),
        GradientFill gradient => gradient with { Stops = gradient.Stops.ConvertAll(s => s with { Color = color(s.Color) }) },
        PatternFill pattern => pattern with { Foreground = color(pattern.Foreground), Background = color(pattern.Background) },
        SlideFill slide => slide with { Fill = Of(slide.Fill, color) },
        _ => fill,
    };

    static Outline? Of(Outline? outline, Func<RgbColor, RgbColor> color) => outline == null ? null : outline with { Fill = Of(outline.Fill, color) };

    /// <summary>The colors in attributes and definitions: six hexadecimal digits after a number sign, but for the name of a definition in url(#...).</summary>
    static string Of(string markup, Func<RgbColor, RgbColor> color)
    {
        System.Text.StringBuilder? changed = null;
        var from = 0;
        for (var i = markup.IndexOf('#', StringComparison.Ordinal); i >= 0; i = markup.IndexOf('#', i + 1))
        {
            if (i > 0 && markup[i - 1] == '(' || i + 7 > markup.Length || i + 7 < markup.Length && char.IsAsciiLetterOrDigit(markup[i + 7])
                || !int.TryParse(markup.AsSpan(i + 1, 6), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out _))
                continue;
            (changed ??= new()).Append(markup, from, i - from).Append(color(RgbColor.FromHex(markup.Substring(i, 7))).ToHex());
            from = i + 7;
        }
        return changed == null ? markup : changed.Append(markup, from, markup.Length - from).ToString();
    }
}
