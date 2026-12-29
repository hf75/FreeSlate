using System.Runtime.CompilerServices;
using System.Text.RegularExpressions;
using FreeSlate;
using FreeSlate.Metafiles;
using FreeSlate.Rendering;
using FreeSlate.Skia;
using SkiaSharp;

namespace XlsxCheck.Checks;

/// <summary>A page looks the same whenever it is drawn, whatever the program has drawn before and whatever the runtime does meanwhile.</summary>
public sealed partial class SamePictureSteps : SmallSteps
{
    public override string Name => "samepictures";

    static readonly byte[] Red = Png.Encode(2, 2, [.. Enumerable.Repeat<byte[]>([255, 0, 0, 255], 4).SelectMany(p => p)]);

    /// <summary>The first picture is read when it is asked for, as those of a file are, and the memory is cleared meanwhile.</summary>
    static byte[] Cleared()
    {
        GC.Collect();
        return Red;
    }

    /// <summary>A page of 80 by 40 pixels with two red pictures side by side, which only its scene keeps.</summary>
    [MethodImpl(MethodImplOptions.NoInlining)]
    static PageScene Page()
    {
        var owner = new object();
        var scene = new PageScene { Number = 1, Paper = "a4", Width = 60, Height = 30 };
        scene.Items.Add(new ImageItem(Pictures.Keep(owner, "image/png", Cleared), 0, 0, 40, 40));
        scene.Items.Add(new ImageItem(Pictures.Keep(owner, "image/png", Red), 40, 0, 40, 40));
        scene.Keeps = Pictures.Taken(owner);
        return scene;
    }

    static bool Whole(byte[] png)
    {
        using var picture = SKBitmap.Decode(png);
        return new[] { 20, 60 }.All(x => picture.GetPixel(x, 20) == SKColors.Red);
    }

    static byte[] Drawn()
    {
        using var surface = SKSurface.Create(new SKImageInfo(80, 40));
        SkiaScene.Draw(Page(), surface.Canvas);
        using var image = surface.Snapshot();
        using var data = image.Encode(SKEncodedImageFormat.Png, 100);
        return data.ToArray();
    }

    /// <summary>Pages nobody holds any more while they are drawn.</summary>
    void Kept()
    {
        var (html, png, canvas) = (0, 0, 0);
        // At first the runtime holds what a method has until its end. In the code it makes in the background after some hundred calls it
        // does so only as long as that is used.
        for (var t = 0; t < 480; t++)
        {
            html += HtmlScene.Page(Page()).Contains(Pictures.Prefix) ? 1 : 0;
            png += Whole(SkiaScene.Png(Page())) ? 0 : 1;
            canvas += Whole(Drawn()) ? 0 : 1;
            if (t % 40 == 39)
                Thread.Sleep(200);
        }
        Is("pages of HTML with a picture missing", 0, html);
        Is("pictures of a page with a picture missing", 0, png);
        Is("pages on a canvas with a picture missing", 0, canvas);
    }

    /// <summary>A long solid shape with round sides, many of them as far away as each other, whose gradients are numbered on and on.</summary>
    void Sides()
    {
        const string look = "<a:prstGeom prst=\"plaque\"><a:avLst><a:gd name=\"adj\" fmla=\"val 50000\"/></a:avLst></a:prstGeom><a:solidFill><a:srgbClr val=\"FFC000\"/></a:solidFill><a:ln><a:noFill/></a:ln>"
            + "<a:scene3d><a:camera prst=\"legacyPerspectiveTopRight\"/><a:lightRig rig=\"threePt\" dir=\"t\"/></a:scene3d><a:sp3d extrusionH=\"3657600\"/>";
        var file = VariableFontSteps.Slide("<a:p/>", look);
        var orders = new HashSet<string>();
        var (digits, sides) = (0, 0);
        // Until the numbers get a digit more, which changes the order of the names as texts.
        for (var (t, more) = (0, false); t < 400 && !more; t++)
        {
            using var deck = PresentationDocument.Open(file);
            var html = HtmlScene.Page(deck.Scene(0));
            var numbers = Gradient().Matches(html).Select(m => m.Groups[1].Length).ToList();
            more = digits > 0 && numbers.Max() > digits;
            digits = numbers.Max();
            var order = Side().Matches(html).Select(m => m.Groups[1].Value).ToList();
            sides = order.Count;
            orders.Add(string.Join(' ', order));
        }
        Is("sides of the solid shape", true, sides > 20);
        Is("orders its sides are drawn in", 1, orders.Count);
    }

    [GeneratedRegex("<linearGradient id=\"sg(\\d+)\"")]
    private static partial Regex Gradient();

    [GeneratedRegex("<path d=\"([^\"]*)\" fill=\"url\\(#sg")]
    private static partial Regex Side();

    public override void Run(string folder)
    {
        Kept();
        Sides();
    }
}
