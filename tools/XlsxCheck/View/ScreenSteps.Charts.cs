using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Rendering;
using FreeSlate.Skia;
using FreeSlate.Xlsx;
using SkiaSharp;

namespace XlsxCheck.View;

sealed partial class ScreenSteps
{
    /// <summary>
    /// The letters of charts in the window: every line that lies stands with its top and its ascent on whole pixels wherever the chart is, and the letters follow each other as
    /// wide as their font makes them, between the pixels.
    /// </summary>
    void ChartLetters()
    {
        using var book = Workbook.Create("Chart");
        var sheet = book.Sheets[0];
        sheet.View = sheet.View with { Headings = false };
        string[] names = ["Tavern", "Water", "Avenue"];
        for (var k = 0; k < names.Length; k++)
            (sheet[1 + k, 0], sheet[1 + k, 1]) = (names[k], 3 + k);
        sheet[0, 1] = "To Avoid";
        sheet.AddChart(ChartKind.Column, "A1:B4", 40.3, 30.45, 300, 200);
        foreach (var zoom in new[] { 75, 100, 130, 200 })
        {
            var texts = Texts(new SheetWindow(sheet, 1200, 700) { Zoom = zoom }.Paint());
            Is($"texts of the chart at {zoom} %", true, texts.Count >= 8);
            Is($"stand on whole pixels at {zoom} %", "", string.Join("; ", texts.Where(t => Math.Abs(t.Baseline - Math.Round(t.Baseline)) > 0.02).Select(t => $"{t.Value} {t.Baseline:0.00}")));
            Is($"and their letters between them at {zoom} %", true, texts.Exists(t => t.Places.Exists(x => Math.Abs(x - Math.Round(x)) > 0.1)));
        }
    }

    /// <summary>The colors between those of a gradient, as Excel's window shows them on shapes and charts (measured in xlsx/view/v-gradients at a tenth, the middle and nine tenths).</summary>
    void Gradients()
    {
        using var book = Workbook.Open(Repo.File("view/v-gradients.xlsx"));
        foreach (var sheet in book.Sheets)
        {
            using var picture = SKBitmap.Decode(SkiaScene.Png(new SheetWindow(sheet, 1200, 700).Paint(), 1));
            foreach (var (name, number, expected) in new[]
            {
                ("black to white", 0, "47,47,47 186,186,186 252,252,252"), ("gray to a darker one", 1, "88,88,88 75,75,75 47,47,47"), ("red to blue", 2, "251,0,47 185,0,186 45,0,252"),
                ("three colors", 3, "52,0,0 255,0,0 255,205,205"), ("black, white, black", 4, "89,89,89 255,255,255 86,86,86"), ("to a translucent color", 5, "64,21,251 214,102,213 254,184,197"),
            })
            {
                var (left, top) = (45 + number % 4 * 290, 29 + number / 4 * 78 + 35);
                var found = new[] { 28, 140, 252 }.Select(x => picture.GetPixel(left + x, top)).ToList();
                var wanted = expected.Split(' ').Select(c => c.Split(',').Select(int.Parse).ToArray()).ToList();
                Is($"{name} on {sheet.Name}", true, found.Zip(wanted).All(p => Math.Abs(p.First.Red - p.Second[0]) <= 3 && Math.Abs(p.First.Green - p.Second[1]) <= 3 && Math.Abs(p.First.Blue - p.Second[2]) <= 3));
            }
        }
    }

    /// <summary>The lying texts of the charts of a scene: their baselines and the places of their letters, in pixels.</summary>
    static List<(string Value, double Baseline, List<double> Places)> Texts(PageScene scene)
    {
        var found = new List<(string, double, List<double>)>();
        Go(scene.Items, SKMatrix.Identity);
        return found;

        void Go(List<SceneItem> items, SKMatrix to)
        {
            foreach (var item in items)
            {
                switch (item)
                {
                    case TransformItem turned:
                        Go(turned.Items, to.PreConcat(Of(turned.Transform)));
                        break;
                    case BoxItem box:
                        Go(box.Items, box.Transform is { } own ? to.PreConcat(Of(own)) : to);
                        break;
                    case MarkupItem markup:
                        Walk(XElement.Parse("<svg xmlns:xlink=\"http://www.w3.org/1999/xlink\">" + markup.Html + "</svg>"), to);
                        break;
                    case IHoldsItems holder:
                        Go(holder.Items, to);
                        break;
                }
            }
        }

        void Walk(XElement holder, SKMatrix to)
        {
            static double Number(string text) => double.Parse(text.Split(' ')[0], CultureInfo.InvariantCulture);
            foreach (var element in holder.Elements())
            {
                var at = element.Attribute("transform") is { } transform ? to.PreConcat(Read(transform.Value)) : to;
                if (element.Name.LocalName != "text")
                    Walk(element, at);
                else if (at.SkewX == 0 && at.SkewY == 0 && element.Attribute("y") is { } y && element.Attribute("x") is { } x && element.Attribute("fill-opacity")?.Value != "0")
                    found.Add((element.Value, at.MapPoint(0, (float)Number(y.Value)).Y, [.. x.Value.Split(' ').Select(one => (double)at.MapPoint((float)Number(one), 0).X)]));
            }
        }

        static SKMatrix Of(FreeSlate.Html.Matrix m) => new((float)m.A, (float)m.C, (float)m.E, (float)m.B, (float)m.D, (float)m.F, 0, 0, 1);

        static SKMatrix Read(string text)
        {
            var all = SKMatrix.Identity;
            foreach (Match one in Regex.Matches(text, @"(\w+)\(([^)]*)\)"))
            {
                var v = one.Groups[2].Value.Split([' ', ','], StringSplitOptions.RemoveEmptyEntries).Select(n => float.Parse(n, CultureInfo.InvariantCulture)).ToArray();
                all = all.PreConcat(one.Groups[1].Value switch
                {
                    "translate" => SKMatrix.CreateTranslation(v[0], v.Length > 1 ? v[1] : 0),
                    "scale" => SKMatrix.CreateScale(v[0], v.Length > 1 ? v[1] : v[0]),
                    "rotate" => SKMatrix.CreateRotationDegrees(v[0], v.Length > 2 ? v[1] : 0, v.Length > 2 ? v[2] : 0),
                    _ => SKMatrix.Identity,
                });
            }
            return all;
        }
    }
}
