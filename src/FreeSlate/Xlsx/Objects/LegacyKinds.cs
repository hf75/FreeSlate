using System.Globalization;
using System.Text;
using FreeSlate.Drawing.Geometry;
using FreeSlate.Html;
using FreeSlate.Metafiles;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Objects;

/// <summary>
/// The 137 outlines the box of a note can have: those macros number up to 137 (MsoAutoShapeType), each with the number it has in files (MSOSPT, o:spt), and the numbers that say its proportions, with
/// how small and how large each can be (all measured: what Excel writes for each number, what it tells of its proportions, and what becomes of 99 and -99 there).
/// </summary>
static class LegacyKinds
{
    /// <summary>An outline.</summary>
    /// <param name="Number">Its number for macros.</param>
    /// <param name="Form">Its number in files.</param>
    public sealed record Kind(int Number, int Form, IReadOnlyList<Proportion> Proportions)
    {
        /// <summary>The name DrawingML has for it.</summary>
        public string Preset => ShapeKinds.Of(Number)!.Preset;
    }

    /// <summary>A number that says a proportion, in 21,600ths of a side or in 65,536ths of a degree.</summary>
    /// <param name="Usual">What it is where the shape says nothing.</param>
    /// <param name="IsTold">Whether macros can read it.</param>
    public readonly record struct Proportion(int Usual, int Least, int Most, bool IsAngle, bool IsTold)
    {
        /// <summary>The number as macros have it: a part of a side, or degrees that count the other way round.</summary>
        public double Told(double number)
        {
            // Half a turn is one to the left, and nothing has no sign (measured).
            const int Half = 180;
            var told = IsAngle ? -number / 65536 : number / 21600;
            return told == Half && IsAngle ? -Half : told + 0.0;
        }

        public int Of(double told) => (int)Math.Round(Math.Clamp(IsAngle ? -told * 65536 : told * 21600, Least, Most));
    }

    /// <summary>The greatest number of a kind a note's box can have.</summary>
    public const int Last = 137;

    // Kind, form, and each proportion: usual, least, most; "a" is an angle, "h" one macros do not see.
    const string Table = """
        1|1; 2|7|5400,0,21600; 3|8|5400,0,10800; 4|4; 5|2|3600,0,10800; 6|10|6326,0,10800; 7|5|10800,0,21600; 8|6; 9|3; 10|9|5400,0,10800; 11|11|5400,0,10800; 12|56;
        13|22|5400,0,10800; 14|16|5400,0,21600; 15|84|2700,0,10800; 16|65|18900,10800,21600; 17|96|17520,15510,17520; 18|23|5400,0,10800; 19|57|2700,0,7200;
        20|95|11796480a 5400,0,10800; 21|74; 22|73; 23|183|5400,2700,10125; 24|184|10800,0,18900; 25|19|-5898240a 0a 0h 21600h 21600h; 26|185|3600,0,10800; 27|186|1800,0,5400;
        28|21|3600,0,10800; 29|85|1800,0,10800; 30|86|1800,0,10800; 31|87|1800,0,5400 10800,3600,18000; 32|88|1800,0,5400 10800,3600,18000; 33|13|16200,0,21600 5400,0,10800;
        34|66|5400,0,21600 5400,0,10800; 35|68|5400,0,21600 5400,0,10800; 36|67|16200,0,21600 5400,0,10800; 37|69|4320,0,10800 5400,0,10800; 38|70|5400,0,10800 4320,0,10800;
        39|76|6480,4320,8640 8640,6480,10800 4320,0,6480; 40|182|6480,6171,8640 8640,6480,10800 6171,0,9257; 41|91|15126,12427,21600 2912,0,6079; 42|101;
        43|89|9257,6171,15428 18514,15429,21600 6171,0,9257; 44|90|9257,7200,15428 18514,15429,21600 7200,0,9257; 45|102|12960,11182,17152 19440,17408,21600 14400,5565,21600;
        46|103|12960,11182,17152 19440,17408,21600 7200,0,16035; 47|104|12960,11182,17152 19440,17408,21600 7200,0,16035;
        48|105|12960,11182,17152 19440,17408,21600 14400,5565,21600; 49|93|16200,3375,21600 5400,0,10800; 50|94|16200,0,21600 5400,0,10800; 51|15|16200,0,21600;
        52|55|16200,0,21600; 53|78|14400,0,18000 5400,0,8100 18000,14400,21600 8100,5400,10800; 54|77|7200,3600,21600 5400,0,8100 3600,0,7200 8100,5400,10800;
        55|79|7200,3600,21600 5400,0,8100 3600,0,7200 8100,5400,10800; 56|80|14400,0,18000 5400,0,8100 18000,14400,21600 8100,5400,10800;
        57|81|5400,2700,10800 5400,0,8100 2700,0,5400 8100,5400,10800; 58|82|5400,2700,10800 5400,0,8100 2700,0,5400 8100,5400,10800;
        59|83|5400,2700,8100 8100,5400,9450 2700,0,5400 9450,8100,10800; 60|99|-11796480a 0a 5400,0,10800; 61|109; 62|176|2700h; 63|110; 64|111; 65|112; 66|113; 67|114; 68|115;
        69|116; 70|117; 71|118; 72|119; 73|120; 74|177; 75|121; 76|122; 77|123; 78|124; 79|125; 80|126; 81|127; 82|128; 83|130; 84|135; 85|131; 86|132; 87|133; 88|134; 89|71;
        90|72; 91|187|8100,0,10800; 92|12; 93|58|2538,0,10800; 94|59|2700,0,10800; 95|92|2700,0,10800; 96|60|2700,0,10800; 97|54|5400,2700,8100 18900,14400,21600;
        98|53|5400,2700,8100 2700,0,7200; 99|108|5400,2700,8096 16200,12600,18900 2700,675,5400; 100|107|5400,2700,8096 5400,2700,9000 18900,16200,20925; 101|97|2700,0,5400;
        102|98|2700,0,5400; 103|64|2809,0,4459 10800,8640,12960; 104|188|1404,0,2229 10800,8640,12960; 105|61|1350 25920; 106|62|1350 25920; 107|63|1350 25920;
        108|106|1350 25920; 109|180|-1800 24300 -1800 4050; 110|47|-8280 24300 -1800 4050; 111|48|-10080 24300 -3600 4050 -1800 4050;
        112|49|23400 24400 25200 21600 25200 4050 23400 4050; 113|179|-1800 24300 -1800 4050; 114|44|-8280 24300 -1800 4050; 115|45|-10080 24300 -3600 4050 -1800 4050;
        116|46|23400 24400 25200 21600 25200 4050 23400 4050; 117|178|-1800 24300 -1800 4050; 118|41|-8280 24300 -1800 4050; 119|42|-10080 24300 -3600 4050 -1800 4050;
        120|43|23400 24400 25200 21600 25200 4050 23400 4050; 121|181|-1800 24300 -1800 4050; 122|50|-8280 24300 -1800 4050; 123|51|-10080 24300 -3600 4050 -1800 4050;
        124|52|23400 24400 25200 21600 25200 4050 23400 4050; 125|189|1350,0,5400; 126|190|1350,0,5400; 127|191|1350,0,5400; 128|192|1350,0,5400; 129|194|1350,0,5400;
        130|193|1350,0,5400; 131|196|1350,0,5400; 132|195|1350,0,5400; 133|197|1350,0,5400; 134|198|1350,0,5400; 135|199|1350,0,5400; 136|200|1350,0,5400; 137|17|1800,0,9000
        """;

    static readonly Lazy<Kind[]> All = new(() => [.. Table.Split(';', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries).Select(entry =>
    {
        var parts = entry.Split('|');
        static int Number(string text) => int.Parse(text, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture);
        return new Kind(Number(parts[0]), Number(parts[1]), parts.Length < 3 ? [] : [.. parts[2].Split(' ').Select(p =>
        {
            var sides = p.TrimEnd('a', 'h').Split(',');
            return new Proportion(Number(sides[0]), sides.Length > 1 ? Number(sides[1]) : int.MinValue, sides.Length > 1 ? Number(sides[2]) : int.MaxValue, p.EndsWith('a'), !p.EndsWith('h'));
        })]);
    })]);

    /// <summary>The outline of a number for macros; null for one the box of a note cannot have.</summary>
    public static Kind? Of(int number) => number is >= 1 and <= Last ? All.Value[number - 1] : null;

    /// <summary>The outline of a name DrawingML has; null for one that came later.</summary>
    public static Kind? Of(string preset) => ShapeKinds.Of(preset) is { Number: var number } ? Of(number) : null;

    /// <summary>The outline of a number of files; a box of text is a rectangle to macros (measured). Null for a form that is none of these.</summary>
    public static Kind? OfForm(int form) => Of(form == Xls.ShapeForms.TextBox ? 1 : Array.FindIndex(All.Value, k => k.Form == form) + 1);

    public static string TypeId(int form) => "_x0000_t" + form.ToString(CultureInfo.InvariantCulture);

    /// <summary>
    /// The type a shape of such an outline names (ECMA-376 Part 4, 14.1.2.20). Excel goes by the number the shape itself has; other programs draw by the path, which is that of DrawingML's shape at its
    /// usual proportions.
    /// </summary>
    public static string Type(Kind kind)
    {
        var form = kind.Form.ToString(CultureInfo.InvariantCulture);
        var type = new StringBuilder("<v:shapetype id=\"").Append(TypeId(kind.Form)).Append("\" coordsize=\"21600,21600\" o:spt=\"").Append(form).Append('"');
        if (kind.Proportions.Count > 0)
            type.Append(" adj=\"").AppendJoin(',', kind.Proportions.Select(p => p.Usual.ToString(CultureInfo.InvariantCulture))).Append('"');
        if (Xls.ArtForms.IsOpen(kind.Form))
            type.Append(" filled=\"f\"");
        return type.Append(" path=\"").Append(Path(kind.Preset)).Append("\"><v:stroke joinstyle=\"miter\"/><v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/></v:shapetype>").ToString();
    }

    static string Path(string preset) => PresetGeometries.Get(preset) is { } definition ? Path(definition) : "m,l,21600r21600,l21600,xe";

    /// <summary>An outline as the path of the older markup, which counts 21,600 units across and as many down.</summary>
    public static string Path(GeometryDefinition definition)
    {
        const int Side = 21600;
        var text = new StringBuilder();
        // Pixels come out of it, and as many are asked for as the path has units.
        foreach (var path in GeometryEvaluator.Evaluate(definition, Side * 9525.0, Side * 9525.0, null).Paths)
        {
            if (path.Fill == "none")
                text.Append("nf");
            if (!path.Stroke)
                text.Append("ns");
            foreach (var piece in PathData.Read(path.Data, Matrix.Identity))
            {
                switch (piece.Kind)
                {
                    case 'M':
                        Point('m', piece.First);
                        break;
                    case 'L':
                        Point('l', piece.First);
                        break;
                    case 'C':
                        Point('c', piece.First);
                        Point(',', piece.Second);
                        Point(',', piece.End);
                        break;
                    default:
                        text.Append('x');
                        break;
                }
            }
            text.Append('e');
        }
        return text.ToString();

        void Point(char before, (double X, double Y) at) => text.Append(before).Append(CultureInfo.InvariantCulture, $"{Math.Round(at.X)},{Math.Round(at.Y)}");
    }
}
