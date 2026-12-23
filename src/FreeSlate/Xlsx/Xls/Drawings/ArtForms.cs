using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// The forms of Office Art (MSOSPT, [MS-ODRAW] 2.4.24) as DrawingML has them. Measured with a file that holds every form
/// three times, in wide and in tall shapes: which form Excel 16 writes for it, how its corners join, and how each of its
/// proportions follows from those of Office Art, which count in 21,600ths of the shape's own width or height.
/// </summary>
static class ArtForms
{
    /// <summary>A form: its name in DrawingML, whether its corners are round, the rules of its proportions and the numbers they start from.</summary>
    /// <param name="Rules">
    /// For each proportion how it is made of the shape's numbers l1, l2 …, as parts of a whole; behind a star the side the
    /// number is measured along where DrawingML measures along the shorter one: "1-l1*w" of a right arrow is how long its
    /// head is.
    /// </param>
    public sealed record Form(string Name, bool Round = false, string Rules = "", params int[] Numbers);

    /// <summary>Lines, which have no fill.</summary>
    public static bool IsLine(int form) => form is 20 or (>= 32 and <= 40);

    /// <summary>Forms that are lines more than fields, brackets and arcs: they are filled only where they say so (measured).</summary>
    public static bool IsOpen(int form) => form is 19 or (>= 85 and <= 88) or 185 or 186;

    /// <summary>Texts drawn along a path ("WordArt").</summary>
    public static bool IsWords(int form) => form is (>= 24 and <= 31) or (>= 136 and <= 175);

    public static Form? Of(int form) => forms.GetValueOrDefault(form);

    static readonly Dictionary<int, Form> forms = Table();

    static Dictionary<int, Form> Table()
    {
        var table = new Dictionary<int, Form>
        {
            [1] = new("rect"),
            [2] = new("roundRect", true, "l1", 3600),
            [3] = new("ellipse", true),
            [4] = new("diamond"),
            [5] = new("triangle", false, "l1", 10800),
            [6] = new("rtTriangle"),
            [7] = new("parallelogram", false, "l1*w", 5400),
            [9] = new("hexagon", false, "l1*w 1.1547", 5400),
            [10] = new("octagon", false, "l1", 6326),
            [11] = new("plus", false, "l1", 5400),
            [12] = new("star5"),
            [13] = new("rightArrow", false, "1-2l2 1-l1*w", 16200, 5400),
            [14] = new("rightArrow", false, "1-2l2 1-l1*w", 16200, 5400),
            [15] = new("homePlate", false, "1-l1*w", 16200),
            [16] = new("cube", false, "l1", 5400),
            // Of the balloon of Excel 5.0 only one end of its pointer is told (measured: the other always has the same place).
            [17] = new("wedgeRoundRectCallout", false, "l1-.5 .66667 .16667", 1800),
            [18] = new("star16", false, ".5-l1", 2700),
            [20] = new("line", true),
            [21] = new("plaque", false, "l1", 3600),
            [22] = new("can", true, "l1*h", 5400),
            [32] = new("straightConnector1", true),
            [33] = new("bentConnector2"),
            [34] = new("bentConnector3", false, "l1", 10800),
            [35] = new("bentConnector4", false, "l1 l2", 10800, 10800),
            [36] = new("bentConnector5", false, "l1 l2 l3", 10800, 10800, 10800),
            [37] = new("curvedConnector2", true),
            // Curved ones without numbers of their own come out with their bends at the start (measured).
            [38] = new("curvedConnector3", true, "l1", 0),
            [39] = new("curvedConnector4", true, "l1 l2", 0, 0),
            [40] = new("curvedConnector5", true, "l1 l2 l3", 0, 0, 0),
            [53] = new("ribbon", true, "l2 1-2l1", 5400, 2700),
            [54] = new("ribbon2", true, "1-l2 1-2l1", 5400, 18900),
            [55] = new("chevron", false, "1-l1*w", 16200),
            [56] = new("pentagon"),
            [58] = new("star8", false, ".5-l1", 2538),
            [59] = new("star16", false, ".5-l1", 2700),
            [60] = new("star32", false, ".5-l1", 2700),
            [61] = new("wedgeRectCallout", false, "l1-.5 l2-.5", 1350, 25920),
            [62] = new("wedgeRoundRectCallout", false, "l1-.5 l2-.5 .16667", 1350, 25920),
            [63] = new("wedgeEllipseCallout", false, "l1-.5 l2-.5", 1350, 25920),
            [64] = new("wave", true, "l1 l2-.5", 2809, 10800),
            [65] = new("foldedCorner", true, "1-l1", 18900),
            [66] = new("leftArrow", false, "1-2l2 l1*w", 5400, 5400),
            [67] = new("downArrow", false, "1-2l2 1-l1*h", 16200, 5400),
            [68] = new("upArrow", false, "1-2l2 l1*h", 5400, 5400),
            [69] = new("leftRightArrow", false, "1-2l2 l1*w", 4320, 5400),
            [70] = new("upDownArrow", false, "1-2l1 l2*h", 5400, 4320),
            [71] = new("irregularSeal1"),
            [72] = new("irregularSeal2"),
            [73] = new("lightningBolt"),
            [74] = new("heart"),
            [75] = new("rect"),
            [77] = new("leftArrowCallout", false, "1-2l4*h .5-l2*h l3*w 1-l1", 7200, 5400, 3600, 8100),
            [78] = new("rightArrowCallout", false, "1-2l4*h .5-l2*h 1-l3*w l1", 14400, 5400, 18000, 8100),
            [79] = new("upArrowCallout", false, "1-2l4*w .5-l2*w l3*h 1-l1", 7200, 5400, 3600, 8100),
            [80] = new("downArrowCallout", false, "1-2l4*w .5-l2*w 1-l3*h l1", 14400, 5400, 18000, 8100),
            [81] = new("leftRightArrowCallout", false, "1-2l4*h .5-l2*h l3*w 1-2l1", 5400, 5400, 2700, 8100),
            [82] = new("upDownArrowCallout", false, "1-2l4*w .5-l2*w l3*h 1-2l1", 5400, 5400, 2700, 8100),
            [84] = new("bevel", false, "l1", 2700),
            [85] = new("leftBracket", true, "l1*h", 1800),
            [86] = new("rightBracket", true, "l1*h", 1800),
            [87] = new("leftBrace", true, "l1*h l2", 1800, 10800),
            [88] = new("rightBrace", true, "l1*h l2", 1800, 10800),
            [92] = new("star24", false, ".5-l1", 2700),
            [94] = new("notchedRightArrow", false, "1-2l2 1-l1*w", 16200, 5400),
            [96] = new("smileyFace", true, "l1-.76458", 17520),
            [97] = new("verticalScroll", true, "l1", 2700),
            [98] = new("horizontalScroll", true, "l1", 2700),
            [102] = new("curvedRightArrow", false, "2l2-l1-1*h 1-l1*h 1-l3*w", 12960, 19440, 14400),
            [103] = new("curvedLeftArrow", false, "2l2-l1-1*h 1-l1*h l3*w", 12960, 19440, 7200),
            [104] = new("curvedUpArrow", false, "2l2-l1-1*w 1-l1*w l3*h", 12960, 19440, 7200),
            [105] = new("curvedDownArrow", false, "2l2-l1-1*w 1-l1*w 1-l3*h", 12960, 19440, 14400),
            [106] = new("cloudCallout", true, "l1-.5 l2-.5", 1350, 25920),
            [107] = new("ellipseRibbon", true, "l2 1-2l1 1-l3", 5400, 5400, 18900),
            [108] = new("ellipseRibbon2", true, "1-l2 1-2l1 l3", 5400, 16200, 2700),
            [183] = new("sun", false, "l1", 5400),
            [184] = new("moon", false, "l1", 10800),
            [185] = new("bracketPair", true, "l1", 3600),
            [186] = new("bracePair", true, "l1", 1800),
            [187] = new("star4", false, ".5-l1", 8100),
            [188] = new("doubleWave", false, "l1 l2-.5", 1404, 10800),
            [202] = new("rect"),
        };
        // Callouts: the ends of their lines from the box's own to the last, down before across.
        string[] kinds = ["callout", "accentCallout", "borderCallout", "accentBorderCallout"];
        for (var i = 0; i < 4; i++)
        {
            table[41 + 3 * i] = new Form(kinds[i] + "1", false, "l4 l3 l2 l1", -8280, 24300, -1800, 4050);
            table[42 + 3 * i] = new Form(kinds[i] + "2", false, "l6 l5 l4 l3 l2 l1", -10080, 24300, -3600, 4050, -1800, 4050);
            table[43 + 3 * i] = new Form(kinds[i] + "3", false, "l8 l7 l6 l5 l4 l3 l2 l1", 23400, 24400, 25200, 21600, 25200, 4050, 23400, 4050);
            // Those whose line leaves at a right angle have no names of their own; the bar beside the text is lost with them (measured).
            table[178 + i] = new Form(kinds[i / 2 * 2] + "1", false, "l4 l3 l2 l1", -1800, 24300, -1800, 4050);
        }
        string[] flow =
        [
            "Process", "Decision", "InputOutput", "PredefinedProcess", "InternalStorage", "Document", "Multidocument", "Terminator", "Preparation",
            "ManualInput", "ManualOperation", "Connector", "PunchedCard", "PunchedTape", "SummingJunction", "Or", "Collate", "Sort", "Extract", "Merge",
            "OfflineStorage", "OnlineStorage", "MagneticTape", "MagneticDisk", "MagneticDrum", "Display", "Delay",
        ];
        for (var i = 0; i < flow.Length; i++)
            table[109 + i] = new Form("flowChart" + flow[i], flow[i] is "Connector" or "SummingJunction" or "Or" or "MagneticDisk" or "MagneticDrum");
        (table[176], table[177]) = (new Form("flowChartAlternateProcess"), new Form("flowChartOffpageConnector"));
        string[] buttons = ["Blank", "Home", "Help", "Information", "ForwardNext", "BackPrevious", "End", "Beginning", "Return", "Document", "Sound", "Movie"];
        for (var i = 0; i < buttons.Length; i++)
            table[189 + i] = new Form("actionButton" + buttons[i]);
        return table;
    }

    /// <summary>The names of the paths texts are drawn along, from form 136, with where their numbers start.</summary>
    static readonly (string Name, string Rules, int[] Numbers)[] words =
    [
        ("Plain", "l1", [10800]), ("Stop", "l1", [4800]), ("Triangle", "l1", [10800]), ("TriangleInverted", "l1", [10800]), ("Chevron", "l1", [5400]),
        ("ChevronInverted", "l1", [16200]), ("RingInside", "l1", [13500]), ("RingOutside", "l1", [13500]), ("ArchUp", "a1", [180 << 16]), ("ArchDown", "a1", [0]),
        ("Circle", "a1", [-11730944]), ("Button", "a1", [180 << 16]), ("ArchUpPour", "a1 p2", [180 << 16, 5400]), ("ArchDownPour", "a1 p2", [0, 5400]),
        ("CirclePour", "a1 p2", [-11730944, 5400]), ("ButtonPour", "a1 p2", [180 << 16, 5400]), ("CurveUp", "l1", [9931]), ("CurveDown", "l1", [9391]),
        ("CascadeUp", "l1", [9600]), ("CascadeDown", "l1", [9600]), ("Wave1", "l1 l2-.5", [2809, 10800]), ("Wave2", "l1 l2-.5", [2809, 10800]),
        ("DoubleWave1", "l1 l2-.5", [1404, 10800]), ("Wave4", "l1 l2-.5", [1404, 10800]), ("Inflate", "l1", [2945]), ("Deflate", "l1", [4050]),
        ("InflateBottom", "l1", [14706]), ("DeflateBottom", "l1", [11475]), ("InflateTop", "l1", [6894]), ("DeflateTop", "l1", [10125]),
        ("DeflateInflate", "l1", [6054]), ("DeflateInflateDeflate", "l1", [6054]), ("FadeRight", "l1", [7200]), ("FadeLeft", "l1", [7200]),
        ("FadeUp", "l1", [7200]), ("FadeDown", "l1", [7200]), ("SlantUp", "l1", [12000]), ("SlantDown", "l1", [9600]), ("CanUp", "l1", [18514]), ("CanDown", "l1", [3086]),
    ];

    /// <summary>The markup of the path a text is drawn along in a shape of a width and height.</summary>
    public static string Words(int form, ArtProperties properties, double width, double height)
    {
        if (form is < 136 or > 175)
            return "<a:prstTxWarp prst=\"textNoShape\"><a:avLst/></a:prstTxWarp>";
        var (name, rules, numbers) = words[form - 136];
        return "<a:prstTxWarp prst=\"text" + name + "\">" + Proportions(rules, numbers, "adj", properties, width, height) + "</a:prstTxWarp>";
    }

    /// <summary>Texts along an arc keep the distances of their characters (measured: only these have "kern").</summary>
    public static bool Kerned(int form) => form is 31 or (>= 144 and <= 147);

    /// <summary>The markup of a form's proportions for a shape of a width and height.</summary>
    public static string Proportions(Form form, ArtProperties properties, double width, double height) =>
        // The one proportion of a connector has a number as if there were more.
        Proportions(form.Rules, form.Numbers, form.Name.Contains("Connector", StringComparison.Ordinal) ? "adj1" : "adj", properties, width, height);

    static string Proportions(string rules, int[] numbers, string single, ArtProperties properties, double width, double height)
    {
        if (rules.Length == 0)
            return "<a:avLst/>";
        var own = new double[numbers.Length];
        for (var i = 0; i < own.Length; i++)
            own[i] = properties[0x147 + i] ?? numbers[i];
        var parts = rules.Split(' ');
        var markup = new StringBuilder("<a:avLst>");
        var hexagon = rules.EndsWith("1.1547", StringComparison.Ordinal);
        for (var i = 0; i < parts.Length; i++)
        {
            markup.Append("<a:gd name=\"").Append(hexagon ? i == 0 ? "adj" : "vf" : parts.Length == 1 ? single : "adj" + (i + 1).ToString(CultureInfo.InvariantCulture)).Append("\" fmla=\"val ");
            markup.Append(Value(parts[i], own, width, height).ToString(CultureInfo.InvariantCulture)).Append("\"/>");
        }
        return markup.Append("</a:avLst>").ToString();
    }

    static long Value(string rule, double[] own, double width, double height)
    {
        // An angle in 65,536ths of a degree of a circle that is drawn as wide and high as the shape: DrawingML has the one
        // it becomes (measured: -179 degrees in a shape 2.5 times as wide as high are 180.40003).
        if (rule[0] == 'a')
        {
            var (sine, cosine) = Math.SinCos(own[rule[1] - '1'] / 65536 * Math.PI / 180);
            var angle = Math.Atan2(sine * Math.Max(height, 1), cosine * Math.Max(width, 1)) / Math.PI * 10800000;
            return (long)Math.Round(angle < 0 ? angle + 21600000 : angle, MidpointRounding.AwayFromZero);
        }
        // How far in the inner of two arcs is.
        if (rule[0] == 'p')
            return (long)Math.Round(own[rule[1] - '1'] / 10800 * 100000, MidpointRounding.AwayFromZero);
        var side = 1.0;
        var shorter = Math.Min(width, height);
        if (rule.IndexOf('*') is > 0 and var star)
        {
            if (shorter > 0)
                side = (rule[star + 1] == 'w' ? width : height) / shorter;
            rule = rule[..star];
        }
        // Terms with their signs: a number, or one of the shape's own, once or twice.
        double sum = 0;
        for (var at = 0; at < rule.Length;)
        {
            var sign = 1;
            if (rule[at] is '-' or '+')
                sign = rule[at++] == '-' ? -1 : 1;
            var start = at;
            while (at < rule.Length && (char.IsAsciiDigit(rule[at]) || rule[at] == '.'))
                at++;
            var factor = at > start ? double.Parse(rule.AsSpan(start, at - start), CultureInfo.InvariantCulture) : 1;
            if (at < rule.Length && rule[at] == 'l')
            {
                factor *= own[rule[at + 1] - '1'] / 21600;
                at += 2;
            }
            sum += sign * factor;
        }
        return (long)Math.Round(Math.Clamp(sum * side * 100000, int.MinValue, int.MaxValue), MidpointRounding.AwayFromZero);
    }
}
