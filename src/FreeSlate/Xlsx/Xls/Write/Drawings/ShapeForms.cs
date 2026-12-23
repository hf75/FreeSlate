using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Drawing.Geometry;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// The forms of shapes that Office Art has numbers for ([MS-ODRAW] 2.4.24 MSOSPT), by their names in DrawingML, and how
/// their proportions become the numbers of Office Art, which count in 21,600ths of the shape's width or height where
/// DrawingML mostly counts along the shorter side. Measured: every form in six sizes with its proportions as they are,
/// at 50, 80 and 110 percent. The other forms of DrawingML have no number; Excel writes their outline.
/// </summary>
static class ShapeForms
{
    /// <summary>A form of Office Art.</summary>
    /// <param name="Number">Its number.</param>
    /// <param name="Rules">
    /// For each number of the shape how it is made of the proportions a1, a2 … as parts of a whole; a w or h behind one
    /// says that it counts along the shorter side and is turned into a part of the width or the height.
    /// </param>
    /// <param name="Usual">The numbers a shape has that says none.</param>
    public sealed record Form(int Number, string Rules = "", params int[] Usual)
    {
        /// <summary>What a text along the path starts with where the shape does not say it, in DrawingML's numbers.</summary>
        public int[] Starts { get; init; } = [];
    }

    /// <summary>The number of a property's first proportion.</summary>
    const int Proportions = 0x147;

    /// <summary>The most proportions a shape has.</summary>
    const int Most = 8;

    public const int Freeform = 0, Rectangle = 1, Ellipse = 3, Line = 20, Straight = 32, Picture = 75, Free = 100, Host = 201, TextBox = 202;

    static readonly Dictionary<string, Form> forms = Table();

    /// <summary>The form of a preset; null for one without a number.</summary>
    public static Form? Of(string preset) => forms.GetValueOrDefault(preset);

    static Dictionary<string, Form> Table()
    {
        const string Balloon = ".5+a1 .5+a2", Star = ".5-a1", RightHead = "1-a2w .5-.5a1";
        var table = new Dictionary<string, Form>(StringComparer.Ordinal)
        {
            ["rect"] = new(Rectangle),
            ["roundRect"] = new(2, "a1", 3600),
            ["ellipse"] = new(Ellipse),
            ["diamond"] = new(4),
            ["triangle"] = new(5, "a1", 10800),
            ["rtTriangle"] = new(6),
            ["parallelogram"] = new(7, "a1w", 5400),
            ["hexagon"] = new(9, "a1w", 5400),
            ["octagon"] = new(10, "a1", 6326),
            ["plus"] = new(11, "a1", 5400),
            ["rightArrow"] = new(13, RightHead, 16200, 5400),
            ["homePlate"] = new(15, "1-a1w", 16200),
            ["cube"] = new(16, "a1", 5400),
            ["line"] = new(Line),
            ["plaque"] = new(21, "a1", 3600),
            ["can"] = new(22, "a1h", 5400),
            ["straightConnector1"] = new(Straight),
            ["bentConnector2"] = new(33),
            ["bentConnector3"] = new(34, "a1", 10800),
            ["bentConnector4"] = new(35, "a1 a2", 10800, 10800),
            ["bentConnector5"] = new(36, "a1 a2 a3", 10800, 10800, 10800),
            ["curvedConnector2"] = new(37),
            ["curvedConnector3"] = new(38, "a1", 0),
            ["curvedConnector4"] = new(39, "a1 a2", 0, 0),
            ["curvedConnector5"] = new(40, "a1 a2 a3", 0, 0, 0),
            ["ribbon"] = new(53, ".5-.5a2 a1", 5400, 2700),
            ["ribbon2"] = new(54, ".5-.5a2 1-a1", 5400, 18900),
            ["chevron"] = new(55, "1-a1w", 16200),
            ["pentagon"] = new(56),
            ["star8"] = new(58, Star, 2538),
            ["star16"] = new(59, Star, 2700),
            ["star32"] = new(60, Star, 2700),
            ["wedgeRectCallout"] = new(61, Balloon, 1350, 25920),
            ["wedgeRoundRectCallout"] = new(62, Balloon, 1350, 25920),
            ["wedgeEllipseCallout"] = new(63, Balloon, 1350, 25920),
            ["wave"] = new(64, "a1 .5+a2", 2809, 10800),
            ["foldedCorner"] = new(65, "1-a1", 18900),
            ["leftArrow"] = new(66, "a2w .5-.5a1", 5400, 5400),
            ["downArrow"] = new(67, "1-a2h .5-.5a1", 16200, 5400),
            ["upArrow"] = new(68, "a2h .5-.5a1", 5400, 5400),
            ["leftRightArrow"] = new(69, "a2w .5-.5a1", 4320, 5400),
            ["upDownArrow"] = new(70, ".5-.5a1 a2h", 5400, 4320),
            ["irregularSeal1"] = new(71),
            ["irregularSeal2"] = new(72),
            ["lightningBolt"] = new(73),
            ["leftArrowCallout"] = new(77, "1-a4 .5-a2h a3w .5-.5a1h", 7200, 5400, 3600, 8100),
            ["rightArrowCallout"] = new(78, "a4 .5-a2h 1-a3w .5-.5a1h", 14400, 5400, 18000, 8100),
            ["upArrowCallout"] = new(79, "1-a4 .5-a2w a3h .5-.5a1w", 7200, 5400, 3600, 8100),
            ["downArrowCallout"] = new(80, "a4 .5-a2w 1-a3h .5-.5a1w", 14400, 5400, 18000, 8100),
            ["leftRightArrowCallout"] = new(81, ".5-.5a4 .5-a2h a3w .5-.5a1h", 5400, 5400, 2700, 8100),
            ["upDownArrowCallout"] = new(82, ".5-.5a4 .5-a2w a3h .5-.5a1w", 5400, 5400, 2700, 8100),
            ["bevel"] = new(84, "a1", 2700),
            ["leftBracket"] = new(85, "a1h", 1800),
            ["rightBracket"] = new(86, "a1h", 1800),
            ["leftBrace"] = new(87, "a1h a2", 1800, 10800),
            ["rightBrace"] = new(88, "a1h a2", 1800, 10800),
            ["star24"] = new(92, Star, 2700),
            ["notchedRightArrow"] = new(94, RightHead, 16200, 5400),
            ["smileyFace"] = new(96, ".76458+a1", 17520),
            ["verticalScroll"] = new(97, "a1", 2700),
            ["horizontalScroll"] = new(98, "a1", 2700),
            ["curvedRightArrow"] = new(102, "1-a2h 1-.5a2h+.5a1h 1-a3w", 12960, 19440, 14400),
            ["curvedLeftArrow"] = new(103, "1-a2h 1-.5a2h+.5a1h a3w", 12960, 19440, 7200),
            ["curvedUpArrow"] = new(104, "1-a2w 1-.5a2w+.5a1w a3h", 12960, 19440, 7200),
            ["curvedDownArrow"] = new(105, "1-a2w 1-.5a2w+.5a1w 1-a3h", 12960, 19440, 14400),
            ["cloudCallout"] = new(106, Balloon, 1350, 25920),
            ["ellipseRibbon"] = new(107, ".5-.5a2 a1 1-a3", 5400, 5400, 18900),
            ["ellipseRibbon2"] = new(108, ".5-.5a2 1-a1 a3", 5400, 16200, 2700),
            ["flowChartAlternateProcess"] = new(176),
            ["flowChartOffpageConnector"] = new(177),
            ["sun"] = new(183, "a1", 5400),
            ["moon"] = new(184, "a1", 10800),
            ["bracketPair"] = new(185, "a1", 3600),
            ["bracePair"] = new(186, "a1", 1800),
            ["star4"] = new(187, Star, 8100),
            ["doubleWave"] = new(188, "a1 .5+a2", 1404, 10800),
        };
        // Boxes with a line: their points from the last to the first, across before down.
        string[] boxes = ["callout", "accentCallout", "borderCallout", "accentBorderCallout"];
        for (var i = 0; i < boxes.Length; i++)
        {
            table[boxes[i] + "1"] = new(41 + 3 * i, "a4 a3 a2 a1", -8280, 24300, -1800, 4050);
            table[boxes[i] + "2"] = new(42 + 3 * i, "a6 a5 a4 a3 a2 a1", -10080, 24300, -3600, 4050, -1800, 4050);
            table[boxes[i] + "3"] = new(43 + 3 * i, "a8 a7 a6 a5 a4 a3 a2 a1", 23400, 24400, 25200, 21600, 25200, 4050, 23400, 4050);
        }
        string[] flow =
        [
            "Process", "Decision", "InputOutput", "PredefinedProcess", "InternalStorage", "Document", "Multidocument", "Terminator", "Preparation",
            "ManualInput", "ManualOperation", "Connector", "PunchedCard", "PunchedTape", "SummingJunction", "Or", "Collate", "Sort", "Extract", "Merge",
            "OfflineStorage", "OnlineStorage", "MagneticTape", "MagneticDisk", "MagneticDrum", "Display", "Delay",
        ];
        for (var i = 0; i < flow.Length; i++)
            table["flowChart" + flow[i]] = new(109 + i);
        string[] buttons = ["Blank", "Home", "Help", "Information", "ForwardNext", "BackPrevious", "End", "Beginning", "Return", "Document", "Sound", "Movie"];
        for (var i = 0; i < buttons.Length; i++)
            table["actionButton" + buttons[i]] = new(189 + i);

        // Paths texts are drawn along (WordArt): an angle is t, p how far in the inner of two arcs is.
        void Words(int number, string name, string rules, int[] usual, params int[] starts) => table["text" + name] = new(number, rules, usual) { Starts = starts };
        Words(136, "Plain", "a1", [10800], 50000);
        Words(137, "Stop", "a1", [4800], 25000);
        Words(138, "Triangle", "a1", [10800], 50000);
        Words(139, "TriangleInverted", "a1", [10800], 50000);
        Words(140, "Chevron", "a1", [5400], 25000);
        Words(141, "ChevronInverted", "a1", [16200], 75000);
        Words(142, "RingInside", "a1", [13500], 60000);
        Words(143, "RingOutside", "a1", [13500], 60000);
        const int Half = 180 << 16, Turned = -179 << 16, HalfTurn = 10_800_000;
        Words(144, "ArchUp", "t1", [Half], HalfTurn);
        Words(145, "ArchDown", "t1", [0], 0);
        Words(146, "Circle", "t1", [Turned], HalfTurn);
        Words(147, "Button", "t1", [Half], HalfTurn);
        Words(148, "ArchUpPour", "t1 p2", [Half, 5400], HalfTurn, 50000);
        Words(149, "ArchDownPour", "t1 p2", [0, 5400], 0, 25000);
        Words(150, "CirclePour", "t1 p2", [Turned, 5400], HalfTurn, 50000);
        Words(151, "ButtonPour", "t1 p2", [Half, 5400], HalfTurn, 50000);
        Words(152, "CurveUp", "a1", [9931], 45977);
        Words(153, "CurveDown", "a1", [9391], 45977);
        Words(154, "CascadeUp", "a1", [9600], 44444);
        Words(155, "CascadeDown", "a1", [9600], 44444);
        Words(156, "Wave1", "a1 .5+a2", [2809, 10800], 12500, 0);
        Words(157, "Wave2", "a1 .5+a2", [2809, 10800], 12500, 0);
        Words(158, "DoubleWave1", "a1 .5+a2", [1404, 10800], 6250, 0);
        Words(159, "Wave4", "a1 .5+a2", [1404, 10800], 6250, 0);
        Words(160, "Inflate", "a1", [2945], 18750);
        Words(161, "Deflate", "a1", [4050], 18750);
        Words(162, "InflateBottom", "a1", [14706], 60000);
        Words(163, "DeflateBottom", "a1", [11475], 50000);
        Words(164, "InflateTop", "a1", [6894], 40000);
        Words(165, "DeflateTop", "a1", [10125], 50000);
        Words(166, "DeflateInflate", "a1", [6054], 35000);
        Words(167, "DeflateInflateDeflate", "a1", [6054], 25000);
        Words(168, "FadeRight", "a1", [7200], 33333);
        Words(169, "FadeLeft", "a1", [7200], 33333);
        Words(170, "FadeUp", "a1", [7200], 33333);
        Words(171, "FadeDown", "a1", [7200], 33333);
        Words(172, "SlantUp", "a1", [12000], 55555);
        Words(173, "SlantDown", "a1", [9600], 44445);
        Words(174, "CanUp", "a1", [18514], 85714);
        Words(175, "CanDown", "a1", [3086], 14286);
        return table;
    }

    /// <summary>Sets the numbers of a form's proportions, those that are not as every shape of the form has them.</summary>
    /// <param name="properties">The shape's properties.</param>
    /// <param name="form">Its form.</param>
    /// <param name="preset">The name of the form.</param>
    /// <param name="given">What the shape says of its proportions (a:avLst); null for nothing.</param>
    /// <param name="width">The shape's width in EMU.</param>
    /// <param name="height">Its height.</param>
    public static void Set(ShapeProperties properties, Form form, string preset, XElement? given, double width, double height)
    {
        if (form.Rules.Length == 0)
            return;
        var own = new double[Most];
        var starts = PresetGeometries.Get(preset)?.AdjustValues;
        for (var i = 0; i < Most; i++)
        {
            own[i] = i < form.Starts.Length ? form.Starts[i] : starts != null && i < starts.Count ? GeometryEvaluator.Eval(starts[i].Formula, []) : 0;
            var name = "adj" + (i + 1).ToString(CultureInfo.InvariantCulture);
            var said = given?.Elements().FirstOrDefault(g => g.Attribute("name")?.Value is { } n && (n == name || i == 0 && n == "adj"));
            if (said?.Attribute("fmla")?.Value is { } formula && GeometryEvaluator.Eval(formula, []) is var value && double.IsFinite(value))
                own[i] = value;
        }
        var rules = form.Rules.Split(' ');
        for (var i = 0; i < rules.Length; i++)
        {
            var number = Value(rules[i], own, width, height);
            if (number != form.Usual[i])
                properties.Set(Proportions + i, number);
        }
    }

    static int Value(string rule, double[] own, double width, double height)
    {
        switch (rule[0])
        {
            // An angle as it is seen, of the ellipse the shape's sides make, in 65,536ths of a degree of the circle.
            case 't':
            {
                var (sine, cosine) = Math.SinCos(own[rule[1] - '1'] / 60000 * Math.PI / 180);
                var angle = Math.Atan2(sine * Math.Max(1, width), cosine * Math.Max(1, height)) * 180 / Math.PI;
                return (int)Math.Round((angle <= -180 ? angle + 360 : angle) * 65536);
            }
            case 'p':
                return (int)Math.Round(own[rule[1] - '1'] / 100_000 * 10800);
        }
        var shorter = Math.Min(width, height);
        double sum = 0;
        for (var at = 0; at < rule.Length;)
        {
            var sign = 1;
            if (rule[at] is '-' or '+')
                sign = rule[at++] == '-' ? -1 : 1;
            var start = at;
            while (at < rule.Length && (char.IsAsciiDigit(rule[at]) || rule[at] == '.'))
                at++;
            var term = at > start ? double.Parse(rule.AsSpan(start, at - start), CultureInfo.InvariantCulture) : 1;
            if (at < rule.Length && rule[at] == 'a')
            {
                term *= own[rule[at + 1] - '1'] / 100_000;
                at += 2;
                if (at < rule.Length && rule[at] is 'w' or 'h')
                {
                    var side = rule[at++] == 'w' ? width : height;
                    if (side > 0)
                        term *= shorter / side;
                }
            }
            sum += sign * term;
        }
        return (int)Math.Round(Math.Clamp(sum * 21600, int.MinValue, int.MaxValue), MidpointRounding.AwayFromZero);
    }
}
