using System.Globalization;
using System.Runtime.InteropServices;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Rich;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// A data bar as a cell prints it. Length is the part of its room the bar takes: of the cell's width, or, with an
/// axis, of the side of the axis its value stands on. Axis is where the axis stands, as a part of the width from the
/// side the bars start at. RightToLeft is the direction the rule gives, null for that of the sheet. Colors are 0xRRGGBB.
/// </summary>
sealed record DataBar(double Length, double? Axis, bool Negative, bool? RightToLeft, uint Fill, uint? Border, bool Gradient, uint AxisColor);

/// <summary>An icon of an icon set: the set's name and the icon's place in it, the lowest values' first.</summary>
readonly record struct CellIcon(string Set, int Index);

/// <summary>
/// A sheet's conditional formats as they print: what the rules that hold for a cell make of its font, fill and
/// borders, its color scale's color, and its data bar and icon.
/// <list type="bullet">
/// <item>The rules are tried in the order of their priority. Each property comes from the first rule that holds and
/// sets it (a rule's fill and another one's bold font add up); a rule that holds and stops ends the search
/// (f-dxf's D5).</item>
/// <item>Rules with a formula, and comparisons with values, are worked out by the calculator for each cell, the
/// formula's references moving from the first cell of the rule's ranges; texts compare above numbers, empty cells
/// as zero.</item>
/// <item>A color scale runs each channel from color to color by the share of the way, the step cut towards zero
/// (f-scales).</item>
/// </list>
/// </summary>
sealed partial class SheetConditions
{
    const string X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
    const string Xm = "http://schemas.microsoft.com/office/excel/2006/main";

    enum Kind { CellIs, Formula, Top, Average, Duplicate, Unique, Scale, Bar, Icons, None }

    /// <summary>A threshold of a color scale, a data bar or an icon set: its kind, its value or formula, and whether a value equal to it reaches it.</summary>
    sealed class Threshold
    {
        public string Type = "";
        public string Value = "";
        public bool Equal = true;
    }

    sealed class Rule
    {
        public RangeRef[] Ranges = [];
        /// <summary>The cell the rule's formulas are written for: the first row and the first column of its ranges.</summary>
        public int Row, Column;
        public int Priority, Order;
        public bool Stop;
        public Kind Kind;
        public string Type = "", Operator = "", Id = "";
        public List<string> Formulas = [];
        public ParsedFormula? Test;
        public bool Untestable;
        /// <summary>For a rule by a text: the text looked for, a formula of its own.</summary>
        public ParsedFormula? Wanted;
        /// <summary>For a comparison in a file of another program: the values it compares with.</summary>
        public ParsedFormula?[]? Operands;
        public DifferentialFormat? Format;
        public int Rank = 10, Deviations;
        public bool Percent, Bottom, Above = true, Equal;
        public List<Threshold> Thresholds = [];
        public List<StyleColor> Colors = [];
        public bool Legacy = true, Border, Gradient = true, NegativeSameFill, NegativeSameBorder = true;
        public bool? RightToLeft;
        public int MinLength = 10, MaxLength = 90;
        public string Axis = "automatic";
        public StyleColor? BorderColor, NegativeFill, NegativeBorder, AxisColor;
        public string Icons = "3TrafficLights1";
        public bool Reverse;
        public List<(string Set, int Index)> Custom = [];
        /// <summary>A data bar or icons that stand in place of the number.</summary>
        public bool Hides;
        NumberFormat? shown;
        public Figures? Figures;
        /// <summary>For a rule of a pivot table that takes the items of its rows or columns by themselves: which cells those are, and the rule for each lot of them.</summary>
        public Pivot.ConditionGroups? Groups;
        public readonly Dictionary<CellRef, Rule> Parts = [];

        public bool HasNumberFormat => Format is { } format && (format.NumberFormatCode != null || format.NumberFormatId >= 0);

        /// <summary>The number format the rule gives; a differential format's is its code, whatever its number says.</summary>
        public NumberFormat? NumberFormat(Workbook book) => shown ??= Format switch
        {
            { NumberFormatCode: { } code } => Formats.NumberFormat.TryParse(code, out var format) ? format : null,
            { NumberFormatId: >= 0 and var id } => book.Styles.Format(id, book.Culture),
            _ => null,
        };

        public bool Covers(int row, int column)
        {
            foreach (var range in Ranges)
            {
                if (range.Contains(row, column))
                    return true;
            }
            return false;
        }
    }

    /// <summary>What a rule knows about all the cells of its ranges together.</summary>
    sealed class Figures
    {
        public double[] Sorted = [];
        public double Mean, Deviation;
        public bool HasError;
        /// <summary>Whether there are entities, links or pictures among the cells.</summary>
        public bool HasRich;
        /// <summary>For duplicates and uniques: how often each value is there.</summary>
        public CountedValues? Counted;
        /// <summary>For duplicates and uniques in a file of another program: how often each text is there.</summary>
        public Dictionary<string, int>? Words;
        /// <summary>The thresholds worked out, for color scales, data bars and icon sets.</summary>
        public double[] Edges = [];
    }

    readonly Worksheet sheet;
    readonly List<Rule> rules = [];

    SheetConditions(Worksheet sheet) => this.sheet = sheet;

    /// <summary>The sheet has no rule that prints.</summary>
    public bool IsEmpty => rules.Count == 0;

    /// <summary>Reads the rules of the sheet's markup: its conditional formats and those of its extensions.</summary>
    public static SheetConditions Read(Worksheet sheet)
    {
        var conditions = new SheetConditions(sheet);
        var main = new List<(string? Cells, List<XElement> Rules, bool Pivot)>();
        var extended = new List<(string? Cells, List<XElement> Rules)>();
        foreach (var section in sheet.Sections)
        {
            if (section.Markup == null || section.Name is not ("conditionalFormatting" or "extLst") || !section.Markup.Contains("cfRule", StringComparison.Ordinal))
                continue;
            foreach (var element in Elements(section.Markup))
            {
                foreach (var format in element.DescendantsAndSelf().Where(e => e.Name.LocalName == "conditionalFormatting"))
                {
                    var found = format.Elements().Where(e => e.Name.LocalName == "cfRule").ToList();
                    if (format.Name.NamespaceName == X14)
                        extended.Add((format.Elements().FirstOrDefault(e => e.Name.LocalName == "sqref")?.Value, found));
                    else
                        main.Add(((string?)format.Attribute("sqref"), found, Flag((string?)format.Attribute("pivot"))));
                }
            }
        }
        // The extensions' rules that carry on a main rule (a data bar's 2010 settings) by its id; the others stand alone.
        var byId = new Dictionary<string, XElement>(StringComparer.OrdinalIgnoreCase);
        foreach (var (_, found) in extended)
        {
            foreach (var rule in found)
            {
                if ((string?)rule.Attribute("id") is { } id)
                    byId[id] = rule;
            }
        }
        var used = new HashSet<XElement>();
        var order = 0;
        foreach (var (cells, found, pivot) in main)
        {
            var read = new List<Rule>();
            foreach (var element in found)
            {
                var rule = conditions.ReadRule(element, order++);
                if (pivot && rule.Kind is Kind.Top or Kind.Average)
                    rule.Groups = Pivot.PivotConditions.GroupsOf(sheet, rule.Priority);
                var link = element.Descendants().FirstOrDefault(e => e.Name.LocalName == "id" && e.Name.NamespaceName == X14)?.Value;
                if (link != null && byId.TryGetValue(link, out var more))
                {
                    conditions.Extend(rule, more);
                    used.Add(more);
                }
                read.Add(rule);
            }
            conditions.Place(read, cells);
        }
        foreach (var (cells, found) in extended)
        {
            var read = found.Where(e => !used.Contains(e)).Select(e => conditions.ReadRule(e, order++)).ToList();
            conditions.Place(read, cells);
        }
        conditions.rules.RemoveAll(rule => rule.Kind == Kind.None || rule.Ranges.Length == 0
                                           || rule.Kind is not (Kind.Scale or Kind.Bar or Kind.Icons) && rule.Format == null && !rule.Stop && !conditions.ByOthers);
        conditions.rules.Sort((a, b) => a.Priority != b.Priority ? a.Priority.CompareTo(b.Priority) : a.Order.CompareTo(b.Order));
        conditions.ChangesTexts = conditions.rules.Exists(r => r.Hides || r.HasNumberFormat);
        return conditions;
    }

    /// <summary>The elements of a piece of the sheet's markup, its prefixes known even where the piece does not declare them.</summary>
    internal static IEnumerable<XElement> Elements(string markup)
    {
        var names = new XmlNamespaceManager(new NameTable());
        names.AddNamespace("x14", X14);
        names.AddNamespace("xm", Xm);
        names.AddNamespace("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
        names.AddNamespace("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006");
        var found = new List<XElement>();
        try
        {
            using var reader = XmlReader.Create(new StringReader(markup), XmlOut.Fragment, new XmlParserContext(null, names, null, XmlSpace.None));
            reader.MoveToContent();
            while (!reader.EOF)
            {
                if (reader.NodeType == XmlNodeType.Element)
                    found.Add((XElement)XNode.ReadFrom(reader));
                else
                    reader.Read();
            }
        }
        catch (XmlException)
        {
        }
        return found;
    }

    void Place(List<Rule> read, string? cells)
    {
        RangeRef[] ranges = cells != null && RangeRef.TryParseList(cells, out var list) ? [.. list] : [];
        if (ranges.Length == 0)
            return;
        var (row, column) = (int.MaxValue, int.MaxValue);
        foreach (var range in ranges)
            (row, column) = (Math.Min(row, range.Row), Math.Min(column, range.Column));
        foreach (var rule in read)
        {
            (rule.Ranges, rule.Row, rule.Column) = (ranges, row, column);
            rules.Add(rule);
        }
    }

    Rule ReadRule(XElement element, int order)
    {
        var rule = new Rule
        {
            Order = order,
            Priority = Whole((string?)element.Attribute("priority")) ?? int.MaxValue,
            Stop = Flag((string?)element.Attribute("stopIfTrue")),
            Operator = (string?)element.Attribute("operator") ?? "",
            Rank = Whole((string?)element.Attribute("rank")) ?? 10,
            Percent = Flag((string?)element.Attribute("percent")),
            Bottom = Flag((string?)element.Attribute("bottom")),
            Above = (string?)element.Attribute("aboveAverage") is not ("0" or "false"),
            Equal = Flag((string?)element.Attribute("equalAverage")),
            Deviations = Whole((string?)element.Attribute("stdDev")) ?? 0,
        };
        var type = (string?)element.Attribute("type") ?? "";
        rule.Type = type;
        rule.Kind = type switch
        {
            "cellIs" => Kind.CellIs,
            "top10" => Kind.Top,
            "aboveAverage" => Kind.Average,
            "duplicateValues" => Kind.Duplicate,
            "uniqueValues" => Kind.Unique,
            "colorScale" => Kind.Scale,
            "dataBar" => Kind.Bar,
            "iconSet" => Kind.Icons,
            "expression" or "containsText" or "notContainsText" or "beginsWith" or "endsWith" or "containsBlanks" or "notContainsBlanks"
                or "containsErrors" or "notContainsErrors" or "timePeriod" => Kind.Formula,
            _ => Kind.None,
        };
        var styles = sheet.Workbook.Styles;
        if (Whole((string?)element.Attribute("dxfId")) is { } index && index >= 0 && index < styles.DifferentialFormats.Count)
            rule.Format = styles.DifferentialFormats[index];
        foreach (var child in element.Elements())
        {
            switch (child.Name.LocalName)
            {
                case "formula" or "f":
                    // Programs that leave formulas empty mean the others.
                    if (!string.IsNullOrWhiteSpace(child.Value))
                        rule.Formulas.Add(child.Value);
                    break;
                case "dxf":
                    // A rule of the extensions has its format with it, as those whose formulas refer to other sheets.
                    rule.Format = styles.ReadDifferential(child);
                    break;
                case "colorScale":
                    rule.Thresholds = Thresholds(child);
                    rule.Colors = [.. child.Elements().Where(e => e.Name.LocalName == "color").Select(ReadColor)];
                    break;
                case "dataBar":
                    rule.Hides = (string?)child.Attribute("showValue") is "0" or "false";
                    rule.Thresholds = Thresholds(child);
                    rule.Colors = [.. child.Elements().Where(e => e.Name.LocalName is "color" or "fillColor").Select(ReadColor)];
                    if (child.Name.NamespaceName == X14)
                        Extend(rule, element);
                    else
                    {
                        rule.MinLength = Whole((string?)child.Attribute("minLength")) ?? 10;
                        rule.MaxLength = Whole((string?)child.Attribute("maxLength")) ?? 90;
                    }
                    break;
                case "iconSet":
                    rule.Hides = (string?)child.Attribute("showValue") is "0" or "false";
                    rule.Icons = (string?)child.Attribute("iconSet") ?? "3TrafficLights1";
                    rule.Reverse = Flag((string?)child.Attribute("reverse"));
                    rule.Thresholds = Thresholds(child);
                    rule.Custom = [.. child.Elements().Where(e => e.Name.LocalName == "cfIcon")
                        .Select(e => ((string?)e.Attribute("iconSet") ?? "", Whole((string?)e.Attribute("iconId")) ?? 0))];
                    break;
            }
        }
        return rule;
    }

    /// <summary>A data bar's settings of the 2010 extensions: lengths, border, gradient, direction, axis and the colors of negative values.</summary>
    void Extend(Rule rule, XElement extended)
    {
        if (extended.Elements().FirstOrDefault(e => e.Name.LocalName == "dataBar") is not { } bar)
            return;
        rule.Legacy = false;
        rule.MinLength = Whole((string?)bar.Attribute("minLength")) ?? 10;
        rule.MaxLength = Whole((string?)bar.Attribute("maxLength")) ?? 90;
        rule.Border = Flag((string?)bar.Attribute("border"));
        rule.Gradient = (string?)bar.Attribute("gradient") is not ("0" or "false");
        rule.RightToLeft = (string?)bar.Attribute("direction") switch { "rightToLeft" => true, "leftToRight" => false, _ => null };
        rule.Axis = (string?)bar.Attribute("axisPosition") ?? "automatic";
        rule.NegativeSameFill = Flag((string?)bar.Attribute("negativeBarColorSameAsPositive"));
        rule.NegativeSameBorder = (string?)bar.Attribute("negativeBarBorderColorSameAsPositive") is not ("0" or "false");
        if (Thresholds(bar) is { Count: 2 } thresholds)
            rule.Thresholds = thresholds;
        foreach (var child in bar.Elements())
        {
            switch (child.Name.LocalName)
            {
                case "fillColor":
                    rule.Colors = [ReadColor(child)];
                    break;
                case "borderColor":
                    rule.BorderColor = ReadColor(child);
                    break;
                case "negativeFillColor":
                    rule.NegativeFill = ReadColor(child);
                    break;
                case "negativeBorderColor":
                    rule.NegativeBorder = ReadColor(child);
                    break;
                case "axisColor":
                    rule.AxisColor = ReadColor(child);
                    break;
            }
        }
    }

    static List<Threshold> Thresholds(XElement parent) =>
    [
        .. parent.Elements().Where(e => e.Name.LocalName == "cfvo").Select(e => new Threshold
        {
            Type = (string?)e.Attribute("type") ?? "",
            Value = (string?)e.Attribute("val") ?? e.Elements().FirstOrDefault(f => f.Name.LocalName == "f")?.Value ?? "",
            Equal = (string?)e.Attribute("gte") is not ("0" or "false"),
        }),
    ];

    /// <summary>A color element of the sheet's markup (CT_Color): its RGB value, theme color or palette index, and its tint.</summary>
    internal static StyleColor ReadColor(XElement color)
    {
        var tint = double.TryParse((string?)color.Attribute("tint"), NumberStyles.Float, CultureInfo.InvariantCulture, out var t) ? t : 0;
        if (Whole((string?)color.Attribute("theme")) is { } theme)
            return new StyleColor(ColorKind.Theme, (uint)Math.Max(0, theme), tint);
        if ((string?)color.Attribute("rgb") is { } rgb && uint.TryParse(rgb, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var value))
            return new StyleColor(ColorKind.Rgb, value, tint);
        if (Whole((string?)color.Attribute("indexed")) is { } indexed)
            return new StyleColor(ColorKind.Indexed, (uint)Math.Max(0, indexed), tint);
        return new StyleColor(ColorKind.Automatic, 0, tint);
    }

    static int? Whole(string? text) => int.TryParse(text, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var value) ? value : null;

    static bool Flag(string? text) => text is "1" or "true" or "on";

    /// <summary>Forgets what was worked out from the sheet's values: they have changed.</summary>
    public void Forget()
    {
        looks.Clear();
        foreach (var rule in rules)
        {
            rule.Figures = null;
            rule.Parts.Clear();
        }
    }

    /// <summary>
    /// A cell's format as the rules that hold for it make it (the format itself where none changes it), and the data
    /// bar and the icon it shows.
    /// </summary>
    public CellFormat Apply(int row, int column, CellFormat style, out DataBar? bar, out CellIcon? icon)
    {
        if (ByOthers)
            return ApplyThere(row, column, style, out bar, out icon);
        (bar, icon) = (null, null);
        var iconed = false;
        FormatOverlay? overlay = null;
        var value = sheet[row, column];
        foreach (var rule in rules)
        {
            if (!rule.Covers(row, column) || !Holds(rule, row, column, value))
                continue;
            switch (rule.Kind)
            {
                case Kind.Scale:
                    if (overlay?.Fill == null && Scaled(rule, Amount(value)) is { } color)
                        (overlay ??= new FormatOverlay()).Fill = new CellFill { Pattern = FillPattern.Solid, Foreground = StyleColor.FromRgb(color) };
                    break;
                case Kind.Bar:
                    bar ??= Bar(rule, Amount(value));
                    break;
                case Kind.Icons:
                    // The first set decides, also where it was told to show no icon (measured).
                    icon = iconed ? icon : Icon(rule, Amount(value));
                    iconed = true;
                    break;
                default:
                    if (rule.Format != null)
                        (overlay ??= new FormatOverlay()).Take(rule.Format);
                    break;
            }
            if (rule.Stop)
                break;
        }
        return overlay?.Over(style) ?? style;
    }

    bool Holds(Rule rule, int row, int column, in CellValue value)
    {
        if (ByOthers && HoldsThere(rule, row, column, value) is { } there)
            return there;
        switch (rule.Kind)
        {
            case Kind.Scale or Kind.Bar or Kind.Icons:
                return value.Kind == ValueKind.Number;
            case Kind.CellIs or Kind.Formula:
                if (value.Kind == ValueKind.Error && OfError(rule, value, row, column) is { } decided)
                    return decided;
                return Test(rule) is { } test && Truthy(Evaluate(test, row, column));
            case Kind.Top:
                {
                    var sorted = FiguresOf(rule, row, column).Sorted;
                    if (value.Kind != ValueKind.Number || sorted.Length == 0)
                        return false;
                    // So many of the values, or so many percent of them, rounded down, one at least; values equal to the last one count too.
                    var count = (int)Math.Clamp(rule.Percent ? (long)sorted.Length * rule.Rank / 100 : rule.Rank, 1, sorted.Length);
                    return rule.Bottom ? value.Number <= sorted[count - 1] : value.Number >= sorted[^count];
                }
            case Kind.Average:
                {
                    // Entities and pictures among the cells leave the rule without an average (measured).
                    var figures = FiguresOf(rule, row, column);
                    if (value.Kind != ValueKind.Number || figures.Sorted.Length == 0 || figures.HasRich)
                        return false;
                    if (rule.Deviations > 0)
                    {
                        if (figures.HasError)
                            return false;
                        var edge = rule.Above ? figures.Mean + rule.Deviations * figures.Deviation : figures.Mean - rule.Deviations * figures.Deviation;
                        return rule.Above ? value.Number > edge : value.Number < edge;
                    }
                    var order = CountedValues.Fifteen(value.Number).CompareTo(CountedValues.Fifteen(figures.Mean));
                    return order == 0 ? rule.Equal : rule.Above ? order > 0 : order < 0;
                }
            case Kind.Duplicate or Kind.Unique:
                {
                    // What is no duplicate is unique, a pattern that fits no text too (measured).
                    return !value.IsEmpty && FiguresOf(rule).Counted!.Times(value) > 1 == (rule.Kind == Kind.Duplicate);
                }
            default:
                return false;
        }
    }

    /// <summary>
    /// What the rules by a text and by blanks say of a cell with an error or a rich value, whose formulas in the file know only
    /// #VALUE! (measured): it is not blank, and an entity, a link and a picture have the text they show (contains "Ber" holds for
    /// Berlin, but begins with "Ber" for a text alone); null where the rule's formula decides.
    /// </summary>
    bool? OfError(Rule rule, in CellValue value, int row, int column)
    {
        if (rule.Type == "notContainsBlanks")
            return true;
        if (rule.Type is not ("containsText" or "notContainsText") || value.Rich is not { Kind: not RichKind.Error } rich || Test(rule) is not { } test)
            return null;
        rule.Wanted ??= Search(test.Root) is { } text ? new ParsedFormula(text, "") : null;
        if (rule.Wanted == null || Evaluate(rule.Wanted, row, column) is not { Kind: not (ValueKind.Error or ValueKind.Empty) } wanted)
            return null;
        var culture = sheet.Workbook.Culture;
        var pattern = wanted.Kind switch { ValueKind.Number => culture.General(wanted.Number), ValueKind.Logical => culture.Logical(wanted.Logical), _ => wanted.Text };
        return new Editing.SearchText(pattern, whole: false, matchCase: false).Found(RichShown.Text(rich, culture, sheet.Workbook.Date1904)) == (rule.Type == "containsText");

        // NOT(ISERROR(SEARCH("Ber",A1))) asks for the first argument of its innermost function.
        static Node? Search(Node node) => node is FunctionNode function && function.Arguments.Length > 0
            ? function.Name.Equals("SEARCH", StringComparison.OrdinalIgnoreCase) ? function.Arguments[0] : Search(function.Arguments[0])
            : null;
    }

    /// <summary>
    /// The formula a rule is decided by: its own, or for a comparison the cell compared with its values (between
    /// either way round), written for the rule's first cell.
    /// </summary>
    ParsedFormula? Test(Rule rule)
    {
        if (rule.Test != null || rule.Untestable)
            return rule.Test;
        string? text = null;
        if (rule.Kind == Kind.Formula && rule.Formulas.Count > 0)
            text = rule.Formulas[0];
        else if (rule.Kind == Kind.CellIs && rule.Formulas.Count > 0)
        {
            var cell = new CellRef(rule.Row, rule.Column).ToString();
            var first = Operand(rule.Formulas[0]);
            var second = rule.Formulas.Count > 1 ? Operand(rule.Formulas[1]) : null;
            text = rule.Operator switch
            {
                "lessThan" => cell + "<" + first,
                "lessThanOrEqual" => cell + "<=" + first,
                "equal" => cell + "=" + first,
                "notEqual" => cell + "<>" + first,
                "greaterThanOrEqual" => cell + ">=" + first,
                "greaterThan" => cell + ">" + first,
                "between" when second != null => $"OR(AND({cell}>={first},{cell}<={second}),AND({cell}>={second},{cell}<={first}))",
                "notBetween" when second != null => $"NOT(OR(AND({cell}>={first},{cell}<={second}),AND({cell}>={second},{cell}<={first})))",
                _ => null,
            };
        }
        if (text != null)
            rule.Test = FormulaParser.TryParse(text.StartsWith('=') ? text[1..] : text, rule.Row, rule.Column);
        rule.Untestable = rule.Test == null;
        return rule.Test;

        // An empty cell a comparison takes its value from is 0 there: FALSE and a text of no signs are above it (measured,
        // questions/conditions/06-empty), other than where a formula compares them.
        string Operand(string formula) => FormulaParser.TryParse(formula, rule.Row, rule.Column)?.Root is RefNode or NameNode or FunctionNode or ParenNode
            ? $"IF(ISBLANK({formula}),0,{formula})" : $"({formula})";
    }

    /// <summary>A formula's value for a cell; an empty value where the engine cannot work it out.</summary>
    CellValue Evaluate(ParsedFormula formula, int row, int column)
    {
        try
        {
            if (sheet.Workbook.Calculator.Evaluate(formula, sheet, row, column, FormulaKind.Plain, null, out _) is not { } value)
                return default;
            return (value.IsArray ? Evaluator.Finish(value.Array.First) : value).ToCell();
        }
        catch (Exception exception) when (exception is FormulaException or InvalidOperationException or NotSupportedException or ArgumentException)
        {
            return default;
        }
    }

    static bool Truthy(in CellValue value) => value.Kind switch
    {
        ValueKind.Number => value.Number != 0,
        ValueKind.Logical => value.Logical,
        _ => false,
    };

    /// <summary>What a rule knows about the cells it compares a cell with.</summary>
    Figures FiguresOf(Rule rule, int row, int column)
    {
        if (rule.Groups?.Of(row, column) is not { } cells)
            return FiguresOf(rule);
        if (!rule.Parts.TryGetValue(cells.First, out var part))
            rule.Parts[cells.First] = part = new Rule { Kind = rule.Kind, Ranges = [.. rule.Ranges.Select(r => r.Intersect(cells)).OfType<RangeRef>()] };
        var figures = FiguresOf(part);
        // An average is taken only of items that all have a number: of six reps one without a value in a region leaves the
        // whole region unmarked (measured: p4, "the average of the fields for columns, shown"), while the highest ones
        // are found among those that have one.
        return part.Kind == Kind.Average && figures.Sorted.Length < part.Ranges.Sum(r => r.Rows * r.Columns) ? NoFigures : figures;
    }

    static readonly Figures NoFigures = new();

    Figures FiguresOf(Rule rule)
    {
        if (rule.Figures is { } known)
            return known;
        var figures = new Figures();
        var numbers = new List<double>();
        var others = ByOthers;
        if (others)
            figures.Words = new Dictionary<string, int>(StringComparer.Ordinal);
        else if (rule.Kind is Kind.Duplicate or Kind.Unique)
            figures.Counted = new CountedValues(sheet.Workbook) { Cells = rule.Ranges.Sum(r => (long)r.Rows * r.Columns) };
        foreach (var range in rule.Ranges)
        {
            for (var r = range.Row; r <= Math.Min(range.LastRow, sheet.Cells.RowCount - 1); r++)
            {
                if (sheet.Cells.Row(r) is not { } row)
                    continue;
                var at = row.Find(range.Column);
                for (var i = at < 0 ? ~at : at; i < row.Count && row.Cells[i].Column <= range.LastColumn; i++)
                {
                    var value = sheet[r, row.Cells[i].Column];
                    if (value.Kind == ValueKind.Error && value.Rich is { Kind: not RichKind.Error })
                        figures.HasRich = true;
                    if (others)
                    {
                        if (value.Kind == ValueKind.Text && rule.Kind is Kind.Duplicate or Kind.Unique)
                            CollectionsMarshal.GetValueRefOrAddDefault(figures.Words!, Culture.Alike(value.Text), out _)++;
                        else if (value.Kind is ValueKind.Number or ValueKind.Logical or ValueKind.Error)
                            numbers.Add(Amount(value));
                    }
                    else if (figures.Counted != null)
                        figures.Counted.Add(value);
                    else if (value.Kind == ValueKind.Number)
                        numbers.Add(value.Number);
                    else
                        figures.HasError |= value.Kind == ValueKind.Error;
                }
            }
        }
        numbers.Sort();
        figures.Sorted = [.. numbers];
        if (numbers.Count > 0)
        {
            figures.Mean = numbers.Sum() / numbers.Count;
            figures.Deviation = Math.Sqrt(numbers.Sum(n => (n - figures.Mean) * (n - figures.Mean)) / numbers.Count);
            if (rule.Kind == Kind.Scale && ByOthers)
                figures.Edges = ScaleThere(rule, figures.Sorted);
            else if (rule.Kind is Kind.Scale or Kind.Bar or Kind.Icons)
                figures.Edges = [.. rule.Thresholds.Select(t => Edge(rule, t, figures.Sorted[0], figures.Sorted[^1], figures.Sorted))];
        }
        return rule.Figures = figures;
    }

    /// <summary>Where a threshold stands among the numbers of the rule's cells.</summary>
    double Edge(Rule rule, Threshold threshold, double low, double high, double[] sorted)
    {
        return threshold.Type switch
        {
            "min" => low,
            "max" => high,
            "autoMin" => Math.Min(0, low),
            "autoMax" => Math.Max(0, high),
            "percent" => low + (high - low) * Number(rule, threshold.Value) / 100,
            "percentile" => Percentile(sorted, Number(rule, threshold.Value) / 100),
            _ => Number(rule, threshold.Value),
        };
    }

    /// <summary>A threshold's value: a number, or a formula worked out for the rule's first cell.</summary>
    double Number(Rule rule, string text)
    {
        var trimmed = text.Trim();
        if (double.TryParse(trimmed, NumberStyles.Float, CultureInfo.InvariantCulture, out var number))
            return number;
        if (FormulaParser.TryParse(trimmed.StartsWith('=') ? trimmed[1..] : trimmed, rule.Row, rule.Column) is { } formula
            && Evaluate(formula, rule.Row, rule.Column) is { Kind: ValueKind.Number } value)
            return value.Number;
        return 0;
    }

    static double Percentile(double[] sorted, double share)
    {
        var at = Math.Clamp(share, 0, 1) * (sorted.Length - 1);
        var below = (int)Math.Floor(at);
        return below + 1 < sorted.Length ? sorted[below] + (at - below) * (sorted[below + 1] - sorted[below]) : sorted[below];
    }

    /// <summary>A color scale's color for a number: each channel from color to color by the share of the way, the step cut towards zero.</summary>
    uint? Scaled(Rule rule, double value)
    {
        var edges = FiguresOf(rule).Edges;
        var count = Math.Min(edges.Length, rule.Colors.Count);
        if (count < 2)
            return null;
        var colors = rule.Colors.Take(count).Select(c => sheet.Workbook.Styles.Resolve(c) ?? 0u).ToArray();
        if (ByOthers)
            return ScaledThere(rule, value, colors);
        // Where all numbers are the same, they have the highest one's color (measured).
        if (value >= edges[count - 1] && edges[count - 1] <= edges[0])
            return colors[count - 1] & 0xFFFFFF;
        if (value <= edges[0])
            return colors[0] & 0xFFFFFF;
        for (var k = 0; k + 1 < count; k++)
        {
            if (value > edges[k + 1])
                continue;
            return Mixed(colors[k], colors[k + 1], edges[k + 1] > edges[k] ? (value - edges[k]) / (edges[k + 1] - edges[k]) : 1);
        }
        return colors[count - 1] & 0xFFFFFF;
    }

    static uint Mixed(uint first, uint second, double share)
    {
        uint mixed = 0;
        for (var shift = 0; shift <= 16; shift += 8)
        {
            var (from, to) = ((int)(first >> shift & 0xFF), (int)(second >> shift & 0xFF));
            mixed |= (uint)(from + (int)Math.Truncate((to - from) * share)) << shift;
        }
        return mixed;
    }

    DataBar? Bar(Rule rule, double value)
    {
        var edges = FiguresOf(rule).Edges;
        if (edges.Length < 2 || rule.Colors.Count == 0)
            return null;
        var styles = sheet.Workbook.Styles;
        var (low, high) = (edges[0], edges[1]);
        if (ByOthers)
            return BarThere(rule, value, low, high);
        var (shortest, longest) = (rule.MinLength / 100.0, rule.MaxLength / 100.0);
        double? axis = null;
        double share;
        var negative = false;
        if (!rule.Legacy && (rule.Axis == "middle" || rule.Axis == "automatic" && low < 0))
        {
            // Each side of the axis is the room of its own values; in the middle, both go by the largest of either.
            axis = rule.Axis == "middle" ? 0.5 : high <= 0 ? 1 : -low / (high - low);
            negative = value < 0;
            var reach = rule.Axis == "middle" ? Math.Max(Math.Abs(low), Math.Abs(high)) : negative ? -low : high;
            share = reach > 0 ? Math.Clamp(Math.Abs(value) / reach, 0, 1) : 0;
        }
        else
            share = high > low ? Math.Clamp((value - low) / (high - low), 0, 1) : 1;
        var length = share == 0 && axis != null ? 0 : shortest + share * (longest - shortest);
        var fill = styles.Resolve(rule.Colors[0]) ?? 0x638EC6;
        var border = rule.Border ? styles.Resolve(rule.BorderColor ?? rule.Colors[0]) ?? fill : (uint?)null;
        // Negative values take their own colors, red where the rule names none.
        if (negative && !rule.NegativeSameFill)
            fill = rule.NegativeFill is { } color ? styles.Resolve(color) ?? 0xFF0000 : 0xFF0000;
        if (negative && border != null && !rule.NegativeSameBorder)
            border = rule.NegativeBorder is { } color ? styles.Resolve(color) ?? 0xFF0000 : 0xFF0000;
        var axisColor = rule.AxisColor is { } given ? styles.Resolve(given) ?? 0 : 0;
        return new DataBar(length, axis, negative, rule.RightToLeft, fill & 0xFFFFFF, border & 0xFFFFFF, rule.Gradient, axisColor & 0xFFFFFF);
    }

    CellIcon? Icon(Rule rule, double value)
    {
        var edges = FiguresOf(rule).Edges;
        var count = rule.Icons.Length > 0 && char.IsAsciiDigit(rule.Icons[0]) ? rule.Icons[0] - '0' : 3;
        if (rule.Custom.Count > 0)
            count = rule.Custom.Count;
        var index = 0;
        for (var k = 1; k < Math.Min(count, edges.Length); k++)
        {
            if (value > edges[k] || value == edges[k] && rule.Thresholds[k].Equal)
                index = k;
        }
        if (rule.Reverse)
            index = count - 1 - index;
        if (rule.Custom.Count > 0)
        {
            var (set, id) = rule.Custom[Math.Clamp(index, 0, rule.Custom.Count - 1)];
            return set is "" or "NoIcons" ? null : new CellIcon(set, id);
        }
        return rule.Icons == "NoIcons" ? null : new CellIcon(rule.Icons, index);
    }
}
