using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    // Conditional formats.
    sealed partial class SheetRecords
    {
        /// <summary>The rules every version knows: so many of a range they show.</summary>
        const int MostOldRules = 3;

        /// <summary>The number of the extension that holds the rules of Excel 2010, and what it added to data bars.</summary>
        const string LaterRules = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}";

        /// <summary>The rules of some cells, by their order.</summary>
        sealed class RuleBlock(List<RangeRef> ranges)
        {
            public readonly List<RangeRef> Ranges = ranges;
            public readonly List<XElement> Rules = [];

            /// <summary>The cell the formulas are written for: the first row and the first column of all the ranges.</summary>
            public readonly int Row = ranges.Min(r => r.Row), Column = ranges.Min(r => r.Column);
        }

        /// <summary>
        /// Writes the conditional formats as Excel does (measured): the first three rules of a range that Excel 97 knows as
        /// such ones (CF), with a record beside them for what later versions know of them (CFEx), each further one and each
        /// that came with Excel 2007 (color scales, data bars, icons, number formats) as one those pass over (CF12). Rules an
        /// older Excel has no kind for (the first ten, above average, duplicates) are formulas for it.
        /// </summary>
        void Conditions()
        {
            var blocks = RuleBlocks();
            var more = new BiffWriter();
            var number = 0;
            foreach (var block in blocks)
            {
                var (written, count, busy) = (new List<(XElement Rule, FormulaTokens First, FormulaTokens Second, DifferentialFormat Format, BiffWriter? Later)>(), 0, false);
                foreach (var rule in block.Rules)
                {
                    var format = new DifferentialFormat(Format(rule), owner.styles);
                    if (Formulas(rule, block) is not var (first, second, elsewhere))
                    {
                        Lost(CompatibilityProblem.ConditionalFormats, CompatibilityLoss.Content, block.Ranges[0]);
                        continue;
                    }
                    // Older versions have no number formats here, and Excel gives the first ten of several ranges no formula.
                    var later = count < MostOldRules && first.Parsed.Length > 0 && !format.HasNumber ? null : new BiffWriter();
                    if (later != null)
                    {
                        if (!LaterRule(later, rule, block, first, second, format))
                        {
                            Lost(CompatibilityProblem.ConditionalFormats, CompatibilityLoss.Content, block.Ranges[0]);
                            continue;
                        }
                        Lost(CompatibilityProblem.LaterConditionalFormats, CompatibilityLoss.OtherPrograms, block.Ranges[0]);
                    }
                    busy |= elsewhere;
                    count += later == null ? 1 : 0;
                    written.Add((rule, first, second, format, later));
                }
                if (written.Count == 0)
                    continue;
                number++;
                // So many ranges a record holds; rules that look at all cells (colors by value) cannot be parted.
                const int Most = 1000;
                if (block.Ranges.Count > Most)
                    Lost(CompatibilityProblem.ConditionalFormats, CompatibilityLoss.Content, block.Ranges[Most]);
                if (count > 0)
                {
                    Output.Begin(Rt.CondFmt);
                    Head(count);
                    Output.End();
                    var place = 0;
                    foreach (var (rule, first, second, format, later) in written)
                    {
                        if (later != null)
                        {
                            Extended(1).U16(number).End();
                            more.Append(later.Written);
                            continue;
                        }
                        var (kind, comparison) = Compared(rule);
                        Output.Begin(Rt.Cf).U8(kind).U8(comparison).U16(first.Parsed.Length).U16(second.Parsed?.Length ?? 0).Bytes(format.Plain).Bytes(first.Parsed).Bytes(second.Parsed).End();
                        Extended(0).U16(number).U16(place++).U8(comparison).U8(Template(rule)).U16(Priority(rule)).U8(1 | (Flag(rule, "stopIfTrue") ? 2 : 0)).U8(format.HasMore ? 1 : 0);
                        if (format.HasMore)
                            format.Write(more);
                        Parameters(more, rule);
                        more.End();
                    }
                }
                else
                {
                    Output.BeginFuture(Rt.CondFmt12, Around(block.Ranges));
                    Head(written.Count);
                    Output.End();
                    foreach (var rule in written)
                        Output.Append(rule.Later!.Written);
                }
                // Whether a change of other cells changes what the rules find, so that they are worked out again.
                void Head(int rules)
                {
                    Output.U16(rules).U16(number << 1 | (busy ? 1 : 0));
                    Ref8(Around(block.Ranges));
                    Output.U16(Math.Min(Most, block.Ranges.Count));
                    foreach (var range in block.Ranges.Take(Most))
                        Ref8(range);
                }
                BiffWriter Extended(int another) => more.BeginFuture(Rt.CfEx, Around(block.Ranges)).I32(another);
            }
            Output.Append(more.Written);
        }

        /// <summary>The rectangle around ranges.</summary>
        static RangeRef Around(List<RangeRef> ranges) => new(ranges.Min(r => r.Row), ranges.Min(r => r.Column), ranges.Max(r => r.LastRow), ranges.Max(r => r.LastColumn));

        /// <summary>The rules by the ranges they are for, in the order Excel writes them: by the first column, then the first row of the first range; the rules of a range by their priority.</summary>
        List<RuleBlock> RuleBlocks()
        {
            var blocks = new Dictionary<string, RuleBlock>();
            void Add(string cells, IEnumerable<XElement> rules)
            {
                var ranges = Ranges(cells);
                if (ranges.Count == 0)
                    return;
                var key = string.Join(' ', ranges);
                if (!blocks.TryGetValue(key, out var block))
                    blocks[key] = block = new RuleBlock(ranges);
                block.Rules.AddRange(rules);
            }
            foreach (var section in SectionsOf("conditionalFormatting"))
                Add(Text(section, "sqref") ?? "", Children(section, "cfRule"));
            foreach (var section in Children(Child(SheetExtension(LaterRules), "conditionalFormattings"), "conditionalFormatting"))
            {
                // One without a priority says more of a data bar among the ordinary rules, for which the format has no place.
                var own = Children(section, "cfRule").Where(r => r.Attribute("priority") != null).ToList();
                if (own.Count > 0)
                    Add(Child(section, "sqref")?.Value ?? "", own);
                else
                    Lost(CompatibilityProblem.ConditionalFormats, CompatibilityLoss.Look, Ranges(Child(section, "sqref")?.Value) is { Count: > 0 } cells ? cells[0] : null);
            }
            foreach (var block in blocks.Values)
            {
                var sorted = block.Rules.OrderBy(Priority).ToList();
                block.Rules.Clear();
                block.Rules.AddRange(sorted);
            }
            return [.. blocks.Values.OrderBy(b => b.Ranges[0].Column).ThenBy(b => b.Ranges[0].Row)];
        }

        static int Priority(XElement rule) => Whole(rule, "priority", 0, ushort.MaxValue) ?? ushort.MaxValue;

        /// <summary>The format a rule sets: one of the workbook's differential formats, or, in a rule of Excel 2010, its own.</summary>
        XElement? Format(XElement rule) => Child(rule, "dxf") ?? Differential(Whole(rule, "dxfId"));

        static readonly string[] Comparisons = ["", "between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual", "lessThanOrEqual"];

        /// <summary>What kind of condition an older Excel sees: a comparison with its number, or a formula.</summary>
        static (int Kind, int Comparison) Compared(XElement rule) =>
            Text(rule, "type") == "cellIs" ? (1, Array.IndexOf(Comparisons, Text(rule, "operator")) is > 0 and var comparison ? comparison : 3) : (2, 0);

        /// <summary>The number of the kind a rule was made as.</summary>
        static int Template(XElement rule) => Text(rule, "type") switch
        {
            "cellIs" => 0,
            "colorScale" => 2,
            "dataBar" => 3,
            "iconSet" => 4,
            "top10" => 5,
            "uniqueValues" => 7,
            "containsText" or "notContainsText" or "beginsWith" or "endsWith" => 8,
            "containsBlanks" => 9,
            "notContainsBlanks" => 10,
            "containsErrors" => 11,
            "notContainsErrors" => 12,
            "timePeriod" => Text(rule, "timePeriod") switch
            {
                "tomorrow" => 16, "yesterday" => 17, "last7Days" => 18, "lastMonth" => 19, "nextMonth" => 20, "thisWeek" => 21, "nextWeek" => 22, "lastWeek" => 23, "thisMonth" => 24, _ => 15,
            },
            "aboveAverage" => (Flag(rule, "equalAverage") ? 29 : 25) + (Flag(rule, "aboveAverage", true) ? 0 : 1),
            "duplicateValues" => 27,
            _ => 1,
        };

        /// <summary>What a rule of a kind needs to be known by again: sixteen bytes after their count.</summary>
        static void Parameters(BiffWriter output, XElement rule)
        {
            output.U8(16);
            var begins = output.Length;
            var kind = Template(rule);
            switch (kind)
            {
                case 5:
                    output.U8(Ranking(rule)).U16(Rank(rule));
                    break;
                case 8:
                    output.U16(Text(rule, "type") switch { "notContainsText" => 1, "beginsWith" => 2, "endsWith" => 3, _ => 0 });
                    break;
                case >= 15 and <= 24:
                    output.U16(kind switch { 16 => 6, 17 => 1, 18 => 2, 19 => 5, 20 => 8, 21 => 3, 22 => 7, 23 => 4, 24 => 9, _ => 0 });
                    break;
                case 25 or 26 or 29 or 30:
                    output.U16(Whole(rule, "stdDev", 0, 3) ?? 0);
                    break;
            }
            output.Zeros(16 - (output.Length - begins));
        }

        static int Ranking(XElement rule) => (Flag(rule, "bottom") ? 0 : 1) | (Flag(rule, "percent") ? 2 : 0);

        static int Rank(XElement rule) => Whole(rule, "rank", 1, 1000) ?? 10;

        // --------------------------------------------------------------------------------------------------------
        // Formulas

        /// <summary>
        /// The formulas of a rule and whether they look at other cells than the one the rule is asked for; without tokens for
        /// the kinds that have none, null for a rule the format cannot hold: one that refers to another sheet or to what
        /// cannot be written. The kinds Excel 2007 brought get the formula it gives them for older versions.
        /// </summary>
        (FormulaTokens First, FormulaTokens Second, bool Elsewhere)? Formulas(XElement rule, RuleBlock block)
        {
            var type = Text(rule, "type");
            if (type is "colorScale" or "dataBar" or "iconSet" || type == "top10" && block.Ranges.Count > 1)
                return (new([], []), new([], []), true);
            var cell = Reference(block.Row, block.Column, fixedRow: false, fixedColumn: false);
            var texts = type switch
            {
                "top10" => [First(rule, block.Ranges[0], cell)],
                "aboveAverage" => [Average(rule, block.Ranges, cell)],
                "duplicateValues" => [Counted(block.Ranges, cell, ">1")],
                "uniqueValues" => [Counted(block.Ranges, cell, "=1")],
                // The formulas of Excel 2010's rules have another name; behind that of a text rule stands the text it looks for.
                _ => rule.Elements().Where(e => e.Name.LocalName is "formula" or "f" && e.Value.Length > 0).Select(f => XString.Decode(f.Value)).Take(type == "cellIs" ? 2 : 1).ToList(),
            };
            if (texts.Count == 0)
                return null;
            // The formulas Excel makes itself for these kinds are written as those of cells are.
            var place = Template(rule) is 5 or 7 or >= 15 and <= 24 or 27 ? TokenPlace.Validation : TokenPlace.Rule;
            var elsewhere = false;
            var tokens = new FormulaTokens[2];
            for (var i = 0; i < 2; i++)
            {
                if (i >= texts.Count)
                {
                    tokens[i] = new([], []);
                    continue;
                }
                if (FormulaParser.TryParse(texts[i], block.Row, block.Column) is not { } formula || LooksAt(formula.Root) is not { } other
                    || owner.Encode(formula, place, Index, block.Row, block.Column) is not { Extra.Length: 0 } written)
                    return null;
                elsewhere |= other || Volatility.Calls(texts[i], block.Row, block.Column);
                tokens[i] = written;
            }
            return (tokens[0], tokens[1], elsewhere);
        }

        /// <summary>Whether a formula refers to another cell than its own; null where it refers to other sheets or workbooks, which the format does not have in rules.</summary>
        static bool? LooksAt(Node root)
        {
            var other = false;
            var stack = new Stack<Node>();
            stack.Push(root);
            while (stack.TryPop(out var node))
            {
                switch (node)
                {
                    case RefNode { Sheet: not null }:
                    case ErrorNode lost when !lost.Text.StartsWith('#'):
                        return null;
                    case RefNode reference:
                        other |= reference is not { Kind: RefKind.Cell, Row1: 0, Column1: 0, RowAbsolute1: false, ColumnAbsolute1: false };
                        break;
                    case NameNode or TableRefNode:
                        other = true;
                        break;
                    case FunctionNode function:
                        foreach (var argument in function.Arguments)
                            stack.Push(argument);
                        break;
                    case CallNode call:
                        stack.Push(call.Target);
                        foreach (var argument in call.Arguments)
                            stack.Push(argument);
                        break;
                    case BinaryNode binary:
                        stack.Push(binary.Left);
                        stack.Push(binary.Right);
                        break;
                    case UnaryNode unary:
                        stack.Push(unary.Operand);
                        break;
                    case PostfixNode postfix:
                        stack.Push(postfix.Operand);
                        break;
                    case ParenNode paren:
                        stack.Push(paren.Inner);
                        break;
                }
            }
            return other;
        }

        static string Reference(int row, int column, bool fixedRow = true, bool fixedColumn = true)
        {
            var letters = CellRef.ColumnName(column);
            return (fixedColumn ? "$" : "") + letters + (fixedRow ? "$" : "") + (row + 1).ToString(CultureInfo.InvariantCulture);
        }

        static string Reference(in RangeRef range) => Reference(range.Row, range.Column) + ":" + Reference(range.LastRow, range.LastColumn);

        /// <summary>The first or last of the values: compared with the last of those that count.</summary>
        static string First(XElement rule, in RangeRef range, string cell)
        {
            var (cells, rank, bottom) = (Reference(range), Rank(rule).ToString(CultureInfo.InvariantCulture), Flag(rule, "bottom"));
            var (pick, end, sign) = bottom ? ("SMALL", "MIN", ">=") : ("LARGE", "MAX", "<=");
            return Flag(rule, "percent")
                ? $"IF(INT(COUNT({cells})*{rank}%)>0,{pick}({cells},INT(COUNT({cells})*{rank}%)),{end}( {cells})){sign}{cell}"
                : $"{pick}(({cells}),MIN( {rank},COUNT({cells}))){sign}{cell}";
        }

        /// <summary>Above or below the average, or so many deviations from it.</summary>
        static string Average(XElement rule, List<RangeRef> ranges, string cell)
        {
            var above = Flag(rule, "aboveAverage", true);
            var cells = string.Join(',', ranges.Select(r => Reference(r)));
            if (Whole(rule, "stdDev", 0, 3) is > 0 and { } deviations)
                return $"({cell}-AVERAGE({cells})){(above ? ">=" : "<=")}STDEVP({cells})*({(above ? "" : "-")}{deviations.ToString(CultureInfo.InvariantCulture)})";
            var each = string.Join(',', ranges.Select(r => Reference(r)).Select(r => $"IF(ISERROR({r}),\"\",IF(ISBLANK({r}),\"\",{r}))"));
            return $"{cell}{(above ? ">" : "<")}{(Flag(rule, "equalAverage") ? "=" : "")}AVERAGE({each})";
        }

        /// <summary>How often a value stands in the ranges.</summary>
        static string Counted(List<RangeRef> ranges, string cell, string test) =>
            $"AND({string.Join('+', ranges.Select(r => $"COUNTIF({Reference(r)},{cell})"))}{test},NOT(ISBLANK({cell})))";

        // --------------------------------------------------------------------------------------------------------
        // Rules of later versions

        /// <summary>A rule as only later versions read it ([MS-XLS] 2.4.43 CF12); false for one the format has no place for.</summary>
        bool LaterRule(BiffWriter output, XElement rule, RuleBlock block, FormulaTokens first, FormulaTokens second, DifferentialFormat format)
        {
            var type = Text(rule, "type");
            var (kind, comparison) = type switch { "colorScale" => (3, 0), "dataBar" => (4, 0), "iconSet" => (6, 0), _ => Compared(rule) };
            // Among the later rules the first ten are a kind of their own.
            if (type == "top10")
                (kind, first, second) = (5, new([], []), new([], []));
            var more = new BiffWriter();
            switch (kind)
            {
                case 3 when !Scale(more, Child(rule, "colorScale"), block):
                case 4 when !Bar(more, Child(rule, "dataBar"), block):
                case 6 when !Icons(more, Child(rule, "iconSet"), block):
                    return false;
                case 5:
                    more.U16(4).U8(0).U8(Ranking(rule)).U16(Rank(rule));
                    break;
            }
            output.BeginFuture(Rt.Cf12).U8(kind).U8(comparison).U16(first.Parsed.Length).U16(second.Parsed.Length);
            if (kind is 3 or 4 or 6 || !format.HasAny)
                DifferentialFormat.None(output);
            else
                format.Write(output);
            output.Bytes(first.Parsed).Bytes(second.Parsed).U16(0).U8(1 | (kind is not (3 or 4 or 6) && Flag(rule, "stopIfTrue") ? 2 : 0));
            output.U16(Priority(rule)).U16(Template(rule));
            // What a rule for the first ten says stands behind it, not among the parameters of its kind.
            if (kind == 5)
                output.U8(16).Zeros(16);
            else
                Parameters(output, rule);
            output.Bytes(more.Written).End();
            return true;
        }

        /// <summary>
        /// A value a scale, a bar or an icon begins at ([MS-XLS] 2.5.39 CFVO): its kind, a formula or a number. Gives what it
        /// adds to the size that stands before the rule, which counts a number whether there is one or not; -1 where the
        /// format cannot hold it.
        /// </summary>
        int Threshold(BiffWriter output, XElement value, RuleBlock block)
        {
            var kind = Text(value, "type") switch { "num" => 1, "min" or "autoMin" => 2, "max" or "autoMax" => 3, "percent" => 4, "percentile" => 5, "formula" => 7, _ => 0 };
            if (kind == 0)
                return -1;
            output.U8(kind);
            var text = Child(value, "f")?.Value ?? Text(value, "val") ?? "0";
            if (kind is 2 or 3)
            {
                output.U16(0);
                return 11;
            }
            if (kind != 7 && double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) && double.IsFinite(number))
            {
                output.U16(0).F64(number);
                return 11;
            }
            if (owner.Encode(text, TokenPlace.Value, Index, block.Row, block.Column) is not { Extra.Length: 0 } formula)
                return -1;
            output.U16(formula.Parsed.Length).Bytes(formula.Parsed);
            return 3 + formula.Parsed.Length;
        }

        bool Scale(BiffWriter output, XElement? scale, RuleBlock block)
        {
            var values = Children(scale, "cfvo").ToList();
            var colors = Children(scale, "color").ToList();
            if (values.Count is not (2 or 3) || colors.Count != values.Count)
                return false;
            var size = output.Length;
            output.U16(0).U8(0).U8(values.Count).U8(values.Count).U8(3);
            var total = 4;
            double Place(int i) => (double)i / (values.Count - 1);
            for (var i = 0; i < values.Count; i++)
            {
                var takes = Threshold(output, values[i], block);
                if (takes < 0)
                    return false;
                total += takes + 8;
                output.F64(Place(i));
            }
            for (var i = 0; i < values.Count; i++)
            {
                output.F64(Place(i));
                StyleTable.LongColor(output, Stylesheet.ReadColor(colors[i]) ?? StyleColor.Automatic);
            }
            output.PutU16(size, total + 24 * values.Count);
            return true;
        }

        bool Bar(BiffWriter output, XElement? bar, RuleBlock block)
        {
            var values = Children(bar, "cfvo").ToList();
            if (values.Count != 2)
                return false;
            // How long the shortest and the longest are; what Excel 2010 says of the bar beside the rule goes before.
            var later = LaterBar(bar!.Parent);
            var (shortest, longest) = (Whole(later ?? bar, "minLength", 0, 100) ?? 10, Whole(later ?? bar, "maxLength", 0, 100) ?? 90);
            var size = output.Length;
            // The second bit says that the number is not shown (measured; the specification has it the other way round).
            output.U16(0).U8(0).U8(Flag(bar, "showValue", true) ? 0 : 2).U8(shortest).U8(longest);
            StyleTable.LongColor(output, Stylesheet.ReadColor(Child(bar, "color") ?? Child(bar, "fillColor")) ?? StyleColor.Automatic);
            var total = 20;
            foreach (var value in values)
            {
                var takes = Threshold(output, value, block);
                if (takes < 0)
                    return false;
                total += takes;
            }
            output.PutU16(size, total);
            return true;
        }

        /// <summary>What Excel 2010 says of the data bars of ordinary rules, by the names that tie the two.</summary>
        Dictionary<string, XElement>? laterBars;

        XElement? LaterBar(XElement? rule)
        {
            if (BookWriter.Extension(rule, "{B025F937-C7B1-47D3-B67F-A62EFF666E3E}")?.Value.Trim() is not { Length: > 0 } name)
                return null;
            if (laterBars == null)
            {
                laterBars = new Dictionary<string, XElement>(StringComparer.OrdinalIgnoreCase);
                foreach (var section in Children(Child(SheetExtension(LaterRules), "conditionalFormattings"), "conditionalFormatting"))
                {
                    foreach (var each in Children(section, "cfRule"))
                    {
                        if (Text(each, "id") is { } id && Child(each, "dataBar") is { } bar)
                            laterBars.TryAdd(id, bar);
                    }
                }
            }
            return laterBars.GetValueOrDefault(name);
        }

        bool Icons(BiffWriter output, XElement? icons, RuleBlock block)
        {
            var values = Children(icons, "cfvo").ToList();
            var set = IconSet(Text(icons, "iconSet"));
            // The sets of Excel 2010 and those put together by hand the format does not have.
            if (set < 0 || Flag(icons, "custom") || values.Count != IconSets[set][0] - '0')
                return false;
            var size = output.Length;
            output.U16(0).U8(0).U8(values.Count).U8(set).U8((Flag(icons, "showValue", true) ? 0 : 1) | (Flag(icons, "reverse") ? 4 : 0));
            var total = 4;
            foreach (var value in values)
            {
                var takes = Threshold(output, value, block);
                if (takes < 0)
                    return false;
                total += takes + 5;
                output.U8(Flag(value, "gte", true) ? 1 : 0).U32(0);
            }
            output.PutU16(size, total);
            return true;
        }
    }
}
