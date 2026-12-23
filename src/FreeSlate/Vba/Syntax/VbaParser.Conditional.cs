namespace FreeSlate.Vba.Syntax;

sealed partial class VbaParser
{
    /// <summary>
    /// Conditional compilation ([MS-VBAL] 3.4): takes out the lines of #If … #End If that do not count, and the lines that say so. What is
    /// left out is not even read, so anything may stand there that breaks into tokens.
    /// </summary>
    sealed class Conditional
    {
        readonly VbaParser parser;
        readonly Dictionary<string, VbaValue> constants = new(StringComparer.OrdinalIgnoreCase)
        {
            // What Office 365 of 64 bits sets: the number 1 and not True, so that "Win64 = True" does not hold and "Not VBA7" does.
            ["VBA6"] = VbaValue.Integer(1), ["VBA7"] = VbaValue.Integer(1), ["Win32"] = VbaValue.Integer(1), ["Win64"] = VbaValue.Integer(1), ["Win16"] = VbaValue.Integer(0), ["Mac"] = VbaValue.Integer(0),
        };

        /// <summary>A block open here: whether its lines count, whether one of its parts did, whether the block itself stands among lines that count.</summary>
        readonly Stack<(bool Counts, bool Taken, bool Outside, bool HasElse, int Start, int End)> blocks = new();

        public Conditional(VbaParser parser, string projectConstants)
        {
            this.parser = parser;
            foreach (var part in projectConstants.Split(':', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries))
            {
                var equals = part.IndexOf('=');
                if (equals > 0 && int.TryParse(part.AsSpan(equals + 1).Trim(), System.Globalization.NumberStyles.AllowLeadingSign, System.Globalization.CultureInfo.InvariantCulture, out var number))
                    constants[part[..equals].TrimEnd()] = number;
            }
        }

        /// <summary>The names of the constants the module sets.</summary>
        readonly HashSet<string> own = new(StringComparer.OrdinalIgnoreCase);

        bool Counts => blocks.Count == 0 || blocks.Peek().Counts;

        public void Run()
        {
            var all = parser.module.Tokens;
            for (var at = 0; at < all.Count;)
            {
                var end = at;
                while (all[end].Kind != VbaTokenKind.EndOfLine)
                    end++;
                var first = at;
                while (all[first].Kind == VbaTokenKind.Comment)
                    first++;
                if (first < end && all[first].Is('#') && IsDirective(all, first + 1))
                {
                    if (parser.marks == null)
                        Directive(all, first + 1, end);
                    else
                        Check(all, first + 1, end);
                }
                else if (Counts)
                {
                    for (var i = at; i <= end; i++)
                    {
                        if (all[i].Kind != VbaTokenKind.Comment)
                            parser.tokens.Add(all[i]);
                    }
                }
                at = end + 1;
            }
            foreach (var (_, _, _, _, start, end) in blocks)
                parser.Note(VbaErrorCode.ConditionalIf, start, end, foundAt: 0);
            // The parser wants an end behind the last line, and one more to look ahead.
            if (parser.tokens.Count == 0 || parser.tokens[^1].Kind != VbaTokenKind.EndOfLine)
                parser.tokens.Add(all[^1]);
            var last = parser.module.Text.Length;
            parser.tokens.Add(new VbaToken(VbaTokenKind.EndOfLine, last, 0));
        }

        static bool IsDirective(List<VbaToken> all, int at) => all[at].Word is VbaWord.If or VbaWord.ElseIf or VbaWord.Else or VbaWord.EndIf or VbaWord.Const || all[at].Word == VbaWord.End && all[at + 1].Word == VbaWord.If;

        /// <summary>For an editor: whether the line can be read.</summary>
        void Check(List<VbaToken> all, int at, int end)
        {
            var reader = new VbaParser(parser.name, parser.text, parser.module.Tokens, parser.module.LineStarts) { marks = parser.marks };
            reader.tokens.AddRange(all.GetRange(at, end - at).Where(t => t.Kind != VbaTokenKind.Comment));
            reader.tokens.Add(all[end]);
            reader.tokens.Add(all[end]);
            try
            {
                switch (reader.Take().Word)
                {
                    case VbaWord.Const:
                        reader.TakeName();
                        reader.Need('=');
                        reader.ReadExpression();
                        break;
                    case VbaWord.If or VbaWord.ElseIf:
                        reader.ReadExpression();
                        reader.Need(VbaWord.Then);
                        break;
                    case VbaWord.End:
                        reader.at++;
                        break;
                }
                reader.NeedLineEnd();
            }
            catch (Refused refused)
            {
                parser.Note(refused);
            }
        }

        void Directive(List<VbaToken> all, int at, int end)
        {
            var (start, stop) = (all[at - 1].Start, all[end - 1].End);
            // The line is read by a parser of its own: its tokens and nothing behind them.
            var word = all[at].Word;
            var line = all.GetRange(at + 1, end - at - 1).Where(t => t.Kind != VbaTokenKind.Comment).ToList();
            line.Add(all[end]);
            line.Add(all[end]);
            try
            {
                switch (word)
                {
                    case VbaWord.Const:
                        if (line[0].Kind != VbaTokenKind.Name || !line[1].Is('='))
                            parser.Note(VbaErrorCode.ConditionalConstant, start, stop);
                        else if (Counts)
                        {
                            // Those of the project may be set anew, one of the module only once.
                            if (!own.Add(parser.TextOf(line[0])))
                                parser.Note(VbaErrorCode.ConstantTwice, line[0].Start, line[0].End, parser.TextOf(line[0]));
                            constants[parser.TextOf(line[0])] = Evaluate(line, 2, start, stop, false);
                        }
                        break;
                    case VbaWord.If:
                    {
                        var outside = Counts;
                        var holds = outside && Holds(line, start, stop);
                        blocks.Push((holds, holds, outside, false, start, stop));
                        break;
                    }
                    case VbaWord.ElseIf:
                    {
                        if (blocks.Count == 0 || blocks.Peek().HasElse)
                        {
                            parser.Note(VbaErrorCode.ConditionalElseIf, start, stop, foundAt: 0);
                            break;
                        }
                        var block = blocks.Pop();
                        var holds = block.Outside && !block.Taken && Holds(line, start, stop);
                        blocks.Push((holds, block.Taken || holds, block.Outside, false, block.Start, block.End));
                        break;
                    }
                    case VbaWord.Else:
                    {
                        if (blocks.Count == 0 || blocks.Peek().HasElse)
                        {
                            parser.Note(VbaErrorCode.ConditionalElse, start, stop, foundAt: 0);
                            break;
                        }
                        var block = blocks.Pop();
                        blocks.Push((block.Outside && !block.Taken, true, block.Outside, true, block.Start, block.End));
                        break;
                    }
                    default:
                        if (blocks.Count == 0)
                            parser.Note(VbaErrorCode.ConditionalEndIf, start, stop, foundAt: 0);
                        else
                            blocks.Pop();
                        break;
                }
            }
            catch (Refused refused)
            {
                // An #If that does not read begins no block: Office says first that its #End If ends nothing. One whose condition is no value does.
                parser.Note(refused);
                if (word == VbaWord.If && refused.What.Code is VbaErrorCode.TypeMismatch or VbaErrorCode.DivisionByZero or VbaErrorCode.Overflow or VbaErrorCode.ConstantRequired)
                    blocks.Push((false, false, Counts, false, start, stop));
            }
        }

        bool Holds(List<VbaToken> line, int start, int end) => Work(() => Evaluate(line, 0, start, end, true).ToBoolean(), start, end);

        VbaValue Evaluate(List<VbaToken> line, int from, int start, int end, bool then)
        {
            var reader = new VbaParser(parser.name, parser.text, parser.module.Tokens, parser.module.LineStarts);
            reader.tokens.AddRange(line.Skip(from));
            var expression = reader.ReadExpression();
            if (then)
                reader.Need(VbaWord.Then);
            reader.NeedLineEnd();
            return Work(() => Evaluate(expression), start, end);
        }

        static T Work<T>(Func<T> work, int start, int end)
        {
            try
            {
                return work();
            }
            catch (VbaException e)
            {
                throw new Refused(e.Number switch { VbaErrors.DivisionByZero => VbaErrorCode.DivisionByZero, VbaErrors.Overflow => VbaErrorCode.Overflow, _ => VbaErrorCode.TypeMismatch }, start, end, null);
            }
        }

        /// <summary>The operators and functions constants of compilation may have; a name nobody set is 0.</summary>
        VbaValue Evaluate(Expression expression)
        {
            var region = VbaRegion.English;
            switch (expression)
            {
                case LiteralExpression literal:
                    return literal.Value;
                case ParenthesizedExpression inner:
                    return Evaluate(inner.Inner);
                case NameExpression name:
                    return constants.TryGetValue(name.Name, out var known) ? known : VbaValue.Integer(0);
                case IndexExpression { Target: NameExpression function, Arguments: [{ Name: null, Value: { } argument }] } when ConstantFunctions.Has(function.Name):
                    return ConstantFunctions.Call(function.Name, Evaluate(argument));
                case UnaryExpression unary:
                    var operand = Evaluate(unary.Operand);
                    return unary.Operator switch { Operator.Negate => VbaOperators.Negate(operand, false, region), Operator.Not => VbaOperators.Not(operand, region), _ => operand };
                case BinaryExpression { Operator: Operator.Is }:
                    throw VbaErrors.Mismatch();
                case BinaryExpression binary:
                    return VbaOperators.Binary(binary.Operator, Evaluate(binary.Left), Evaluate(binary.Right), false, region, false);
                default:
                    throw new Refused(VbaErrorCode.ConstantRequired, expression.Start, expression.End, null);
            }
        }
    }
}
