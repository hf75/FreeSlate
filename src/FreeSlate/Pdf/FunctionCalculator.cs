using System.Globalization;
using System.Text;

namespace FreeSlate.Pdf;

// ISO 32000-1, 7.10.5, Table 42. A calculator stream is a closed arithmetic
// expression. Braces are conditional syntax only. No PostScript runtime, names,
// executable objects, loops, or calls are exposed to the stream.
sealed class PdfCalculator
{
    enum Kind { Real, Integer, Boolean }
    readonly record struct Value(double Number, Kind Kind)
    {
        public double Numeric => Kind != Kind.Boolean ? Number : throw Invalid("expected a number");
        public int Int => Kind == Kind.Integer ? (int)Number : throw Invalid("expected an integer");
        public bool Bool => Kind == Kind.Boolean ? Number != 0 : throw Invalid("expected a Boolean");
    }
    readonly record struct Instruction(string Op, Value Literal = default, int Target = 0);
    readonly List<Instruction> code = [];
    readonly int outputs;
    internal int BraceDepth { get; private set; } = 1;
    static InvalidDataException Invalid(string reason) => new($"Invalid PDF calculator expression: {reason}.");

    public PdfCalculator(byte[] source, int outputs)
    {
        if (source.Length > 256 * 1024) throw new InvalidDataException("Calculator stream limit.");
        this.outputs = outputs;
        int pos = 0;
        InvalidDataException Syntax() => Invalid($"syntax error near decoded byte {pos}");
        string Next()
        {
            while (pos < source.Length)
            {
                if (Lexer.Space(source[pos])) { pos++; continue; }
                if (source[pos] == '%')
                {
                    while (pos < source.Length && source[pos] is not (10 or 13)) pos++;
                    continue;
                }
                int start = pos++;
                if (source[start] is not (123 or 125))
                    while (pos < source.Length && !Lexer.Space(source[pos]) && source[pos] is not (123 or 125 or 37)) pos++;
                if (pos - start > 128) throw new InvalidDataException("Calculator token length limit.");
                return Encoding.ASCII.GetString(source, start, pos - start);
            }
            return "";
        }

        // The outer pair counts as level one. Each open conditional stores
        // the jump to patch when its closing brace and operator are known.
        // The second arm of ifelse replaces the first at the same depth.
        void ReadProgram()
        {
            var blocks = new Stack<(int Index, bool SecondArm)>();
            while (true)
            {
                string word = Next();
                if (word == "}")
                {
                    if (!blocks.TryPop(out var block)) return;
                    string after = Next();
                    if (block.SecondArm)
                    {
                        if (after != "ifelse") throw Syntax();
                        code[block.Index] = new("else", Target: code.Count);
                    }
                    else if (after == "if") code[block.Index] = new("if", Target: code.Count);
                    else if (after == "{")
                    {
                        if (code.Count >= 8192) throw new InvalidDataException("Calculator instruction limit.");
                        blocks.Push((code.Count, true));
                        code.Add(default);
                        code[block.Index] = new("if", Target: code.Count);
                    }
                    else throw Syntax();
                    continue;
                }
                if (word == "") throw Syntax();
                if (code.Count >= 8192) throw new InvalidDataException("Calculator instruction limit.");
                if (word == "{")
                {
                    blocks.Push((code.Count, false));
                    BraceDepth = Math.Max(BraceDepth, blocks.Count + 1);
                    code.Add(default);
                }
                else if (int.TryParse(word, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out int i))
                    code.Add(new("", new(i, Kind.Integer)));
                // Table 42 borrows operator semantics from PostScript. Operands
                // use PDF lexical rules, so e.g. 1e-3 and 16#FF are invalid.
                else if (double.TryParse(word, NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint,
                    CultureInfo.InvariantCulture, out double d) && double.IsFinite(d))
                    code.Add(new("", new(d, Kind.Real)));
                else if (word is "true" or "false") code.Add(new("", new(word == "true" ? 1 : 0, Kind.Boolean)));
                else if (word is "abs" or "add" or "atan" or "ceiling" or "cos" or "cvi" or "cvr" or "div" or "exp"
                    or "floor" or "idiv" or "ln" or "log" or "mod" or "mul" or "neg" or "round" or "sin" or "sqrt"
                    or "sub" or "truncate" or "and" or "bitshift" or "eq" or "ge" or "gt" or "le" or "lt"
                    or "ne" or "not" or "or" or "xor" or "copy" or "dup" or "exch" or "index" or "pop" or "roll")
                    code.Add(new(word));
                else throw Syntax();
            }
        }

        if (Next() != "{") throw Syntax();
        ReadProgram();
        if (Next() != "") throw Syntax();
    }

    // One prepared program belongs to one page interpreter. Reuse its bounded
    // stack between pixels. All jumps go forward, including nested branches.
    internal const int StackCapacity = 256;
    readonly Value[] stack = new Value[StackCapacity];

    public double[] Evaluate(double[] input, ref long budget)
    {
        int count = 0;
        Value Pop() => count == 0 ? throw Invalid("stack underflow") : stack[--count];
        void Push(Value v)
        {
            if (count == stack.Length) throw Invalid("stack overflow");
            if (!double.IsFinite(v.Number)) throw Invalid("undefined arithmetic result");
            stack[count++] = v;
        }
        void Number(double d, Kind kind = Kind.Real) =>
            Push(new(d, d is < int.MinValue or > int.MaxValue ? Kind.Real : kind));
        void Bool(bool b) => Push(new(b ? 1 : 0, Kind.Boolean));
        foreach (double x in input) Number(x);
        const double degree = Math.PI / 180;
        int pc = 0;
        while (pc < code.Count)
        {
            if (--budget < 0) throw new InvalidDataException("PDF calculator evaluation limit.");
            var instruction = code[pc++];
            string op = instruction.Op;
            if (op == "") { Push(instruction.Literal); continue; }
            if (op == "else") { pc = instruction.Target; continue; }
            var b = Pop();
            switch (op)
            {
                case "if": if (!b.Bool) pc = instruction.Target; break;
                case "pop": break;
                case "dup": Push(b); Push(b); break;
                case "exch": var top = Pop(); Push(b); Push(top); break;
                case "index":
                    if (b.Int < 0 || b.Int >= count) throw Invalid("index outside operand stack");
                    Push(stack[count - b.Int - 1]);
                    break;
                case "copy":
                    if (b.Int < 0 || b.Int > count) throw Invalid("invalid copy count");
                    if (count + b.Int > stack.Length) throw Invalid("stack overflow");
                    Array.Copy(stack, count - b.Int, stack, count, b.Int);
                    count += b.Int;
                    break;
                case "roll":
                    int n = Pop().Int, displacement = b.Int;
                    if (n < 0 || n > count) throw Invalid("invalid roll count");
                    if (n == 0) break;
                    int move = (displacement % n + n) % n;
                    var slice = stack.AsSpan(count - n, n);
                    slice.Reverse();
                    slice[..move].Reverse();
                    slice[move..].Reverse();
                    break;
                case "abs": Number(Math.Abs(b.Numeric), b.Kind); break;
                case "ceiling": Number(Math.Ceiling(b.Numeric), b.Kind); break;
                case "cos": Number(double.CosPi((b.Numeric % 360) / 180)); break;
                case "cvi":
                    if (Math.Truncate(b.Numeric) is < int.MinValue or > int.MaxValue) throw Invalid("cvi out of range");
                    Number(Math.Truncate(b.Numeric), Kind.Integer);
                    break;
                case "cvr": Number(b.Numeric); break;
                case "floor": Number(Math.Floor(b.Numeric), b.Kind); break;
                case "ln": Number(Math.Log(b.Numeric)); break;
                case "log": Number(Math.Log10(b.Numeric)); break;
                case "neg": Number(-b.Numeric, b.Kind); break;
                case "not":
                    if (b.Kind == Kind.Boolean) Bool(!b.Bool);
                    else Number(~b.Int, Kind.Integer);
                    break;
                case "round":
                    // Ties round towards +infinity, even for negative values.
                    double floor = Math.Floor(b.Numeric);
                    Number(b.Numeric - floor < 0.5 ? floor : floor + 1, b.Kind);
                    break;
                case "sin": Number(double.SinPi((b.Numeric % 360) / 180)); break;
                case "sqrt": Number(Math.Sqrt(b.Numeric)); break;
                case "truncate": Number(Math.Truncate(b.Numeric), b.Kind); break;
                default:
                    var a = Pop();
                    var kind = a.Kind == b.Kind ? a.Kind : Kind.Real;
                    switch (op)
                    {
                        case "add": Number(a.Numeric + b.Numeric, kind); break;
                        case "sub": Number(a.Numeric - b.Numeric, kind); break;
                        case "mul": Number(a.Numeric * b.Numeric, kind); break;
                        case "div": Number(a.Numeric / b.Numeric); break;
                        case "exp": Number(Math.Pow(a.Numeric, b.Numeric)); break;
                        case "idiv":
                            if (b.Int == 0 || a.Int == int.MinValue && b.Int == -1) throw Invalid("undefined integer quotient");
                            Number(a.Int / b.Int, Kind.Integer);
                            break;
                        case "mod": Number((double)a.Int % b.Int, Kind.Integer); break;
                        case "atan":
                            if (a.Numeric == 0 && b.Numeric == 0) throw Invalid("undefined angle");
                            double angle = Math.Atan2(a.Numeric, b.Numeric) / degree;
                            Number(angle < 0 ? angle + 360 : angle);
                            break;
                        case "eq" or "ne":
                            bool equal = a.Number == b.Number && (a.Kind == Kind.Boolean) == (b.Kind == Kind.Boolean);
                            Bool(op == "eq" ? equal : !equal);
                            break;
                        case "lt": Bool(a.Numeric < b.Numeric); break;
                        case "le": Bool(a.Numeric <= b.Numeric); break;
                        case "gt": Bool(a.Numeric > b.Numeric); break;
                        case "ge": Bool(a.Numeric >= b.Numeric); break;
                        case "and" or "or" or "xor":
                            if (kind == Kind.Boolean)
                                Bool(op == "and" ? a.Bool & b.Bool : op == "or" ? a.Bool | b.Bool : a.Bool ^ b.Bool);
                            else Number(op == "and" ? a.Int & b.Int : op == "or" ? a.Int | b.Int : a.Int ^ b.Int, Kind.Integer);
                            break;
                        case "bitshift":
                            int v = a.Int, shift = b.Int;
                            Number(shift is <= -32 or >= 32 ? 0 : shift < 0 ? v >>> -shift : v << shift, Kind.Integer);
                            break;
                        default: throw Invalid("unknown operator");
                    }
                    break;
            }
        }
        if (count != outputs) throw Invalid($"expected {outputs} outputs, found {count}");
        var result = new double[outputs];
        for (int i = outputs - 1; i >= 0; i--) result[i] = Pop().Numeric;
        return result;
    }
}
