namespace FreeSlate.Pdf;

sealed partial class PdfCff
{
    // Type 2 charstrings use a shared operand stack across both types
    // of subroutine. The width may be consumed deep inside a call, even
    // by an endchar. Count stems to skip inline mask bytes correctly.
    // HarfBuzz remains responsible for the actual unhinted outlines.
    ref struct TypeTwo
    {
        readonly ReadOnlySpan<byte> data;
        readonly int[] global;
        readonly PrivateData fd;
        readonly bool cid;
        readonly Span<double> stack, transient;
        int top, stems, remaining;
        double width;
        bool measured, moved, masked;

        TypeTwo(ReadOnlySpan<byte> data, int[] global, PrivateData fd, bool cid,
                Span<double> stack, Span<double> transient, int remaining)
        {
            this.data = data;
            this.global = global;
            this.fd = fd;
            this.cid = cid;
            this.stack = stack;
            this.transient = transient;
            this.remaining = remaining;
            width = fd.Default;
        }

        public static double Measure(ReadOnlySpan<byte> data, int start, int end, int[] global,
                                     PrivateData fd, bool cid, ref int budget)
        {
            Span<double> operands = stackalloc double[48], transient = stackalloc double[32];
            transient.Clear();
            int allowance = Math.Min(65536,budget);
            var program = new TypeTwo(data,global,fd,cid,operands,transient,allowance);
            try
            {
                Require(end-start <= 65535 && program.Run(start,end,0));
                double result = program.width * fd.Scale;
                Require(double.IsFinite(result));
                return result;
            }
            finally
            {
                budget -= allowance-program.remaining;
                if (budget < 0) throw new InvalidDataException("CFF charstring validation work limit.");
            }
        }

        static void Require(bool ok)
        {
            if (!ok) throw new InvalidDataException("Invalid Type 2 charstring.");
        }

        void Push(double value)
        {
            Require(double.IsFinite(value));
            stack[top++] = value;
        }

        double Pop() => stack[--top];

        int Integer()
        {
            double value = Pop();
            Require(value == (int)value);
            return (int)value;
        }

        // The extra operand is always at the bottom and the operator
        // consuming the width also clears its entire argument list.
        void Width(bool present)
        {
            if (!measured && present)
            {
                width = fd.Nominal + stack[0];
                top--;
            }
            measured = true;
        }

        bool Run(int start, int end, int depth)
        {
            Require(depth <= 10 && start < end);
            var reader = new Reader(data[..end],start);
            while (reader.Position < end)
            {
                Require(--remaining >= 0);
                int op = reader.Byte();
                if (op == 255)
                {
                    Push((reader.U16() << 16 | reader.U16()) / 65536.0);
                    continue;
                }
                if (op >= 32 || op == 28)
                {
                    Push(reader.Number(op));
                    continue;
                }
                switch (op)
                {
                    case 10: case 29:
                        int[] offsets = op == 10 ? fd.Subrs : global;
                        int bias = (offsets.Length-1) switch { < 1240 => 107, < 33900 => 1131, _ => 32768 };
                        int at = checked(Integer()+bias);
                        Require(at >= 0 && at < offsets.Length-1);
                        if (Run(offsets[at],offsets[at+1],depth+1)) return true;
                        continue;
                    case 11:
                        Require(depth != 0);
                        return false;
                    case 12:
                        Escape(reader.Byte());
                        continue;
                    case 14:
                        Width(top is 1 or 5);
                        Require(top == 0 || !cid && top == 4);
                        return true;
                    case 1: case 3: case 18: case 23:
                    case 19: case 20:
                        Width(top%2 != 0);
                        bool mask = op is 19 or 20;
                        Require(top%2 == 0 && (mask || top > 0) && (top == 0 || !masked && !moved));
                        stems += top/2;
                        Require(stems <= 96);
                        if (mask)
                        {
                            Require(stems != 0);
                            reader.Position += (stems+7)/8;
                            masked = true;
                        }
                        break;
                    case 4: case 21: case 22:
                        int arguments = op == 21 ? 2 : 1;
                        Width(top == arguments+1);
                        Require(top == arguments);
                        moved = true;
                        break;
                    default:
                        Require(moved && op switch
                        {
                            5 => top >= 2 && top%2 == 0,
                            6 or 7 => top > 0,
                            8 => top >= 6 && top%6 == 0,
                            24 => top >= 8 && (top-2)%6 == 0,
                            25 => top >= 8 && top%2 == 0,
                            26 or 27 or 30 or 31 => top >= 4 && top%4 <= 1,
                            _ => false
                        });
                        break;
                }
                top = 0;
            }
            throw new InvalidDataException("Missing Type 2 return or endchar.");
        }

        void Escape(int op)
        {
            double b;
            switch (op)
            {
                case 0: break; // deprecated dotsection
                case 3: b = Pop(); Push(Pop() != 0 && b != 0 ? 1 : 0); break;
                case 4: b = Pop(); Push(Pop() != 0 || b != 0 ? 1 : 0); break;
                case 5: Push(Pop() == 0 ? 1 : 0); break;
                case 9: Push(Math.Abs(Pop())); break;
                case 10: Push(Pop()+Pop()); break;
                case 11: b = Pop(); Push(Pop()-b); break;
                case 12: b = Pop(); Push(Pop()/b); break;
                case 14: Push(-Pop()); break;
                case 15: Push(Pop() == Pop() ? 1 : 0); break;
                case 18: Pop(); break;
                case 20: transient[Integer()] = Pop(); break;
                case 21: Push(transient[Integer()]); break;
                case 22:
                    double y = Pop(), x = Pop(), second = Pop(), first = Pop();
                    Push(x <= y ? first : second);
                    break;
                case 23: Push(.5); break; // deterministic choice in (0,1]
                case 24: Push(Pop()*Pop()); break;
                case 26: Push(Math.Sqrt(Pop())); break;
                case 27: Push(stack[top-1]); break;
                case 28:
                    b = Pop();
                    double a = Pop();
                    Push(b);
                    Push(a);
                    break;
                case 29:
                    int i = Math.Max(0,Integer());
                    Require(i < top);
                    Push(stack[top-1-i]);
                    break;
                case 30:
                    int amount = Integer(), count = Integer();
                    Require(count > 0 && count <= top);
                    int split = ((amount%count)+count)%count;
                    var items = stack.Slice(top-count,count);
                    items.Reverse();
                    items[..split].Reverse();
                    items[split..].Reverse();
                    break;
                case 34: case 35: case 36: case 37:
                    Require(moved && top == (op switch { 34 => 7, 35 => 13, 36 => 9, _ => 11 }));
                    top = 0;
                    break;
                default: throw new InvalidDataException("Unknown Type 2 operator.");
            }
        }
    }
}
