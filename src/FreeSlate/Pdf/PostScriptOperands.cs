using System.Globalization;

namespace FreeSlate;

// Local evidence for 8.8.2. Track literal operands through a small, fixed
// set of standard stack operations. No procedures, strings, dictionary
// entries or unrecognised operators are executed. A barrier drops the
// evidence instead of guessing its effect on the next resource lookup.
sealed class PostScriptOperands
{
    enum Kind { Unknown, Name, Text, Number, ArrayStart, Matrix }
    readonly record struct Value(Kind Kind,string? Text=null,int? Integer=null)
    {
        internal string? Key => Kind is Kind.Name or Kind.Text ? Text : null;
    }

    readonly Value[] stack=new Value[128];
    readonly Dictionary<string,Value> bindings=new(StringComparer.Ordinal);
    int count,work=1_000_000;

    public bool Exhausted => work<0;

    void Reset()
    {
        count=0;
        bindings.Clear();
    }

    Value Pop() => count>0 ? stack[--count] : default;

    void Push(Value value)
    {
        if (count>=stack.Length)
        {
            Reset();
            return;
        }
        stack[count++]=value;
    }

    void FinishArray()
    {
        // Only a bracketed array of six numeric constants can be the
        // matrix operand in this subset. Nested or computed arrays do
        // not supply a font name or a scale.
        int last=count;
        bool numbers=true;
        while (count>0 && --work>=0)
        {
            var value=Pop();
            if (value.Kind==Kind.ArrayStart)
            {
                Push(numbers && last-count==7 ? new(Kind.Matrix) : default);
                return;
            }
            numbers &= value.Kind==Kind.Number;
        }
        Reset();
    }

    public (string? Category,string? Key) Trace(PostScriptToken token)
    {
        if (--work<0) return default;
        if (token.Literal!=null)
        {
            Push(new(token.StringOperand ? Kind.Text : Kind.Name,token.Literal));
            return default;
        }
        string? op=token.Operator;
        if (token.Numeric)
        {
            Push(new(Kind.Number,Integer:int.TryParse(op,NumberStyles.AllowLeadingSign,
                CultureInfo.InvariantCulture,out int i) ? i : null));
            return default;
        }
        if (op!=null && bindings.TryGetValue(op,out var defined))
        {
            Push(defined);
            return default;
        }
        switch (op)
        {
            case "[":
                Push(new(Kind.ArrayStart));
                break;
            case "]":
                FinishArray();
                break;
            case "dup" when count>0:
                Push(stack[count-1]);
                break;
            case "exch" when count>=2:
                (stack[count-2],stack[count-1])=(stack[count-1],stack[count-2]);
                break;
            case "pop" when count>0:
                count--;
                break;
            case "index":
            {
                int index=Pop().Integer ?? -1;
                if (index<0 || index>=count) Reset();
                else Push(stack[count-index-1]);
                break;
            }
            case "roll":
            {
                int? shift=Pop().Integer, length=Pop().Integer;
                if (shift is not int j || length is not int n || n<1 || n>count || (work-=n)<0)
                    Reset();
                else
                {
                    int r=(j%n+n)%n;
                    var span=stack.AsSpan(count-n,n);
                    span.Reverse();
                    span[..r].Reverse();
                    span[r..].Reverse();
                }
                break;
            }
            case "getinterval":
            {
                int? length=Pop().Integer, start=Pop().Integer;
                var source=Pop();
                if (source.Kind==Kind.Text && start is int i && length is int n && i>=0 && n>=0 &&
                    i<=source.Text!.Length-n && (work-=n)>=0)
                    Push(new(Kind.Text,source.Text.Substring(i,n)));
                else Reset();
                break;
            }
            case "copy":
            {
                int n=Pop().Integer ?? -1;
                if (n<0 || n>count || count+n>stack.Length || (work-=n)<0) Reset();
                else
                {
                    Array.Copy(stack,count-n,stack,count,n);
                    count+=n;
                }
                break;
            }
            case "clear":
                count=0;
                break;
            case "cvn":
            {
                var value=Pop();
                if (value.Kind==Kind.Text) Push(new(Kind.Name,value.Text));
                else Reset();
                break;
            }
            case "def":
            {
                var value=Pop();
                var key=Pop();
                if (key.Kind==Kind.Name && value.Kind is Kind.Name or Kind.Text or Kind.Number &&
                    bindings.Count<128) bindings[key.Text!]=value;
                else Reset();
                break;
            }
            case "load":
            {
                string? key=Pop().Key;
                if (key!=null && bindings.TryGetValue(key,out var value)) Push(value);
                else Push(default);
                return ("ProcSet",key);
            }
            case "where":
            {
                string? key=Pop().Key;
                count=0;
                return ("ProcSet",key);
            }
            case "findfont":
            {
                string? key=Pop().Key;
                Push(default);
                return ("Font",key);
            }
            case "selectfont":
            {
                var scale=Pop();
                string? key=Pop().Key;
                return scale.Kind is Kind.Number or Kind.Matrix ? ("Font",key) : default;
            }
            case "findresource" or "resourcestatus":
            {
                string? category=Pop().Key;
                string? key=Pop().Key;
                if (op=="findresource") Push(default);
                else count=0;
                return (category,key);
            }
            default:
                // Procedure boundaries, immediate names, dictionary changes,
                // external input and all unsupported data flow end the span.
                Reset();
                break;
        }
        return default;
    }
}
