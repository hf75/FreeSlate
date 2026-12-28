using System.Globalization;
using System.Text;

namespace FreeSlate;

/// <summary>An opt-in adapter for the predefined Acrobat form calculations
/// and formatting calls. Parses a single literal call. No ECMAScript engine,
/// object access, dynamic expressions, file or network operations.</summary>
public sealed class PdfFormulas : IPdfFieldHandler
{
    public static PdfFormulas Standard { get; } = new();
    public bool Allow(PdfFieldTrigger action) => action.Trigger is "K" or "V" or "C" or "F";

    sealed class LiteralCall(string source)
    {
        int at;
        char Current => at < source.Length ? source[at] : '\0';
        void Skip() { while (char.IsWhiteSpace(Current)) at++; }
        bool Eat(char wanted)
        {
            Skip();
            if (Current != wanted) return false;
            at++;
            return true;
        }
        void Need(char c)
        {
            if (!Eat(c)) throw new FormatException();
        }
        string Word()
        {
            Skip();
            int begin = at;
            while (char.IsAsciiLetterOrDigit(Current) || Current == '_') at++;
            return at > begin ? source[begin..at] : throw new FormatException();
        }
        string Quoted()
        {
            char quote = source[at++];
            var value = new StringBuilder();
            while (at < source.Length)
            {
                char c = source[at++];
                if (c == quote) return value.ToString();
                if (c is '\r' or '\n' or '\0') throw new FormatException();
                if (c == '\\')
                {
                    if (at >= source.Length) throw new FormatException();
                    c = source[at++] switch
                    {
                        'n' => '\n', 'r' => '\r', 't' => '\t', '\\' => '\\', '/' => '/', '"' => '"', '\'' => '\'',
                        'u' => Hex(4), 'x' => Hex(2), _ => throw new FormatException()
                    };
                }
                value.Append(c);
            }
            throw new FormatException();
        }
        char Hex(int count)
        {
            if (at + count > source.Length || !ushort.TryParse(source.AsSpan(at,count),NumberStyles.HexNumber,
                CultureInfo.InvariantCulture,out ushort value) || value == 0) throw new FormatException();
            at += count;
            return (char)value;
        }
        object Literal(bool allowArray)
        {
            Skip();
            if (Current is '\'' or '"') return Quoted();
            if (Current is '[' or 'n' && allowArray)
            {
                char close = ']';
                if (!Eat('['))
                {
                    if (Word() != "new" || Word() != "Array") throw new FormatException();
                    Need('(');
                    close = ')';
                }
                var array = new List<string>();
                if (!Eat(close))
                {
                    do
                    {
                        if (array.Count >= 4096 || Literal(false) is not string item) throw new FormatException();
                        array.Add(item);
                    } while (Eat(','));
                    Need(close);
                }
                return array.ToArray();
            }
            if (Current is 't' or 'f')
                return Word() switch { "true" => true, "false" => false, _ => throw new FormatException() };
            int start = at;
            if (Current is '-' or '+') at++;
            while (char.IsAsciiDigit(Current) || Current is '.' or 'e' or 'E' or '-' or '+') at++;
            return decimal.Parse(source.AsSpan(start,at-start),NumberStyles.Float,CultureInfo.InvariantCulture);
        }

        public (string Name,object[] Args) Read()
        {
            var name = Word();
            var items = new List<object>();
            Need('(');
            if (!Eat(')'))
            {
                do
                {
                    if (items.Count >= 16) throw new FormatException();
                    items.Add(Literal(true));
                } while (Eat(','));
                Need(')');
            }
            Eat(';');
            Skip();
            if (at != source.Length) throw new FormatException();
            return (name,items.ToArray());
        }
    }

    static readonly CultureInfo Culture = CultureInfo.InvariantCulture;
    static readonly string[] Dates = ["m/d","m/d/yy","mm/dd/yy","mm/yy","d-mmm","d-mmm-yy","dd-mmm-yy",
        "yy-mm-dd","mmm-yy","mmmm-yy","mmm d, yyyy","mmmm d, yyyy","m/d/yy h:MM tt","m/d/yy HH:MM"];
    static readonly string[] Times = ["HH:MM","h:MM tt","HH:MM:ss","h:MM:ss tt"];
    static string DateFormat(string pattern)
    {
        if (pattern.Length is <1 or >80) throw new FormatException();
        var result = new StringBuilder();
        bool quoted = false;
        foreach (char c in pattern)
        {
            if (c == '\'') quoted = !quoted;
            if (quoted || c == '\'') result.Append(c);
            else result.Append(c switch
            {
                'm' => 'M','M' => 'm', 'd' or 'y' or 'h' or 'H' or 's' or 't' or ' ' or '/' or '.' or '-' or ',' or ':' => c,
                _ => throw new FormatException()
            });
        }
        return !quoted ? result.ToString() : throw new FormatException();
    }

    // Treat empty numeric operands and unselected buttons as zero.
    static bool Numeric(string source, int style, out decimal amount)
    {
        amount = 0;
        var s = source.Trim();
        if (s is "" or "Off") return true;
        if (s.Length > 256) return false;
        if (s.EndsWith('%')) s = s[..^1].TrimEnd();
        var numbers = (NumberFormatInfo)Culture.NumberFormat.Clone();
        bool comma = style is 2 or 3 || style < 0 && s.Contains(',') && !s.Contains('.');
        numbers.NumberDecimalSeparator = comma ? "," : ".";
        numbers.NumberGroupSeparator = style == 4 ? "'" : comma ? "." : ",";
        var format = NumberStyles.Float | NumberStyles.AllowParentheses;
        if (style is 0 or 2 or 4 || style < 0) format |= NumberStyles.AllowThousands;
        return decimal.TryParse(s,format,numbers,out amount);
    }

    static PdfFieldResponse Calculate(PdfFieldEvent request,object[] args)
    {
        if (args is not [string fn,var fields]) return PdfFieldResponse.Ignored;
        string[] names = fields switch
        {
            string s => s.Split([',',' ','\t'],StringSplitOptions.RemoveEmptyEntries),
            string[] a => a, _ => []
        };
        if (names.Length is 0 or >4096 || fn is not ("SUM" or "PRD" or "AVG" or "MIN" or "MAX"))
            return PdfFieldResponse.Ignored;
        decimal total = fn == "PRD" ? 1 : 0;
        for (int i = 0; i < names.Length; i++)
        {
            var data = request.ReadField(names[i]);
            if (data.Count != 1 || !Numeric(data[0],-1,out decimal x)) x = 0;
            total = fn switch
            {
                "PRD" => total*x,
                "MIN" => i == 0 ? x : Math.Min(total,x),
                "MAX" => i == 0 ? x : Math.Max(total,x),
                _ => total+x
            };
        }
        if (fn == "AVG") total /= names.Length;
        return PdfFieldResponse.Replace(total.ToString("0.############################",Culture));
    }

    static int Index(object arg,int max)
    {
        return arg is decimal number && number >= 0 && number <= max && number == (int)number
            ? (int)number : throw new FormatException();
    }

    static PdfFieldResponse Number(string text,object[] args,bool percent,bool format,bool commit)
    {
        if (percent ? args.Length != 2 : args is not [_,_,_,_,string,bool]) return PdfFieldResponse.Ignored;
        int decimals = Index(args[0],28), separator = Index(args[1],4);
        int negative = percent ? 0 : Index(args[2],3);
        if (!commit && text is "-" or "+" or "." or ",") return new(true);
        if (text.Length == 0) return new(true);
        // A value has a decimal point in the file, whatever its format shows, and a program gives it like that. Only several
        // points, or a comma after them, can stand between the thousands.
        int inputStyle = separator is 2 or 3 && !text.Contains(',') && (format || text.Count('.') < 2) ? 1 : separator;
        if (text == "Off" || !Numeric(text,inputStyle,out decimal amount))
            return format ? PdfFieldResponse.Ignored : PdfFieldResponse.Reject;
        if (!format)
        {
            if (percent && text.TrimEnd().EndsWith('%')) amount /= 100;
            return commit ? PdfFieldResponse.Replace(amount.ToString("0.############################",Culture)) : new(true);
        }
        if (percent) amount *= 100;
        var numbers = (NumberFormatInfo)Culture.NumberFormat.Clone();
        if (separator is 2 or 3) (numbers.NumberDecimalSeparator,numbers.NumberGroupSeparator) = (",",".");
        if (separator == 4) numbers.NumberGroupSeparator = "'";
        var output = Math.Abs(amount).ToString((separator is 1 or 3 ? "F" : "N")+decimals,numbers);
        if (percent) output += "%";
        else output = (bool)args[5] ? (string)args[4]+output : output+(string)args[4];
        if (amount < 0 && negative == 0) output = "-"+output;
        if (amount < 0 && negative is 2 or 3) output = "("+output+")";
        return new(true,[output]) { TextColor = amount < 0 && negative is 1 or 3 ? 0xffff0000u : null };
    }

    static PdfFieldResponse Special(string source,int pattern,bool format,bool commit)
    {
        if (source.Length == 0) return new(true);
        if (source.Length > 32 || source.Any(c => !char.IsAsciiDigit(c) && c is not (' ' or '-' or '(' or ')')))
            return PdfFieldResponse.Reject;
        string s = new(source.Where(char.IsAsciiDigit).ToArray());
        int count = pattern switch { 0 => 5, 2 => 10, _ => 9 };
        if (s.Length > count || commit && s.Length != count && !(pattern == 2 && s.Length == 7))
            return PdfFieldResponse.Reject;
        if (!format) return new(true);
        return PdfFieldResponse.Replace(pattern switch
        {
            1 => s.Insert(5,"-"),
            2 when s.Length == 7 => s.Insert(3,"-"),
            2 => "("+s[..3]+") "+s[3..6]+"-"+s[6..],
            3 => s.Insert(5,"-").Insert(3,"-"),
            _ => s
        });
    }

    public PdfFieldResponse Handle(PdfFieldEvent request)
    {
        if (request.Script.Length > 65536 || request.Values.Count > 1) return PdfFieldResponse.Ignored;
        string text = request.Values.FirstOrDefault() ?? "";
        bool format = request.Action.Trigger == "F";
        bool commit = request.Action.WillCommit;
        try
        {
            var (name,args) = new LiteralCall(request.Script).Read();
            if (request.Action.Trigger == "C" && name == "AFSimple_Calculate") return Calculate(request,args);
            if (request.Action.Trigger == "V" && name == "AFRange_Validate" && args is [bool lower,var min,bool upper,var max])
            {
                if (text.Length == 0) return new(true);
                if (!Numeric(text,-1,out decimal value)) return PdfFieldResponse.Reject;
                bool Bound(object bound,bool minimum) => Numeric(Convert.ToString(bound,Culture) ?? "",-1,out decimal limit) &&
                    (minimum ? value >= limit : value <= limit);
                return new((!lower || Bound(min,true)) && (!upper || Bound(max,false)));
            }
            if (!format && request.Action.Trigger != "K") return PdfFieldResponse.Ignored;
            string suffix = format ? "_Format" : "_Keystroke";
            if (name == "AFNumber"+suffix || name == "AFPercent"+suffix)
                return Number(text,args,name.StartsWith("AFPercent",StringComparison.Ordinal),format,commit);
            if (name == "AFSpecial"+suffix && args.Length == 1) return Special(text,Index(args[0],3),format,commit);
            if (args.Length != 1) return PdfFieldResponse.Ignored;
            string? date = name == "AFDate"+suffix ? Dates[Index(args[0],Dates.Length-1)] :
                name == "AFTime"+suffix ? Times[Index(args[0],Times.Length-1)] :
                name == "AFDate"+suffix+"Ex" || name == "AFTime"+suffix+"Ex" ? args[0] as string : null;
            if (date == null) return PdfFieldResponse.Ignored;
            if (text.Length == 0 || !commit) return new(true);
            var pattern = DateFormat(date);
            if (text.Length > 128 || !DateTime.TryParseExact(text,pattern,Culture,DateTimeStyles.AllowWhiteSpaces,out var time))
                return format ? PdfFieldResponse.Ignored : PdfFieldResponse.Reject;
            return format ? PdfFieldResponse.Replace(time.ToString(pattern,Culture)) : new(true);
        }
        catch (FormatException) { return PdfFieldResponse.Ignored; }
        catch (OverflowException) { return PdfFieldResponse.Reject; }
    }
}
