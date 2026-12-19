using System.Globalization;
using System.Numerics;
using System.Text;

namespace FreeSlate.Pdf;

sealed partial class XfaBarcode
{
    // ISO/IEC 15420. UPC-E parity encodes both number system and check
    // character. Verify the check on the eleven expanded digits.
    bool ShortRetail(string data,bool print)
    {
        if (data.Length == 6) data = "0"+data;
        if (data.Length is < 7 or > 8 || data[0] is not ('0' or '1') || !data.All(char.IsAsciiDigit))
            return false;
        string? prefix = data[6] switch
        {
            <= '2' => data[..3]+data[6]+"0000"+data[3..6],
            '3' when data[3] >= '3' => data[..4]+"00000"+data[4..6],
            '4' when data[4] != '0' => data[..5]+"00000"+data[5],
            >= '5' when data[5] != '0' => data[..6]+"0000"+data[6],
            _ => null
        };
        if (prefix == null) return false;
        char digit = Mod10(prefix);
        if (data.Length == 8 && data[7] != digit) return false;
        if (print && data.Length == 7) legend += digit;
        string order = digit == '0' ? "AAABBB" : Parity[digit-'0'];
        Append("111");
        for (int i = 0; i < 6; i++)
            RetailDigit(data[i+1],(order[i] == 'A') == (data[0] == '0'));
        Append("111111");
        return true;
    }

    bool Supplement(string kind,string data,bool print)
    {
        int n = kind[^1]-'0';
        if (data.Length < n || n is not (2 or 5)) return false;
        string add = data[^n..];
        if (!add.All(char.IsAsciiDigit)) return false;
        if (kind.StartsWith("upcean",StringComparison.Ordinal))
        {
            if (data.Length != n) return false;
        }
        else
        {
            kind = kind[..^4];
            string main = data[..^n];
            if (main.EndsWith('+') || main.EndsWith(' ')) main = main[..^1];
            legend = main;
            if (!(kind == "upce" ? ShortRetail(main,print) : Retail(kind,main,print))) return false;
            legend += " "+add;
            runs.Add(kind == "upca" ? 9 : 7);
        }
        int order;
        if (n == 2) order = int.Parse(add,CultureInfo.InvariantCulture)%4;
        else
        {
            int sum = 0;
            for (int i = 0; i < 5; i++) sum += (add[i]-'0')*(i%2 == 0 ? 3 : 9);
            ReadOnlySpan<byte> table = [24,20,18,17,12,6,3,10,9,5];
            order = table[sum%10];
        }
        Append("112");
        for (int i = 0; i < n; i++)
        {
            if (i > 0) Append("11");
            RetailDigit(add[i],(order & (1 << (n-1-i))) != 0);
        }
        return true;
    }

    bool TwoFive(string data,bool industrial,bool check,bool print,int length)
    {
        if (!data.All(char.IsAsciiDigit)) return false;
        if (check)
        {
            data += Mod10(data);
            if (print) legend += data[^1];
        }
        void Frame(bool stop)
        {
            if (industrial)
            {
                runs.Add(ratio);
                runs.Add(1);
                if (stop) Append("11");
                runs.Add(ratio);
                if (!stop) Append("111");
            }
            else
            {
                runs.Add(1+ratio);
                Append(stop ? "1111" : "11111");
            }
        }
        Frame(false);
        foreach (char d in data)
        {
            for (int i = 0; i < 5; i++)
            {
                Element(Wide[d-'0'],i);
                if (industrial) runs.Add(1);
            }
            if (!industrial) runs.Add(1);
        }
        Frame(true);
        if (length > 0) capacity = runs.Sum()+(length+(check ? 1 : 0)-data.Length)*((industrial ? 8 : 4)+2*ratio);
        return true;
    }

    // Full ASCII Code 39 uses two basic characters for extended values.
    bool Extended39(string data,bool check,bool print,int length)
    {
        var encoded = new StringBuilder();
        void Pair(char prefix,int offset) => encoded.Append(prefix).Append((char)('A'+offset));
        foreach (char c in data)
        {
            if (c == 0) Pair('%',20);
            else if (c < 27) Pair('$',c-1);
            else if (c < 32) Pair('%',c-27);
            else if (c is ' ' or '-' or '.' || char.IsAsciiLetterUpper(c) || char.IsAsciiDigit(c)) encoded.Append(c);
            else if (c <= '/') Pair('/',c-'!');
            else if (c == ':') Pair('/',25);
            else if (c <= '?') Pair('%',5+c-';');
            else if (c == '@') Pair('%',21);
            else if (c <= '_') Pair('%',10+c-'[');
            else if (c == (char)96) Pair('%',22);
            else if (c <= 'z') Pair('+',c-'a');
            else if (c < 128) Pair('%',15+c-'{');
            else return false;
        }
        return Encode39(encoded.ToString(),check,print,2*length);
    }

    bool CodeEleven(string data,string check,bool print,int length)
    {
        const string chars = "0123456789-";
        string[] patterns = ["11112","21112","12112","22111","11212","21211","12211","11122","21121","21111","11211"];
        if (data.Any(c => !chars.Contains(c))) return false;
        int n = check switch { "none" => 0, "" or "auto" => data.Length <= 10 ? 1 : 2, _ => -1 };
        if (n < 0) return false;
        for (int i = 0; i < n; i++)
        {
            int sum = 0;
            for (int j = 0; j < data.Length; j++) sum += chars.IndexOf(data[^(j+1)])*(j%(i == 0 ? 10 : 9)+1);
            char digit = chars[sum%11];
            data += digit;
            if (print) legend += digit;
        }
        Append("11221");
        foreach (char c in data)
        {
            runs.Add(1);
            Append(patterns[chars.IndexOf(c)]);
        }
        Append("111221");
        if (length > 0) capacity = 15+8*(length+n);
        return true;
    }

    bool Msi(string data,string check,bool print,int length)
    {
        if (!data.All(char.IsAsciiDigit)) return false;
        int n = check switch { "auto" or "1mod10" => 1,"2mod10" or "1mod10_1mod11" => 2,"" or "none" => 0, _ => -1 };
        if (n < 0) return false;
        int given = data.Length;
        for (int i = 0; i < n; i++)
        {
            bool eleven = i == 1 && check == "1mod10_1mod11";
            int sum = 0;
            for (int j = 0; j < data.Length; j++)
            {
                int d = data[^(j+1)]-'0';
                if (eleven) sum += d*(j%6+2);
                else
                {
                    if (j%2 == 0) d *= 2;
                    sum += d/10+d%10;
                }
            }
            int modulus = eleven ? 11 : 10;
            data += ((modulus-sum%modulus)%modulus).ToString(CultureInfo.InvariantCulture);
        }
        if (print) legend += data[given..];
        Append("21");
        foreach (char d in data)
            for (int i = 3; i >= 0; i--) Append(((d-'0') & (1 << i)) == 0 ? "12" : "21");
        Append("121");
        if (length > 0) capacity = 7+12*(length+data.Length-given);
        return true;
    }

    bool Plessey(string data,bool print,int length)
    {
        int register = 0;
        Append("31311331");
        foreach (char d in data)
        {
            int nibble = "0123456789ABCDEF".IndexOf(char.ToUpperInvariant(d));
            if (nibble < 0) return false;
            for (int i = 0; i < 4; i++)
            {
                int bit = (nibble >> i)&1;
                Append(bit == 0 ? "13" : "31");
                // Reflected CRC with polynomial x^8+x^7+x^6+x^5+x^3+1.
                register = (register >> 1)^(((register^bit)&1) == 1 ? 0x97 : 0);
            }
        }
        for (int i = 0; i < 8; i++) Append((register & (1 << i)) == 0 ? "13" : "31");
        if (print) legend += (register&15).ToString("X",CultureInfo.InvariantCulture)+(register>>4).ToString("X",CultureInfo.InvariantCulture);
        Append("331311313");
        if (length > 0) capacity = 67+16*length;
        return true;
    }

    bool Telepen(string data,int length)
    {
        if (!data.All(char.IsAscii)) return false;
        int sum = data.Sum(c => (int)c);
        foreach (char ch in "_"+data+(char)((127-sum%127)%127)+"z")
        {
            int bits = ch|((BitOperations.PopCount(ch)&1)<<7);
            for (int i = 0; i < 8; i++)
            {
                if ((bits&(1 << i)) != 0) { Append("11"); continue; }
                int start = i;
                while ((bits&(1 << ++i)) != 0) { }
                switch (i-start)
                {
                    case 1: Append("31"); break;
                    case 2: Append("33"); break;
                    default:
                        Append("13");
                        for (int j = start+3; j < i; j++) Append("11");
                        Append("13");
                        break;
                }
            }
        }
        if (length > 0) capacity = 16*(length+3);
        return true;
    }

    bool FacingMark(string data)
    {
        string pattern = data switch { "A" => "111515111","B" => "13111311131","C" => "11131313111","D" => "1111131311111",_ => "" };
        Append(pattern);
        return pattern.Length != 0;
    }
}
