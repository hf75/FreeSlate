using System.Globalization;
using System.Text;
using System.Xml.Linq;
using ZXing.Common;
using static FreeSlate.Pdf.BarcodeTables;
using static FreeSlate.Pdf.Xfa;

namespace FreeSlate.Pdf;

static partial class XfaCodes
{
    // ANSI/AIM BC6. The two shifts precede a character in the basic set.
    static string Alphabet49(string value)
    {
        const string punctuation = "678$%90-.$+/-./";
        var buffer = new StringBuilder();
        foreach (char c in value)
        {
            if (c == 0) buffer.Append("! ");
            else if (c < 27) buffer.Append('!').Append((char)('A'+c-1));
            else if (c < 32) buffer.Append('!').Append((char)('1'+c-27));
            else if (c == ' ' || c is '$' or '%' or '+' or '-' or '.' or '/' || char.IsAsciiLetterUpper(c) || char.IsAsciiDigit(c))
                buffer.Append(c);
            else if (c <= '/') buffer.Append('!').Append(punctuation[c-'!']);
            else if (c == ':') buffer.Append("!+");
            else if (c <= '@') buffer.Append('&').Append((char)('1'+c-';'));
            else if (c <= (char)96) buffer.Append('&').Append("7890-."[c-'[']);
            else if (c <= 'z') buffer.Append('&').Append(char.ToUpperInvariant(c));
            else buffer.Append('&').Append("$/+% "[c-'{']);
        }
        return buffer.ToString();
    }

    static List<int> Compress49(string value)
    {
        const string alphabet = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ-. $/+%!&";
        var result = new List<int>();
        for (int i = 0; i < value.Length;)
        {
            int end = i;
            while (end < value.Length && char.IsAsciiDigit(value[end])) end++;
            if (end-i < 5)
            {
                result.Add(alphabet.IndexOf(value[i++]));
                continue;
            }
            result.Add(48);
            // Five digits fit in three radix-48 words. For the last seven
            // split into groups of four and three, keeping both unambiguous.
            while (i < end)
            {
                int n = end-i == 7 ? 4 : Math.Min(end-i,5);
                int number = int.Parse(value.AsSpan(i,n),CultureInfo.InvariantCulture);
                if (n == 4) number += 100000;
                if (n >= 4) result.Add(number/2304);
                if (n >= 3) result.Add(number/48%48);
                result.Add(number%48);
                i += n;
            }
            if (i < value.Length) result.Add(48);
        }
        return result;
    }

    static IReadOnlyList<Symbol> Code49(XElement control,string value)
    {
        if (value.Length > 81 || !value.All(char.IsAscii) || Attr(control,"dataPrep") is not ("" or "none")) return [];
        var words = Compress49(Alphabet49(value));
        int mode = words[0] switch { 48 => 2,43 => 4,44 => 5,_ => 0 };
        if (mode != 0) words.RemoveAt(0);
        if (words.Count > 49) return [];
        int rows = 2;
        while (7*(rows-1)+(rows < 7 ? 2 : 0) < words.Count) rows++;
        if (control.Attribute("dataRowCount") != null || control.Attribute("dataColumnCount") != null)
        {
            int fixedRows = Number(control,"dataRowCount");
            if (fixedRows < rows || fixedRows > 8 || Number(control,"dataColumnCount") != 4) return [];
            rows = fixedRows;
        }
        int[] matrix = new int[8*rows];
        for (int i = 0; i < 7*rows; i++) matrix[i/7*8+i%7] = i < words.Count ? words[i] : 48;
        int last = (rows-1)*8;
        matrix[last+6] = 7*(rows-2)+mode;
        void Check(int start)
        {
            int sum = 0;
            for (int k = 0; k < 7; k++) sum += matrix[start+k];
            matrix[start+7] = sum%49;
        }
        for (int row = 0; row < last; row += 8) Check(row);
        int Pair(int index) => 49*matrix[index]+matrix[index+1];
        void Parity(int index,int initial,ReadOnlySpan<byte> coefficients)
        {
            int acc = matrix[last+6]*initial;
            for (int k = 0; k < index; k += 2) acc += coefficients[k/2]*Pair(k);
            matrix[index] = acc/49%49;
            matrix[index+1] = acc%49;
        }
        if (rows > 6) Parity(last,38,C49ZWeight);
        Parity(last+2,16,C49YWeight);
        Parity(last+4,20,C49XWeight);
        Check(last);
        var modules = new BitMatrix(70,rows);
        const string parity = "OEEO"+"EOEO"+"OOEE"+"EEOO"+"OEOE"+"EOOE"+"OOOO";
        for (int row = 0; row < rows; row++)
        {
            modules[0,row] = true;
            for (int i = 0; i < 4; i++)
            {
                int word = Pair(8*row+2*i);
                int pattern = row+1 == rows || parity[4*row+i] == 'E' ? C49EvenBitpattern[word] : C49OddBitpattern[word];
                for (int b = 0; b < 16; b++) modules[2+16*i+b,row] = (pattern&(32768>>b)) != 0;
            }
            for (int b = 66; b < 70; b++) modules[b,row] = true;
        }
        return [new(modules,10,Separator:true)];
    }
}
