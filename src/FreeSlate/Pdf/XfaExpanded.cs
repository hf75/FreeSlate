using System.Globalization;
using System.Text;
using ZXing.Common;
using static FreeSlate.Pdf.BarcodeTables;

namespace FreeSlate.Pdf;

static partial class XfaCodes
{
    // GS1 element-string notation. Variable fields need FNC1 before
    // the next identifier. Raw inputs already carry any required separators.
    static string Gs1(string text)
    {
        if (text[0] is not ('[' or '(')) return text;
        char open = text[0], close = open == '[' ? ']' : ')';
        var result = new StringBuilder();
        for (int i = 0; i < text.Length;)
        {
            int k = text.IndexOf(close,i+1);
            if (k-i is < 3 or > 5) throw new InvalidDataException("Invalid GS1 identifier.");
            string id = text[(i+1)..k];
            if (!id.All(char.IsAsciiDigit)) throw new InvalidDataException("Invalid GS1 identifier.");
            int prefix = (id[0]-'0')*10+id[1]-'0';
            int size = prefix switch
            {
                0 => 20,1 or 2 or 3 => 16,4 => 18,>=11 and <=19 => 8,20 => 4,
                >=31 and <=36 => 10,41 => 16,_ => 0
            };
            int next = text.IndexOf(open,k+1);
            if (next < 0) next = text.Length;
            string data = text[(k+1)..next];
            if (data.Length == 0 || size > 0 && (id.Length+data.Length != size || !data.All(char.IsAsciiDigit)) ||
                id is "00" or "01" or "02" && data[^1] != XfaBarcode.Mod10(data[..^1]))
                throw new InvalidDataException("Invalid GS1 field.");
            result.Append(id).Append(data);
            if (size == 0 && next < text.Length) result.Append('\u001d');
            i = next;
        }
        return result.ToString();
    }

    // DataBar Expanded, linkage flag followed by one of fourteen headers
    // and a general-purpose field in numeric, alphanumeric or ISO/IEC 646.
    static IReadOnlyList<Symbol> DataBarExpanded(string input)
    {
        string data = Gs1(input);
        if (!data.All(char.IsAscii)) return [];
        bool Digits(int i,int n) => i+n <= data.Length && data.AsSpan(i,n).IndexOfAnyExceptInRange('0','9') < 0;
        int Num(int i,int n) => int.Parse(data.AsSpan(i,n),NumberStyles.None,CultureInfo.InvariantCulture);
        int method = data.StartsWith("01",StringComparison.Ordinal) && Digits(2,14) ? 1 : 2;
        if (method == 1 && data[15] != XfaBarcode.Mod10(data[2..15])) return [];
        int weight = 0,date = 38400;
        if (method == 1 && data[2] == '9' && Digits(16,4))
        {
            int key = Num(16,3), scale = Num(19,1);
            bool imperial = key == 320;
            if (key is 310 or 320 && data.Length is 26 or 34 && Digits(20,6) && data[20] == '0')
            {
                weight = Num(20,6);
                if (data.Length == 26)
                {
                    if (!imperial && scale == 3 && weight <= 32767) method = 3;
                    else if (imperial && (scale == 2 && weight <= 9999 || scale == 3 && weight <= 22767))
                    {
                        method = 4;
                        if (scale == 3) weight += 10000;
                    }
                    else method = imperial ? 8 : 7;
                }
                else if (Digits(26,8) && Num(26,2) is 11 or 13 or 15 or 17 && Num(30,2) is >= 1 and <= 12 && Num(32,2) <= 31)
                {
                    method = Num(26,2)-(imperial ? 3 : 4);
                    date = 384*Num(28,2)+32*(Num(30,2)-1)+Num(32,2);
                }
                if (method >= 7) weight += 100000*scale;
            }
            else if (scale <= 3 && key == 392 && data.Length > 20) method = 5;
            else if (scale <= 3 && key == 393 && data.Length > 23 && Digits(20,3)) method = 6;
        }
        var bits = new List<int>(260) { 0 };
        void Put(int number,int width)
        {
            for (int k = width-1; k >= 0; k--) bits.Add((number>>k)&1);
        }
        int sizeIndex = method switch { 1 => 2,2 => 3,5 or 6 => 6,_ => -1 };
        switch (method)
        {
            case 1: Put(4,3); Put(Num(2,1),4); break;
            case 2: Put(0,4); break;
            case 3: case 4: Put(method+1,4); break;
            case 5: case 6: Put(48+4*(method-5),7); break;
            default: Put(method+49,7); break;
        }
        if (method != 2)
            for (int i = 3; i < 15; i += 3) Put(Num(i,3),10);
        if (method is 3 or 4) Put(weight,15);
        else if (method is 5 or 6)
        {
            Put(Num(19,1),2);
            if (method == 6) Put(Num(20,3),10);
        }
        else if (method >= 7)
        {
            Put(weight,20);
            Put(date,16);
        }
        int start = method switch { 1 => 16,2 => 0,5 => 20,6 => 23,_ => data.Length };
        const string punct = "*,-./";
        const string iso = "!\"%&'()*+,-./:;<=>?_ ";
        static int Kind(char c) => c == 29 || char.IsAsciiDigit(c) ? 0 : char.IsAsciiLetterUpper(c) || punct.Contains(c) ? 1 : 2;
        static int Digit(char c) => c == 29 ? 10 : c-'0';
        int mode = 0;
        int Capacity() => Math.Max(36,12*((bits.Count+11)/12));
        for (int i = start; i < data.Length;)
        {
            if (bits.Count > 252) return [];
            char c = data[i];
            int rest = data.Length-i,run = 0;
            while (run < Math.Min(rest,6) && Kind(data[i+run]) == 0) run++;
            if (mode == 0)
            {
                if (run >= 2)
                {
                    Put(11*Digit(c)+Digit(data[i+1])+8,7);
                    i += 2;
                }
                else if (run == 1 && rest == 1)
                {
                    if (Capacity()-bits.Count is >= 4 and <= 6) Put(Digit(c)+1,4);
                    else Put(11*Digit(c)+18,7);
                    i++;
                }
                else { Put(0,4); mode = 1; }
                continue;
            }
            if (c == 29) { Put(15,5); mode = 0; i++; continue; }
            if (mode == 1)
            {
                if (Kind(c) == 2) { Put(4,5); mode = 2; continue; }
                if (run == 6 || run >= 4 && run == rest) { Put(0,3); mode = 0; continue; }
                if (char.IsAsciiDigit(c)) Put(c-43,5);
                else if (char.IsAsciiLetterUpper(c)) Put(c-33,6);
                else Put(58+punct.IndexOf(c),6);
            }
            else
            {
                bool basic = true;
                for (int j = 0; j < Math.Min(rest,10); j++) if (Kind(data[i+j]) == 2) basic = false;
                if (basic && run >= 4) { Put(0,3); mode = 0; continue; }
                if (basic && rest >= 5) { Put(4,5); mode = 1; continue; }
                if (char.IsAsciiDigit(c)) Put(c-43,5);
                else if (char.IsAsciiLetterUpper(c)) Put(c-1,7);
                else if (char.IsAsciiLetterLower(c)) Put(c-7,7);
                else if (iso.Contains(c)) Put(232+iso.IndexOf(c),8);
                else return [];
            }
            i++;
        }
        int total = Capacity(), count = total/12;
        if (total > 252) return [];
        if (mode == 0 && bits.Count < total) Put(0,4);
        while (bits.Count < total) Put(4,5);
        if (sizeIndex > 0)
        {
            bits[sizeIndex] = (count+1)%2;
            bits[sizeIndex+1] = count >= 14 ? 1 : 0;
        }
        int[][] chars = new int[count+1][];
        int check = 0;
        for (int i = 0; i < count; i++)
        {
            int value = 0;
            for (int j = 0; j < 12; j++) value = 2*value+bits[i*12+j];
            chars[i+1] = DataBarChar(value,expanded:true);
            int row = DbarExpWeightRows[21*((count-2)/2)+i];
            check += Weighted(chars[i+1],DbarExpChecksumWeight,8*row);
        }
        chars[0] = DataBarChar((count-3)*211+check%211,expanded:true);
        int blocks = (count+2)/2;
        var widths = new List<int> { 1,1 };
        for (int i = 0; i < blocks; i++)
        {
            widths.AddRange(chars[2*i]);
            int finder = DbarExpFinderSequence[11*(blocks-2)+i]-1;
            for (int j = 0; j < 5; j++) widths.Add(DbarExpFinderPattern[5*finder+j]);
            if (2*i+1 <= count) widths.AddRange(chars[2*i+1].Reverse());
        }
        widths.Add(1);
        widths.Add(1);
        var grid = new BitMatrix(widths.Sum(),1);
        Stripes(grid,0,widths);
        return [new(grid,34)];
    }
}
