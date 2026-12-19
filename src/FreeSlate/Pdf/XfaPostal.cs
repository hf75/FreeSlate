using System.Globalization;
using System.Numerics;
using ZXing.Common;
using ZXing.Common.ReedSolomon;

namespace FreeSlate.Pdf;

static partial class XfaCodes
{
    // State 0 is full, 1 ascender, 2 descender, 3 tracker.
    static Symbol Postal(IReadOnlyList<int> states)
    {
        var grid = new BitMatrix(states.Count*2-1,3);
        for (int i = 0; i < states.Count; i++)
        {
            grid[2*i,0] = states[i] < 2;
            grid[2*i,1] = true;
            grid[2*i,2] = states[i]%2 == 0;
        }
        return new(grid,2,Postal:true);
    }

    static Symbol? Postnet(string kind,string data)
    {
        int count = kind switch { "postus5zip" => 5,"postusdpbc" => 11,_ => 9 };
        data = data.Replace("-","");
        if (data.Length != count || !data.All(char.IsAsciiDigit)) return null;
        int check = (10-data.Sum(c => c-'0')%10)%10;
        var grid = new BitMatrix(10*(count+1)+3,2);
        ReadOnlySpan<byte> marks = [24,3,5,6,9,10,12,17,18,20];
        int pos = 0;
        void Bar(bool tall)
        {
            grid[pos,0] = tall;
            grid[pos,1] = true;
            pos += 2;
        }
        Bar(true);
        foreach (char c in data+(char)('0'+check))
            for (int i = 4; i >= 0; i--) Bar((marks[c-'0']&(1<<i)) != 0);
        Bar(true);
        return new(grid,3,Postal:true);
    }

    static Symbol? Royal(string data)
    {
        if (data.Length > 50) return null;
        int[] pair = [3,5,6,9,10,12];
        int row = 0,col = 0;
        var bars = new List<int> { 1 };
        void Group(int up,int down)
        {
            for (int i = 3; i >= 0; i--)
                bars.Add((((pair[up]>>i)&1) == 0 ? 2 : 0)|(((pair[down]>>i)&1) == 0 ? 1 : 0));
        }
        foreach (char c in data)
        {
            int v = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ".IndexOf(char.ToUpperInvariant(c));
            if (v < 0) return null;
            Group(v/6,v%6);
            row += 1+v/6;
            col += 1+v%6;
        }
        Group((row+5)%6,(col+5)%6);
        bars.Add(0);
        return Postal(bars);
    }

    // USPS-B-3200 Appendix C. Pair each 13-bit pattern with its mirror.
    // Symmetric patterns fill the remaining slots in reverse order.
    static readonly Lazy<int[]> UsMailWords = new(() =>
    {
        var table = new int[1365];
        int start = 0;
        foreach (int weight in new[] {5,2})
        {
            int end = weight == 5 ? 1287 : 1365;
            for (int n = 1; n < 8192; n++)
            {
                if (BitOperations.PopCount((uint)n) != weight) continue;
                int reverse = 0;
                for (int b = 0; b < 13; b++) reverse = 2*reverse+((n>>b)&1);
                if (reverse == n) table[--end] = n;
                else if (reverse > n)
                {
                    table[start++] = n;
                    table[start++] = reverse;
                }
            }
            start = 1287;
        }
        return table;
    });

    static Symbol? IntelligentMail(string data)
    {
        if (data.Length > 20 && data[20] == '-') data = data.Remove(20,1);
        if (data.Length is not (20 or 25 or 29 or 31) || !data.All(char.IsAsciiDigit) || data[1] > '4')
            return null;
        UInt128 value = data.Length == 20 ? 0 : ulong.Parse(data.AsSpan(20),CultureInfo.InvariantCulture)+
            (data.Length switch { 25 => 1UL,29 => 100001UL,_ => 1000100001UL });
        for (int i = 0; i < 20; i++) value = value*(i == 1 ? 5U : 10U)+(uint)(data[i]-'0');
        int crc = 2047;
        for (int i = 101; i >= 0; i--)
        {
            bool invert = ((crc>>10)^(int)((value>>i)&1)) != 0;
            crc = ((crc<<1)^(invert ? 0xf35 : 0))&2047;
        }
        // Appendix D Table IV. Bit positions from USPS, checked against
        // libzint 2.15 (see Zint-NOTICE.txt). First 65 are descenders.
        ReadOnlySpan<byte> map = [
            67,6,78,16,86,95,34,40,45,113,117,121,62,87,18,104,41,76,57,119,
            115,72,97,2,127,26,105,35,122,52,114,7,24,82,68,63,94,44,77,112,
            70,100,39,30,107,15,125,85,10,65,54,88,20,106,46,66,8,116,29,61,
            99,80,90,37,123,51,25,84,129,56,4,109,96,28,36,47,11,71,33,102,
            21,9,17,49,124,79,64,91,42,69,53,60,14,1,27,103,126,75,89,50,
            120,19,32,110,92,111,130,59,31,12,81,43,55,5,74,22,101,128,58,118,
            48,108,38,98,93,23,83,13,73,3];
        int[] states = new int[65];
        for (int i = 9; i >= 0; i--)
        {
            uint radix = i == 9 ? 636U : 1365U;
            int word = (int)(value%radix);
            value /= radix;
            if (i == 0 && crc >= 1024) word += 659;
            if (i == 9) word *= 2;
            int bits = UsMailWords.Value[word]^(((crc>>i)&1) == 0 ? 0 : 8191);
            for (int j = 0; j < 13; j++)
            {
                int k = map[i*13+j]-1;
                if ((bits&(1 << j)) == 0) states[k%65] |= 1 << (k/65);
            }
        }
        return Postal(states);
    }

    static Symbol? Australia(string kind,string data)
    {
        string fcc = kind switch
        {
            "postausstandard" when data.Length == 8 => "11",
            "postausreplypaid" when data.Length <= 8 => "45",
            "postauscust2" when data.Length is 13 or 16 => "59",
            "postauscust3" when data.Length is 18 or 23 => "62",
            _ => ""
        };
        if (fcc == "") return null;
        if (fcc == "45") data = data.PadLeft(8,'0');
        var bars = new List<int> { 1,3 };
        bool alpha = data.Length is 13 or 18;
        string symbols = fcc+data;
        for (int i = 0; i < symbols.Length; i++)
        {
            char c = symbols[i];
            if (i < 10 || !alpha)
            {
                if (!char.IsAsciiDigit(c)) return null;
                bars.Add((c-'0')/3);
                bars.Add((c-'0')%3);
            }
            else
            {
                const string upper = "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789";
                int v = upper.IndexOf(c);
                if (v >= 0)
                {
                    bars.Add(v/9);
                    bars.Add(v/3%3);
                    bars.Add(v%3);
                }
                else
                {
                    // C encoding assigns the triples with a tracker in the second or third position
                    // in order, starting at 023 and wrapping after 333.
                    const string lower = " #abcdefghijklmnopqrstuvwxyz";
                    v = lower.IndexOf(c);
                    if (v < 0) return null;
                    for (int t = 0; t < 64; t++)
                    {
                        if (t/4%4 != 3 && t%4 != 3) continue;
                        if (v-- > 0) continue;
                        bars.Add(t/16);
                        bars.Add(t/4%4);
                        bars.Add(t%4);
                        break;
                    }
                }
            }
        }
        while ((bars.Count-2)%3 != 0) bars.Add(3);
        int n = (bars.Count-2)/3;
        var words = new int[n+4];
        for (int i = 0; i < n; i++) words[i] = bars[3*i+2]*16+bars[3*i+3]*4+bars[3*i+4];
        new ReedSolomonEncoder(GenericGF.AZTEC_DATA_6).encode(words,4);
        for (int i = n; i < n+4; i++)
        {
            bars.Add(words[i]/16);
            bars.Add(words[i]/4%4);
            bars.Add(words[i]%4);
        }
        bars.Add(1);
        bars.Add(3);
        return Postal(bars);
    }

    static IReadOnlyList<Symbol> PostalCode(string kind,string value)
    {
        if (value.Length > 64) return [];
        var code = kind switch
        {
            "postusimb" => IntelligentMail(value),
            "postus5zip" or "postusstandard" or "postusdpbc" => Postnet(kind,value),
            "postukrm4scc" => Royal(value),
            _ => Australia(kind,value)
        };
        return code == null ? [] : [code];
    }
}
