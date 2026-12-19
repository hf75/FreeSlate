using System.Globalization;
using System.Xml.Linq;
using ZXing.Common;
using static FreeSlate.Pdf.BarcodeTables;
using static FreeSlate.Pdf.Xfa;

namespace FreeSlate.Pdf;

static partial class XfaCodes
{
    // ISO/IEC 24724. Rank the bounded compositions of a module count
    // lexicographically, optionally requiring at least one narrow element.
    static readonly Lazy<int[,,,]> DataBarCounts = new(() =>
    {
        int[,,,] n = new int[8,20,9,2];
        for (int cap = 1; cap <= 8; cap++)
        {
            n[0,0,cap,0] = 1;
            for (int count = 1; count <= 7; count++)
                for (int width = count; width <= 19; width++)
                    for (int first = 1; first <= Math.Min(cap,width); first++)
                        for (int required = 0; required < 2; required++)
                            n[count,width,cap,required] += n[count-1,width-first,cap,first == 1 ? 0 : required];
        }
        return n;
    });

    static void Unrank(int[] steps,int offset,int rank,int modules,int maximum,bool narrow)
    {
        var counts = DataBarCounts.Value;
        int required = narrow ? 1 : 0;
        for (int i = offset; i < steps.Length; i += 2)
        {
            for (int size = 1; size <= Math.Min(modules,maximum); size++)
            {
                int next = size == 1 ? 0 : required;
                int total = counts[steps.Length/2-i/2-1,modules-size,maximum,next];
                if (rank >= total) { rank -= total; continue; }
                steps[i] = size;
                modules -= size;
                required = next;
                break;
            }
            if (steps[i] == 0) throw new InvalidDataException("DataBar rank is out of range.");
        }
    }

    static int[] DataBarChar(int value,bool inner = false,bool limited = false,bool expanded = false)
    {
        ReadOnlySpan<ushort> baseValues = expanded ? DbarExpGSum : DbarGSumTable;
        ReadOnlySpan<int> ltd = [0,183064,820064,1000776,1491021,1979845,1996939];
        int group = limited ? 6 : expanded ? 4 : inner ? 8 : 4;
        while (group > 0 && value < (limited ? ltd[group] : baseValues[group])) group--;
        int local = value-(limited ? ltd[group] : baseValues[group]);
        int divisor = limited ? DbarLtdTEven[group] : expanded ? DbarExpTEven[group] : DbarTTable[group];
        int odd = inner ? local%divisor : local/divisor;
        int even = inner ? local/divisor : local%divisor;
        var widths = new int[limited ? 14 : 8];
        Unrank(widths,0,odd,(limited ? DbarLtdModulesOdd : expanded ? DbarExpModulesOdd : DbarModulesOdd)[group],
            (limited ? DbarLtdWidestOdd : expanded ? DbarExpWidestOdd : DbarWidestOdd)[group],inner || expanded);
        Unrank(widths,1,even,(limited ? DbarLtdModulesEven : expanded ? DbarExpModulesEven : DbarModulesEven)[group],
            (limited ? DbarLtdWidestEven : expanded ? DbarExpWidestEven : DbarWidestEven)[group],!inner && !expanded);
        return widths;
    }

    static int Weighted(int[] data,ReadOnlySpan<byte> table,int offset)
    {
        int result = 0;
        for (int i = 0; i < data.Length; i++) result += data[i]*table[offset+i];
        return result;
    }

    static void Stripes(BitMatrix grid,int y,IEnumerable<int> widths)
    {
        int x = 0;
        bool ink = false;
        foreach (int w in widths)
        {
            if (ink) for (int i = 0; i < w; i++) grid[x+i,y] = true;
            x += w;
            ink = !ink;
        }
    }

    static Symbol DataBarLimited(long data)
    {
        var left = DataBarChar((int)(data/2013571),limited:true);
        var right = DataBarChar((int)(data%2013571),limited:true);
        int check = (Weighted(left,DbarLtdChecksumWeight,0)+Weighted(right,DbarLtdChecksumWeight,14))%89;
        var grid = new BitMatrix(79,1);
        Stripes(grid,0,[1,1,..left,..DbarLtdFinderPattern.Slice(14*check,14).ToArray().Select(i => (int)i),..right,1,1,5]);
        return new(grid,10);
    }

    static Symbol DataBar14(string kind,long data)
    {
        int left = (int)(data/4537077), right = (int)(data%4537077);
        int[][] parts = [DataBarChar(left/1597),DataBarChar(left%1597,true),DataBarChar(right/1597),DataBarChar(right%1597,true)];
        int check = 0;
        for (int i = 0; i < 4; i++) check += Weighted(parts[i],DbarChecksumWeight,8*i);
        check %= 79;
        if (check >= 8) check++;
        if (check >= 72) check++;
        int[] Finder(int k) => DbarFinderPattern.Slice(5*k,5).ToArray().Select(i => (int)i).ToArray();
        int[] first = [1,1,..parts[0],..Finder(check/9),..parts[1].Reverse()];
        int[] second = [..parts[3],..Finder(check%9).Reverse(),..parts[2].Reverse(),1,1];
        if (kind is "rss14" or "rss14truncated")
        {
            var line = new BitMatrix(96,1);
            Stripes(line,0,[..first,..second]);
            return new(line,kind == "rss14truncated" ? 13 : 33);
        }
        bool omni = kind == "rss14stackedomni";
        int bottom = omni ? 4 : 2;
        var grid = new BitMatrix(50,bottom+1);
        Stripes(grid,0,[..first,1,1]);
        Stripes(grid,bottom,[0,1,1,..second]);
        if (!omni)
        {
            for (int i = 1; i < 46; i++)
                grid[i,1] = grid[i,0] == grid[i,2] ? !grid[i,0] : !grid[i-1,1];
            for (int i = 1; i <= 3; i++) grid[i,1] = false;
            return new(grid,Heights:[5,1,7]);
        }
        for (int i = 5; i < 46; i += 2) grid[i,2] = true;
        void Separator(int line,int dataRow,int start,bool special)
        {
            for (int i = 4; i < 46; i++)
                grid[i,line] = !grid[i,dataRow];
            bool allow = true;
            for (int i = start; i < start+13; i++)
            {
                bool ink = special ? i == start+10 : !grid[i,dataRow] && allow;
                grid[i,line] = ink;
                allow = !ink;
            }
        }
        Separator(1,0,18,false);
        Separator(3,4,19,check%9 == 3);
        return new(grid,Heights:[33,1,1,1,33]);
    }

    static IReadOnlyList<Symbol> DataBar(XElement control,string kind,string data)
    {
        if (data.Length > 256 || Attr(control,"dataPrep") is not ("" or "none")) return [];
        if (kind == "rss14expanded") return DataBarExpanded(data);
        if (data.StartsWith("(01)",StringComparison.Ordinal) || data.StartsWith("[01]",StringComparison.Ordinal)) data = data[4..];
        if (data.Length is < 1 or > 14 || !data.All(char.IsAsciiDigit)) return [];
        if (data.Length == 14 && XfaBarcode.Mod10(data[..13]) != data[13]) return [];
        long id = long.Parse(data.AsSpan(0,Math.Min(data.Length,13)),CultureInfo.InvariantCulture);
        if (kind == "rss14limited") return id < 2000000000000 ? [DataBarLimited(id)] : [];
        return [DataBar14(kind,id)];
    }
}
