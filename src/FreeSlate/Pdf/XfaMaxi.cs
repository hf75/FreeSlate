using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Rendering;
using ZXing.Common;
using ZXing.Common.ReedSolomon;
using static FreeSlate.Pdf.BarcodeTables;
using static FreeSlate.Pdf.Xfa;

namespace FreeSlate.Pdf;

static partial class XfaCodes
{
    // ISO/IEC 16023 code sets A, B, E, C, D. Keep the primary message
    // separate from the independently protected even and odd blocks.
    static int MaxiValue(int state,byte b)
    {
        if (state == 0 || MaxiCodeSet[b] == 1 << state) return MaxiSymbolChar[b];
        if (state == 1 && " ,./:".IndexOf((char)b) is int p && p >= 0) return 47+p;
        if (state == 2 && b is >= 28 and <= 30) return b+4;
        return b == 32 ? 59 : b;
    }

    sealed record MaxiPath(int Previous,int Taken,int[] Words,int Cost);

    static int[] MaxiPayload(byte[] text,int capacity)
    {
        if (text.Length > 144) return [];
        // Each candidate ends in a latched set. One-, two- and three-
        // character shifts return to that set without needing a latch.
        var steps = new MaxiPath?[text.Length+1,5];
        steps[0,0] = new(0,0,[],0);
        int[] shift = [59,59,62,60,61];
        for (int i = 0; i < text.Length; i++)
        {
            int b = text[i];
            int digitRun = 0;
            while (digitRun < 9 && i+digitRun < text.Length && text[i+digitRun] is >= 48 and <= 57) digitRun++;
            for (int from = 0; from < 5; from++)
            {
                if (steps[i,from] is not { } prev) continue;
                void Try(int state,int n,int[] words)
                {
                    int cost = prev.Cost+words.Length;
                    if (cost <= capacity && (steps[i+n,state] == null || steps[i+n,state]!.Cost > cost))
                        steps[i+n,state] = new(from,n,words,cost);
                }
                if (digitRun == 9)
                {
                    int number = 0;
                    for (int k = 0; k < 9; k++) number = 10*number+text[i+k]-48;
                    Try(from,9,[31,number>>24,(number>>18)&63,(number>>12)&63,(number>>6)&63,number&63]);
                }
                for (int target = 0; target < 5; target++)
                {
                    if ((MaxiCodeSet[b]&(1<<target)) == 0) continue;
                    int val = MaxiValue(target,text[i]);
                    if (target == from) { Try(from,1,[val]); continue; }
                    if (target >= 2 || from < 2)
                    {
                        Try(from,1,[shift[target],val]);
                        if (target == 0 && from == 1 && i+1 < text.Length && (MaxiCodeSet[text[i+1]]&1) != 0)
                        {
                            int next = MaxiValue(0,text[i+1]);
                            Try(from,2,[56,val,next]);
                            if (i+2 < text.Length && (MaxiCodeSet[text[i+2]]&1) != 0)
                                Try(from,3,[57,val,next,MaxiValue(0,text[i+2])]);
                        }
                    }
                    int latch = target == 0 && from > 1 ? 58 : 63;
                    Try(target,1,target < 2 ? [latch,val] : [shift[target],shift[target],val]);
                }
            }
        }
        int end = text.Length, best = -1;
        for (int state = 0; state < 5; state++)
            if (steps[end,state] is { } p && (best < 0 || steps[end,best]!.Cost > p.Cost)) best = state;
        if (best < 0) return [];
        int[] result = new int[capacity];
        Array.Fill(result,best == 2 ? 28 : 33);
        int used = steps[end,best]!.Cost;
        if (best >= 3 && used < capacity) result[used] = 58;
        while (end > 0)
        {
            var step = steps[end,best]!;
            used -= step.Words.Length;
            step.Words.CopyTo(result,used);
            best = step.Previous;
            end -= step.Taken;
        }
        return result;
    }

    // ISO 15434 structured carrier message. XFA XML 1.0 does not allow
    // the C0 separators directly. Accept their Unicode control pictures.
    static string CarrierMessage(string input,int mode,int[] words)
    {
        string data = input.Replace('\u241d','\u001d').Replace('\u241e','\u001e').Replace('\u2404','\u0004');
        string header = "";
        if (data.StartsWith("[)>\u001e01\u001d",StringComparison.Ordinal) && data.Length >= 9)
        {
            header = data[..9];
            data = data[9..];
        }
        string[] fields = data.Split('\u001d',4);
        if (fields.Length != 4 || fields[0].Length < 1 || fields[1].Length != 3 || fields[2].Length != 3)
            throw new InvalidDataException("Invalid MaxiCode primary field.");
        ulong Numeric(string value) => ulong.Parse(value,NumberStyles.None,CultureInfo.InvariantCulture);
        ulong primary;
        if (mode == 2)
        {
            if (fields[0].Length > 9) throw new InvalidDataException("Invalid MaxiCode ZIP.");
            string zip = fields[0].Length == 5 && fields[1] == "840" ? fields[0]+"0000" : fields[0];
            primary = Numeric(zip) | ((ulong)zip.Length << 30);
        }
        else
        {
            if (fields[0].Length > 6) throw new InvalidDataException("Invalid MaxiCode postal code.");
            primary = 0;
            foreach (char c in fields[0].ToUpperInvariant().PadRight(6))
            {
                if (c is < ' ' or > '~' || (MaxiCodeSet[c]&1) == 0) throw new InvalidDataException("Invalid MaxiCode postal code.");
                primary = (primary<<6)|MaxiSymbolChar[c];
            }
        }
        primary = (primary<<4)|(uint)mode|(Numeric(fields[1])<<40)|(Numeric(fields[2])<<50);
        for (int i = 0; i < 10; i++) words[i] = (int)((primary>>(6*i))&63);
        return header+fields[3];
    }

    static IReadOnlyList<Symbol> Maxi(XElement control,string value,bool carrier)
    {
        if (value.Length > 4096) return [];
        string modeName = Attr(control,"upsMode");
        int mode = carrier ? modeName switch
        {
            "" or "usCarrier" => 2,"internationalCarrier" => 3,"standardSymbol" => 4,"secureSymbol" => 5,_ => -1
        } : 4;
        if (mode < 0) return [];
        var words = new int[144];
        words[0] = mode;
        if (mode <= 3) value = CarrierMessage(value,mode,words);
        int payload = mode == 5 ? 68 : 84;
        int skip = mode > 3 ? 9 : 0;
        var packed = MaxiPayload(Payload(control,value),payload+skip);
        if (packed.Length == 0) return [];
        Array.Copy(packed,0,words,1,skip);
        Array.Copy(packed,skip,words,20,payload);
        var encoder = new ReedSolomonEncoder(GenericGF.MAXICODE_FIELD_64);
        void Protect(int start,int stride,int n,int count)
        {
            var block = new int[n+count];
            for (int i = 0; i < n; i++) block[i] = words[start+i*stride];
            encoder.encode(block,count);
            for (int i = n; i < block.Length; i++) words[start+i*stride] = block[i];
        }
        Protect(0,1,10,10);
        Protect(20,2,payload/2,62-payload/2);
        Protect(21,2,payload/2,62-payload/2);
        var grid = new BitMatrix(30,33);
        for (int i = 0; i < 990; i++)
        {
            int bit = MaxiGrid[i]-1;
            if (bit >= 0) grid[i%30,i/30] = (words[bit/6]&(32>>(bit%6))) != 0;
        }
        // Orientation markers around the finder and the upper right corner.
        foreach (var (x,y) in new (int,int)[] { (28,0),(29,0),(10,9),(11,9),(11,10),(7,15),(8,16),
            (20,16),(20,17),(10,22),(10,23),(17,22),(17,23) }) grid[x,y] = true;
        return [new(grid,Hex:true)];
    }
}

sealed partial class Interpreter
{
    void DrawMaxi(State s,XElement node,XElement control,string value,BitMatrix grid,double x,double y,double w,double h,uint color)
    {
        double label = Attr(control,"textLocation") == "none" ? 0 : FontSize(node)*1.2;
        double a = 1/Math.Sqrt(3), step = Math.Sqrt(3)/2;
        double units = Length(control,"moduleWidth",Math.Min(w/30,(h-label)/(32*step+2*a)));
        if (units is not (> 0 and <= 10000) || (barcodeWork += 990) > 2_000_000)
            throw new InvalidDataException("Invalid MaxiCode size.");
        double span = units*(32*step+2*a);
        double width = units*30;
        var para = Child(node,"para");
        double left = x+(Attr(para,"hAlign") switch { "center" => (w-width)/2,"right" => w-width,_ => 0 });
        double bottom = y+(Attr(para,"vAlign") switch { "middle" => (h-label-span)/2,"bottom" => 0,_ => h-label-span });
        bool above = Attr(control,"textLocation") is "above" or "aboveEmbedded";
        if (!above) bottom += label;
        var path = new StringBuilder();
        void Point(char op,double px,double py) => path.Append(op).Append(N(left+px*units)).Append(' ').Append(N(bottom+py*units));
        for (int j = 0; j < grid.Height; j++)
            for (int i = 0; i < grid.Width; i++)
            {
                if (!grid[i,j]) continue;
                if (++barcodeRuns > 500000) throw new InvalidDataException("XFA barcode contour limit.");
                double cx = i+(j%2 == 0 ? .5 : 1);
                double cy = (32-j)*step+a;
                Point('M',cx,cy+a);
                Point('L',cx+.5,cy+a/2);
                Point('L',cx+.5,cy-a/2);
                Point('L',cx,cy-a);
                Point('L',cx-.5,cy-a/2);
                Point('L',cx-.5,cy+a/2);
                path.Append('Z');
            }
        Emit(s,new VectorPath(new(path.ToString(),s.Ctm),color));
        path.Clear();
        for (int i = 0; i < 6; i++)
        {
            double d = units*(2*a+(9-2*a)*i/5);
            path.Append(Oval(left+14.5*units-d/2,bottom+(span-d)/2,d,d));
        }
        Emit(s,new VectorPath(new(path.ToString(),s.Ctm,true),color));
        if (label > 0) XfaLabel(s,node,value,left,above ? bottom+span : bottom-label,width,label);
    }
}
