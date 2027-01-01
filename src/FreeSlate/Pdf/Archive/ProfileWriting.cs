using System.Buffers.Binary;
using System.Text;
using FreeSlate.Html;

namespace FreeSlate.Pdf;

/// <summary>ICC.1:2001-04. Profiles that say what the colors of a screen and of a press look like, for files that do not say so
/// themselves. Both are computed: the one from IEC 61966-2-1, the other from the colors that <see cref="Cmyk"/> knows.</summary>
static class ProfileWriting
{
    const double WhiteX = .9642, WhiteZ = .8249;
    // IEC 61966-2-1. What the three lights of a screen contribute to X, Y and Z, seen under D50.
    static readonly double[] Lights = [.43607,.38515,.14307,.22249,.71687,.06061,.01392,.09708,.71410];

    internal static byte[] Screen => screen.Value;
    internal static byte[] Gray => gray.Value;
    internal static byte[] Press => press.Value;

    static byte[] Curve()
    {
        var curve = new byte[12+2*1024];
        "curv"u8.CopyTo(curve);
        BinaryPrimitives.WriteInt32BigEndian(curve.AsSpan(8),1024);
        for (int i = 0; i < 1024; i++) BinaryPrimitives.WriteUInt16BigEndian(curve.AsSpan(12+2*i),(ushort)Math.Round(65535*Linear(i/1023d)));
        return curve;
    }

    static readonly Lazy<byte[]> gray = new(() => Profile("mntr","GRAY","XYZ ","Gray with the curve of sRGB",("kTRC",Curve())));

    static readonly Lazy<byte[]> screen = new(() =>
    {
        var curve = Curve();
        return Profile("mntr","RGB ","XYZ ","sRGB IEC61966-2.1",
            ("rXYZ",Point(Lights[0],Lights[3],Lights[6])),("gXYZ",Point(Lights[1],Lights[4],Lights[7])),("bXYZ",Point(Lights[2],Lights[5],Lights[8])),
            ("rTRC",curve),("gTRC",curve),("bTRC",curve));
    });

    static readonly Lazy<byte[]> press = new(() =>
    {
        const int levels = 9, steps = 17;
        // What each mixture of the four inks looks like.
        var seen = new double[levels*levels*levels*levels][];
        for (int i = 0; i < seen.Length; i++)
        {
            int Ink(int place) => (int)Math.Round(i/(int)Math.Pow(levels,3-place)%levels*255d/(levels-1));
            seen[i] = Look(Ink(0),Ink(1),Ink(2),Ink(3));
        }
        var to = Table(4,3,levels,seen.SelectMany(Lab16));
        // And which mixture looks most like a color.
        var from = Table(3,4,steps,Enumerable.Range(0,steps*steps*steps).SelectMany(i =>
        {
            // The places of a table in which 65280 is the white.
            double Part(int place) => i/(int)Math.Pow(steps,2-place)%steps/(steps-1d)*65535;
            return Inks([Part(0)*100/65280,Part(1)/256-128,Part(2)/256-128]).Select(v => (ushort)Math.Round(65535*v));
        }));
        var reach = Table(3,1,2,Enumerable.Repeat((ushort)0,8));
        return Profile("prtr","CMYK","Lab ","CMYK as it is shown on screens",("A2B0",to),("A2B1",to),("A2B2",to),("B2A0",from),("B2A1",from),("B2A2",from),("gamt",reach));
    });

    static double Linear(double v) => v <= .04045 ? v/12.92 : Math.Pow((v+.055)/1.055,2.4);

    static double[] Look(double c,double m,double y,double k)
    {
        var (r,g,b) = Cmyk.ToRgb((int)Math.Round(c),(int)Math.Round(m),(int)Math.Round(y),(int)Math.Round(k));
        return Lab(r/255d,g/255d,b/255d);
    }

    // CIE 15, 8.2.1.
    static double[] Lab(double r,double g,double b)
    {
        (r,g,b) = (Linear(r),Linear(g),Linear(b));
        double Part(int row,double white)
        {
            double v = (Lights[3*row]*r+Lights[3*row+1]*g+Lights[3*row+2]*b)/white;
            return v > 216/24389d ? Math.Cbrt(v) : (24389/27d*v+16)/116;
        }
        double x = Part(0,WhiteX), l = Part(1,1), z = Part(2,WhiteZ);
        return [Math.Clamp(116*l-16,0,100),500*(x-l),200*(l-z)];
    }

    // ICC.1:2001-04, table 32. Lightness up to FF00, the others from -128 on in 256 steps for each one.
    static IEnumerable<ushort> Lab16(double[] lab)
    {
        yield return (ushort)Math.Round(lab[0]*652.8);
        yield return (ushort)Math.Round((lab[1]+128)*256);
        yield return (ushort)Math.Round((lab[2]+128)*256);
    }

    // The inks for a color, with as much black as leaves the other three room to correct it. Each round follows the slopes of the table.
    static double[] Inks(double[] wanted)
    {
        double light = Math.Clamp(wanted[0]/100,0,1), strength = Math.Min(1,Math.Sqrt(wanted[1]*wanted[1]+wanted[2]*wanted[2])/60);
        double black = Math.Pow(1-light,1.6)*(1-strength);
        double[] inks = [.5*(1-light),.5*(1-light),.5*(1-light)];
        var best = (Off:double.MaxValue,Inks:inks);
        for (int round = 0; round < 14; round++)
        {
            double[] Off(double[] v)
            {
                var look = Sampled(v[0],v[1],v[2],black);
                return [look[0]-wanted[0],look[1]-wanted[1],look[2]-wanted[2]];
            }
            var off = Off(inks);
            double size = off.Sum(v => v*v);
            if (size < best.Off) best = (size,inks);
            if (size < .05) break;
            // Least squares with a little resistance, so that the steps stay small where nothing helps any more.
            var slopes = new double[3][];
            for (int i = 0; i < 3; i++)
            {
                double step = inks[i] > .95 ? -.03 : .03;
                var next = (double[])inks.Clone();
                next[i] += step;
                slopes[i] = Off(next).Select((v,j) => (v-off[j])/step).ToArray();
            }
            var matrix = new double[3,4];
            for (int i = 0; i < 3; i++)
            {
                for (int j = 0; j < 3; j++) matrix[i,j] = Enumerable.Range(0,3).Sum(k => slopes[i][k]*slopes[j][k])+(i == j ? 20 : 0);
                matrix[i,3] = -Enumerable.Range(0,3).Sum(k => slopes[i][k]*off[k]);
            }
            inks = inks.Zip(Solved(matrix),(a,b) => Math.Clamp(a+b,0,1)).ToArray();
        }
        return [best.Inks[0],best.Inks[1],best.Inks[2],Math.Clamp(black,0,1)];
    }

    static double[] Sampled(double c,double m,double y,double k) => Look(Math.Clamp(c,0,1)*255,Math.Clamp(m,0,1)*255,Math.Clamp(y,0,1)*255,Math.Clamp(k,0,1)*255);

    static double[] Solved(double[,] m)
    {
        for (int i = 0; i < 3; i++)
            for (int r = 0; r < 3; r++)
            {
                if (r == i) continue;
                double part = m[r,i]/m[i,i];
                for (int c = i; c < 4; c++) m[r,c] -= part*m[i,c];
            }
        return [m[0,3]/m[0,0],m[1,3]/m[1,1],m[2,3]/m[2,2]];
    }

    // 6.5.7. A table with the numbers of a grid between straight curves.
    static byte[] Table(int inputs,int outputs,int grid,IEnumerable<ushort> numbers)
    {
        using var output = new MemoryStream();
        output.Write("mft2\0\0\0\0"u8);
        output.Write([(byte)inputs,(byte)outputs,(byte)grid,0]);
        foreach (int one in new[] { 1,0,0,0,1,0,0,0,1 }) Long(output,one<<16);
        Short(output,2);
        Short(output,2);
        for (int i = 0; i < inputs; i++) { Short(output,0); Short(output,65535); }
        foreach (ushort number in numbers) Short(output,number);
        for (int i = 0; i < outputs; i++) { Short(output,0); Short(output,65535); }
        return output.ToArray();
    }

    static byte[] Point(double x,double y,double z)
    {
        using var output = new MemoryStream();
        output.Write("XYZ \0\0\0\0"u8);
        foreach (double v in new[] { x,y,z }) Long(output,(int)Math.Round(v*65536));
        return output.ToArray();
    }

    // 6.5.17. A description in ASCII, without the ones for other scripts.
    static byte[] Description(string text)
    {
        using var output = new MemoryStream();
        output.Write("desc\0\0\0\0"u8);
        Long(output,text.Length+1);
        output.Write(Encoding.ASCII.GetBytes(text+"\0"));
        output.Write(new byte[8+2+1+67]);
        return output.ToArray();
    }

    static byte[] Profile(string kind,string colors,string connection,string name,params ReadOnlySpan<(string Tag,byte[] Data)> own)
    {
        List<(string Tag,byte[] Data)> tags = [("desc",Description(name)),("cprt",[..Encoding.ASCII.GetBytes("text\0\0\0\0No copyright, use freely.\0")]),("wtpt",Point(WhiteX,1,WhiteZ)),..own];
        using var output = new MemoryStream();
        output.Write(new byte[128]);
        Long(output,tags.Count);
        int at = 132+12*tags.Count;
        var places = new Dictionary<byte[],int>(ReferenceEqualityComparer.Instance);
        foreach (var (tag,data) in tags)
        {
            // Several tags can share what they say.
            if (!places.TryGetValue(data,out int place))
            {
                places[data] = place = at;
                at += (data.Length+3)/4*4;
            }
            output.Write(Encoding.ASCII.GetBytes(tag));
            Long(output,place);
            Long(output,data.Length);
        }
        foreach (var data in places.Keys)
        {
            output.Write(data);
            while (output.Length%4 != 0) output.WriteByte(0);
        }
        var result = output.ToArray();
        var header = result.AsSpan(0,128);
        BinaryPrimitives.WriteInt32BigEndian(header,result.Length);
        BinaryPrimitives.WriteInt32BigEndian(header[8..],0x02100000);
        Encoding.ASCII.GetBytes(kind,header[12..]);
        Encoding.ASCII.GetBytes(colors,header[16..]);
        Encoding.ASCII.GetBytes(connection,header[20..]);
        // Nobody needs to know when it was made, and the same document gives the same file: always the same day.
        foreach (var (i,part) in new[] { 2027,1,1 }.Index()) BinaryPrimitives.WriteUInt16BigEndian(header[(24+2*i)..],(ushort)part);
        "acsp"u8.CopyTo(header[36..]);
        foreach (var (i,v) in new[] { WhiteX,1,WhiteZ }.Index()) BinaryPrimitives.WriteInt32BigEndian(header[(68+4*i)..],(int)Math.Round(v*65536));
        return result;
    }

    static void Short(Stream output,int value)
    {
        output.WriteByte((byte)(value>>8));
        output.WriteByte((byte)value);
    }

    static void Long(Stream output,int value)
    {
        Short(output,value>>16);
        Short(output,value & 65535);
    }
}
