namespace FreeSlate.Pdf;

// A photo that is to take little room: its colors are stored with a quarter of the pixels, which nobody sees unless the picture
// is very small, and the codes are made for the picture.
internal sealed partial class Dct
{
    // T.81 K.1. How much of each frequency people miss, in brightness and in color.
    static readonly byte[] Bright =
    [
        16,11,10,16,24,40,51,61, 12,12,14,19,26,58,60,55, 14,13,16,24,40,57,69,56, 14,17,22,29,51,87,80,62,
        18,22,37,56,68,109,103,77, 24,35,55,64,81,104,113,92, 49,64,78,87,103,121,120,101, 72,92,95,98,112,100,103,99
    ];
    static readonly byte[] Tint =
    [
        17,18,24,47,99,99,99,99, 18,21,26,66,99,99,99,99, 24,26,56,99,99,99,99,99, 47,66,99,99,99,99,99,99,
        99,99,99,99,99,99,99,99, 99,99,99,99,99,99,99,99, 99,99,99,99,99,99,99,99, 99,99,99,99,99,99,99,99
    ];

    /// <param name="pixels">One byte for each component of each pixel. Three components are red, green and blue.</param>
    /// <param name="quality">From 1 to 100.</param>
    internal static byte[] Small(byte[] pixels,int width,int height,int count,int quality,CancellationToken token)
    {
        if (width is < 1 or > 65535 || height is < 1 or > 65535 || count is < 1 or > 4 || (long)width*height*count != pixels.Length) throw Invalid();
        bool mixed = count == 3;
        int side = mixed && (long)width*height > 128*128 ? 2 : 1;
        var jpeg = new Dct([],width,height,-1) { maxH = side,maxV = side,columns = Divide(width,8*side),rows = Divide(height,8*side) };
        jpeg.frame = new Component[count];
        double scale = quality < 50 ? 50d/quality : 2-quality/50d;
        int[] Steps(byte[] table) => Enumerable.Range(0,64).Select(i => Math.Clamp((int)Math.Round(table[ZigZag[i]]*scale),1,255)).ToArray();
        int[] bright = Steps(Bright), tint = Steps(Tint);
        for (int k = 0; k < count; k++)
        {
            int size = k == 0 ? side : 1;
            var c = jpeg.frame[k] = new(k+1,size,size,0) { Quant = mixed && k != 0 ? tint : bright };
            (c.Width,c.Height,c.Stride) = (Divide(width*size,side),Divide(height*size,side),jpeg.columns*size*8);
            c.Coefficients = new short[checked(c.Stride*jpeg.rows*size*8)];
            jpeg.Transform(c,Plane(k),token);
        }
        return jpeg.Written(token);

        // What a component holds at a place of its own, minus the middle of its range.
        Func<int,int,double> Plane(int k)
        {
            if (!mixed) return (x,y) => pixels[(y*width+x)*count+k]-128;
            if (k == 0) return (x,y) => { int at = (y*width+x)*3; return .299*pixels[at]+.587*pixels[at+1]+.114*pixels[at+2]-128; };
            var (red,green,blue) = k == 1 ? (-.168736,-.331264,.5) : (.5,-.418688,-.081312);
            return (x,y) =>
            {
                double sum = 0;
                for (int j = 0; j < side; j++)
                    for (int i = 0; i < side; i++)
                    {
                        int at = (Math.Min(side*y+j,height-1)*width+Math.Min(side*x+i,width-1))*3;
                        sum += red*pixels[at]+green*pixels[at+1]+blue*pixels[at+2];
                    }
                return sum/(side*side);
            };
        }
    }

    // T.81 A.3.3 and A.3.4. What lies beyond the edge repeats it.
    void Transform(Component c,Func<int,int,double> plane,CancellationToken token)
    {
        int across = c.Stride/8, down = rows*c.V;
        Parallel.For(0,down,new ParallelOptions { CancellationToken = token },top =>
        {
            Span<double> samples = stackalloc double[64], other = stackalloc double[64];
            for (int left = 0; left < across; left++)
            {
                for (int j = 0; j < 8; j++)
                    for (int i = 0; i < 8; i++) samples[8*j+i] = plane(Math.Min(8*left+i,c.Width-1),Math.Min(8*top+j,c.Height-1));
                Forward(samples,other);
                Forward(other,samples);
                var block = c.Coefficients.AsSpan(top*c.Stride*8+left*64,64);
                for (int i = 0; i < 64; i++)
                    block[i] = (short)Math.Clamp(Math.Round(samples[ZigZag[i]]/c.Quant![i],MidpointRounding.AwayFromZero),i == 0 ? -2047 : -1023,i == 0 ? 2047 : 1023);
            }
        });
    }
}
