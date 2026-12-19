namespace FreeSlate;

/// <summary>Full-resolution replacement from the host. Data contains top-down
/// rows of interleaved Gray, RGB or CMYK samples, MSB first. Each row is
/// padded to a byte boundary. BitsPerSample can range from 1 through 16.</summary>
public sealed record PdfOpiSource(int Width,int Height,int Components,int BitsPerSample,byte[] Data);

/// <summary>Top-down display proof with interleaved 8-bit components and a
/// separate opacity channel. Position gives lower-left, upper-left, upper-right
/// and lower-right in user space for 1.3. A 2.0 form retains its own placement.
/// Named ink channels are positive coverage in the order of Colorants.</summary>
public sealed record PdfOpiProof(int Width,int Height,string ColorSpace,byte[][] Colorants,
    byte[] Samples,byte[] Alpha,double[]? Position,bool Overprint);

public sealed partial class PdfDocument
{
    /// <summary>Prepare a cropped image from local replacement pixels.
    /// The caller performs placement in its output context, overprinting,
    /// and colour management for its press. The PDF remains unchanged.</summary>
    public PdfOpiProof PrepareOpiImage(int objectNumber,PdfOpiSource source,CancellationToken cancellationToken=default)
    {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(source.Data);
        cancellationToken.ThrowIfCancellationRequested();
        CheckExtraction();
        if (IgnoreLegacyPrepress)
            throw new NotSupportedException("OPI proofs are disabled by the reading policy.");
        var data=OpiProxy(objectNumber,cancellationToken).Attributes;
        int w=source.Width,h=source.Height,n=source.Components,b=source.BitsPerSample;
        if (w is <=0 or >1_000_000 || h is <=0 or >1_000_000 || n is not (1 or 3 or 4) || b is <1 or >16)
            throw new ArgumentException("Unsupported OPI sample layout.");
        int stride=(w*n*b+7)/8;
        if ((long)stride*h!=source.Data.Length)
            throw new ArgumentException("Unexpected OPI sample byte count.");
        if (data.ImageType is [int components,int bits] && (components!=n || bits!=b) ||
            data.GrayMap!=null && (n!=1 || data.GrayMap.Length!=(1<<b)))
            throw new ArgumentException("OPI sample description differs from supplied source.");

        bool legacy=data.Version=="1.3";
        bool colored=legacy && n==1, process=colored && data.ColorType=="Process";
        bool monochrome=data.InkMode is "monochrome" or "registration";
        if (monochrome && n!=1) throw new ArgumentException("Expected monochrome source for OPI ink selection.");
        PdfOpiInk[] inks=colored && !process ? [new(data.Color!.Name,data.Tint!.Value)] :
            data.InkMode=="registration" ? [new("All"u8.ToArray(),1)] : data.Inks ?? [];
        int channels=inks.Length!=0 ? inks.Length : process ? 4 : n;
        string space=inks.Length>0 ? (inks.Length==1 ? "Separation" : "DeviceN") :
            channels==1 ? "DeviceGray" : channels==3 ? "DeviceRGB" : "DeviceCMYK";
        var size=data.Size ?? [w,h];
        var crop=data.CropFixed ?? data.CropRect ?? [0,0,size[0],size[1]];
        if (crop[0]<0 || crop[1]<0 || crop[0]>=crop[2] || crop[1]>=crop[3] ||
            crop[2]>size[0] || crop[3]>size[1])
            throw new InvalidDataException("Replacement crop lies outside the supplied image.");
        // The proxy dimensions describe the crop coordinates. The host can
        // supply more samples than the proxy, including fractional extents.
        double left=crop[0]/size[0]*w, top=crop[1]/size[1]*h;
        double width=(crop[2]-crop[0])/size[0]*w, height=(crop[3]-crop[1])/size[1]*h;
        int columns=Math.Max(1,(int)Math.Ceiling(width)), rows=Math.Max(1,(int)Math.Ceiling(height));
        if (channels>256 || (long)columns*rows*(channels+1)>128_000_000)
            throw new InvalidDataException("OPI replacement size limit.");
        var pixels=new byte[columns*rows*channels];
        var alpha=new byte[columns*rows];
        var c=data.Color;
        double[] processInks=process ? [c!.Cyan,c.Magenta,c.Yellow,c.Black] : [];
        int max=(1<<b)-1;
        static byte Byte(double value)=>(byte)Math.Clamp(Math.Round(value*255,MidpointRounding.AwayFromZero),0,255);
        Span<double> values=stackalloc double[4];
        for (int y=0;y<rows;y++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            int row=Math.Min(h-1,(int)(top+(y+0.5)*height/rows))*stride;
            for (int x=0;x<columns;x++)
            {
                if ((x&4095)==0) cancellationToken.ThrowIfCancellationRequested();
                int bit=Math.Min(w-1,(int)(left+(x+0.5)*width/columns))*n*b;
                bool white=true;
                for (int j=0;j<n;j++)
                {
                    int raw=0;
                    for (int k=0;k<b;k++,bit++)
                        raw=(raw<<1)|((source.Data[row+bit/8]>>(7-bit%8))&1);
                    double mapped=data.GrayMap is { } transfer ? transfer[raw]/65535d : raw/(double)max;
                    values[j]=mapped;
                    white &= mapped==(n==4 ? 0 : 1);
                }
                int index=y*columns+x;
                alpha[index]=white && data.Transparency==true ? (byte)0 : (byte)255;
                for (int channel=0;channel<channels;channel++)
                {
                    double value=process ? processInks[channel]*(1-values[0])*data.Tint!.Value :
                        inks.Length>0 ? (1-values[0])*inks[channel].Tint : values[channel];
                    pixels[index*channels+channel]=Byte(value);
                }
            }
        }
        return new(columns,rows,space,inks.Select(i=>i.Name).ToArray(),pixels,alpha,data.Position,data.Overprint);
    }
}
