using System.Buffers.Binary;

namespace FreeSlate.Pdf;

internal static partial class Jpx
{
    // One contiguous JP2 codestream for sRGB or grayscale. Use JPX
    // baseline with an ICC description for profiled or vendor-defined data.
    internal static byte[] Encode(PdfRasterPage image,int components,CancellationToken token,
        PdfJpxVendorColor? vendor=null)
    {
        int width=image.Columns,height=image.Rows,bits=image.BitsPerComponent;
        int nx=Ceil(width,64),ny=Ceil(height,64);
        long samples=(long)width*height*components;
        if ((long)nx*ny>65535 || samples>56000000 || samples*(3*bits-2)>1500000000)
            throw new InvalidDataException("JPEG 2000 tile or coding work limit.");
        bool extended=image.IccProfile!=null || vendor!=null;
        if (vendor==null && (components==2 || components==4 && !extended))
            throw new ArgumentException("Expected gray, RGB or ICC-profiled CMYK for a JPEG 2000 scan.");

        using var buffer=new MemoryStream();
        void Byte(int value) => buffer.WriteByte((byte)value);
        void Word(int value) { Byte(value>>8); Byte(value); }
        void Long(int value) { Word(value>>16); Word(value); }
        void Patch(int position,int value) =>
            BinaryPrimitives.WriteInt32BigEndian(buffer.GetBuffer().AsSpan(position),value);
        int At() => checked((int)buffer.Position);
        int Box(ReadOnlySpan<byte> tag)
        {
            int start=At();
            Long(0);
            buffer.Write(tag);
            return start;
        }
        void End(int start) => Patch(start,At()-start);

        int signature=Box("jP  "u8);
        Long(0x0d0a870a);
        End(signature);
        int brand=Box("ftyp"u8);
        buffer.Write(extended ? "jpx "u8 : "jp2 "u8);
        Long(0);
        buffer.Write(extended ? "jpx jpxb"u8 : "jp2 "u8);
        End(brand);
        if (extended)
        {
            // T.801 M.6 and Tables M.14 and M.15. Bit 6 accepts either
            // the ICC fallback (44) or the supplied vendor colour feature.
            // Every other bit is an independent structural requirement.
            int req=Box("rreq"u8);
            int[] features=[1,5,8,12,18,20,22,24,31,44];
            Byte(2);
            Word(0xffc0);
            Word(0xffc0);
            Word(features.Length);
            for (int i=0;i<features.Length;i++)
            {
                Word(features[i]);
                Word(0x8000>>i);
            }
            Word(vendor==null ? 0 : 1);
            if (vendor!=null)
            {
                buffer.Write(vendor.ReaderFeatureId.ToByteArray(bigEndian:true));
                Word(0x0040);
            }
            End(req);
        }

        int header=Box("jp2h"u8);
        int info=Box("ihdr"u8);
        Long(height);
        Long(width);
        Word(components);
        Byte(bits-1);
        Byte(7);
        Byte(0);
        Byte(0);
        End(info);
        // M.9.2.4 requires a baseline alternative. The vendor method
        // M.11.7.3.3 contains only VCLR followed by the vendor's VP bytes.
        if (vendor!=null)
        {
            int custom=Box("colr"u8);
            Byte(4); Byte(1); Byte(1);
            buffer.Write(vendor.ColorSpaceId.ToByteArray(bigEndian:true));
            if (vendor.Parameters!=null) buffer.Write(vendor.Parameters);
            End(custom);
        }
        int colour=Box("colr"u8);
        Byte(extended ? 3 : 1);
        Byte(0);
        Byte(vendor?.ProfileApproximation ?? (extended ? 1 : 0));
        if ((vendor?.InputProfile ?? image.IccProfile) is { } profile) buffer.Write(profile);
        else Long(components==1 ? 17 : 16);
        End(colour);
        // T.800 I.5.3.7.2. A PDF page defines the display size. Do not
        // claim to know the optical resolution of a physical scanner.
        // Store a rational number of grid points per metre, with a decimal
        // exponent so common inch resolutions are represented exactly.
        double ppm=image.Dpi/0.0254;
        int exponent=(int)Math.Floor(Math.Log10(ppm));
        double scaled=ppm/Math.Pow(10,exponent);
        int numerator=0,denominator=1;
        double best=double.MaxValue;
        for (int d=1;d<=65535;d++)
        {
            int n=(int)Math.Round(d*scaled);
            if (n>65535) break;
            double error=Math.Abs(scaled-n/(double)d);
            if (error>=best) continue;
            best=error;
            numerator=n;
            denominator=d;
            if (best<=1e-12) break;
        }
        int resolution=Box("res "u8);
        int display=Box("resd"u8);
        Word(numerator); Word(denominator);
        Word(numerator); Word(denominator);
        Byte(exponent); Byte(exponent);
        End(display);
        End(resolution);
        End(header);

        int stream=Box("jp2c"u8);
        Word(0xff4f);
        Word(0xff51);
        Word(38+3*components);
        Word(0);
        Long(width); Long(height);
        Long(0); Long(0);
        Long(64); Long(64);
        Long(0); Long(0);
        Word(components);
        for (int c=0;c<components;c++)
        {
            Byte(bits-1);
            Byte(1); Byte(1);
        }
        Word(0xff52); // COD
        Word(12);
        Byte(0); Byte(0);
        Word(1);
        Byte(0); Byte(0);
        Byte(4); Byte(4);
        Byte(0); Byte(1);
        Word(0xff5c); // QCD, two guard bits and no quantization.
        Word(4);
        Byte(0x40);
        Byte(bits<<3);

        for (int y=0;y<ny;y++)
        for (int x=0;x<nx;x++)
        {
            token.ThrowIfCancellationRequested();
            int left=x*64,top=y*64;
            int w=Math.Min(width-left,64),h=Math.Min(height-top,64);
            int start=At();
            Word(0xff90);
            Word(10);
            Word(y*nx+x);
            Long(0);
            Byte(0); Byte(1);
            Word(0xff93);
            for (int c=0;c<components;c++)
            {
                var block=new Coefficients(w,h,0,0);
                block.Encode(buffer,image,components,c,left,top);
            }
            Patch(start+6,At()-start);
            if (buffer.Length>PdfFile.Limit-2) throw new InvalidDataException("JPEG 2000 output size limit.");
        }
        Word(0xffd9);
        End(stream);
        return buffer.ToArray();
    }
}
