using FreeSlate.Pdf;

namespace FreeSlate
{
    /// <summary>A JPX method 4 colour description supplied by its vendor. The
    /// colour-space and reader-feature UUIDs, optional parameter bytes and the
    /// correspondence of the two colour descriptions are the caller's responsibility.
    /// InputProfile is the separate JPX baseline fallback, an nCLR ICC input LUT.
    /// AlternateSamples is the PDF DeviceN tint table. Store an eight-bit tuple
    /// per grid point in the alternate space, first colourant varying fastest.</summary>
    public sealed record PdfJpxVendorColor(Guid ColorSpaceId, Guid ReaderFeatureId, string[] Colorants,
        byte[] InputProfile, byte[] AlternateSamples, byte[]? Parameters = null, int ProfileApproximation = 1,
        string AlternateColorSpace = "DeviceRGB", int GridPoints = 2);

    public sealed partial class PdfDocument
    {
        static PdfJpxVendorColor? VendorColor(PdfRasterPage page,ref long budget,CancellationToken token)
        {
            if (page.JpxVendor is not { } item) return null;
            if (!page.Jpeg2000 || page.ColorSpace!="DeviceN" || item.Colorants is not { Length: >=2 and <=15 } ||
                item.InputProfile is not { Length: >=132 and <=16_777_216 } ||
                item.AlternateSamples is not { Length: >0 and <=16_777_216 } ||
                item.Parameters is { Length: >1_048_576 } || item.ProfileApproximation is <1 or >3 ||
                item.ColorSpaceId==Guid.Empty || item.ReaderFeatureId==Guid.Empty ||
                item.GridPoints is <2 or >255 || item.AlternateColorSpace is not ("DeviceRGB" or "DeviceCMYK"))
                throw new ArgumentException("Expected a complete DeviceN JPEG 2000 vendor colour description.");

            if ((budget-=item.InputProfile.Length+item.AlternateSamples.Length+(item.Parameters?.Length??0))<0)
                throw new InvalidDataException("PDF raster input size limit.");
            var names=item.Colorants.ToArray();
            var used=new HashSet<string>(StringComparer.Ordinal);
            int length=item.AlternateColorSpace=="DeviceRGB" ? 3 : 4;
            foreach (string name in names)
            {
                if (name is null or "All" or "None" || name.Length is 0 or >127 ||
                    name.AsSpan().IndexOfAnyExceptInRange((char)1,(char)255)>=0 || !used.Add(name))
                    throw new ArgumentException("Expected distinct DeviceN ink names.");
                if (length>item.AlternateSamples.Length/item.GridPoints)
                    throw new ArgumentException("Short DeviceN tint table.");
                length*=item.GridPoints;
            }
            if (length!=item.AlternateSamples.Length)
                throw new ArgumentException("Excess DeviceN tint table data.");

            var profile=item.InputProfile.ToArray();
            IccProfile.CheckJpxInput(profile,names.Length,token);
            return item with {Colorants=names,InputProfile=profile,
                AlternateSamples=item.AlternateSamples.ToArray(),Parameters=item.Parameters?.ToArray()};
        }

        static object[] VendorInks(ObjectPlan plan,PdfJpxVendorColor item,object alternate)
        {
            int channels=item.Colorants.Length;
            object[] Intervals(int n) => Enumerable.Range(0,n*2).Select(i=>(object)(i%2)).ToArray();
            var tint=plan.Add(new Dict
            {
                ["FunctionType"]=0,["BitsPerSample"]=8,
                ["Size"]=Enumerable.Repeat((object)item.GridPoints,channels).ToArray(),
                ["Domain"]=Intervals(channels),["Range"]=Intervals(item.AlternateColorSpace=="DeviceRGB" ? 3 : 4),
                Stream=item.AlternateSamples
            });
            return ["DeviceN",item.Colorants.Cast<object>().ToArray(),alternate,tint];
        }
    }
}

namespace FreeSlate.Pdf
{
    internal sealed partial class IccProfile
    {
        // ICC.1, 8.3.2 and Table G.1. This profile belongs in the JPX colr
        // box. PDF ICCBased itself supports only one, three or four components.
        internal static void CheckJpxInput(byte[] data,int channels,CancellationToken token)
        {
            var b=data.AsSpan();
            if (b[8] is not (2 or 4) || b[10]!=0 || b[11]!=0 || !b[12..16].SequenceEqual("scnr"u8) ||
                b[16]!="0123456789ABCDEF"[channels] || !b[17..20].SequenceEqual("CLR"u8) ||
                !b[20..24].SequenceEqual("XYZ "u8) && !b[20..24].SequenceEqual("Lab "u8))
                throw new InvalidDataException("Expected a matching multichannel ICC input profile.");
            CheckDirectory(data,(_,message)=>throw new InvalidDataException(message),token);
            int total=U32(b,128);
            ReadOnlyMemory<byte> Required(ReadOnlySpan<byte> signature)
            {
                for (int i=0;i<total;i++)
                {
                    var entry=data.AsSpan(132+12*i,12);
                    if (entry[..4].SequenceEqual(signature))
                        return data.AsMemory(U32(entry,4),U32(entry,8));
                }
                throw new InvalidDataException("Missing required JPEG 2000 ICC input tag.");
            }

            var white=Required("wtpt"u8).Span;
            var description=Required("desc"u8).Span;
            var copyright=Required("cprt"u8).Span;
            if (white.Length<20 || !white.StartsWith("XYZ "u8) ||
                !description.StartsWith(b[8]==4 ? "mluc"u8 : "desc"u8) ||
                !copyright.StartsWith(b[8]==4 ? "mluc"u8 : "text"u8))
                throw new InvalidDataException("Invalid JPEG 2000 ICC input profile metadata.");
            try
            {
                var lut=new Pipeline(Required("A2B0"u8),channels);
                Span<double> sample=stackalloc double[MultiProcess.MaxChannels];
                for (int i=0;i<channels;i++) sample[i]=lut.Input[i].Apply(0.5);
                lut.Transform(sample);
                if (!double.IsFinite(sample[0]+sample[1]+sample[2])) throw new InvalidDataException();
            }
            catch (Exception ex) when (ex is InvalidDataException or ArgumentOutOfRangeException or OverflowException or IndexOutOfRangeException)
            {
                throw new InvalidDataException("Invalid JPEG 2000 ICC input transform.",ex);
            }
        }
    }
}
