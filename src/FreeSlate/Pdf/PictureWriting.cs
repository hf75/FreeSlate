using System.Buffers.Binary;
using FreeSlate.Html;
using FreeSlate.Metafiles;

namespace FreeSlate.Pdf;

/// <summary>A picture that is put into a file. A JPEG picture stays the one it is, others are stored without a loss, and the page of
/// a PDF file is a form.</summary>
/// <param name="Width">Its width as it is to be seen, in points.</param>
/// <param name="Upright">Puts the unit square of the picture in the unit square in which it is seen upright, both of
/// them with their origin at the lower left corner.</param>
sealed partial record WrittenPicture(Reference Image,double Width,double Height,Matrix Upright)
{
    /// <summary>The size of a picture as it is to be seen, in points, and how it gets upright.</summary>
    /// <param name="page">The number of the page, if it is a PDF file.</param>
    internal static (double Width,double Height,Matrix Upright) Measure(byte[] data,int page = 1)
    {
        if (IsPdf(data)) return PdfDocument.MeasurePage(data,page);
        var (width,height,dpiX,dpiY) = ImageInfo.Read(data);
        if (width <= 0 || height <= 0) throw new InvalidDataException(Expected);
        double w = width*72d/(dpiX > 0 ? dpiX : 96), h = height*72d/(dpiY > 0 ? dpiY : 96);
        var turn = Orientation(data);
        return turn is { A:0 } ? (h,w,turn) : (w,h,turn);
    }

    const string Expected = "Expected a picture in one of the formats PNG, JPEG, GIF, BMP and TIFF, or a PDF file.";

    // 7.5.2. Something else can stand before the header.
    static bool IsPdf(byte[] data) => data.AsSpan(0,Math.Min(1024,data.Length)).IndexOf("%PDF-"u8) >= 0;

    /// <param name="page">The number of the page, if it is a PDF file.</param>
    /// <param name="opaque">Whether nothing behind it can be seen through it.</param>
    internal static WrittenPicture Add(PdfFile.PlannedObjects objects,byte[] data,int page,bool opaque,CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        if (IsPdf(data)) return PdfDocument.PageForm(objects,data,page,!opaque,token);
        var plan = objects.Plan;
        var image = Jpeg(plan,data) ?? Plain(plan,data,token) ?? throw new InvalidDataException(Expected);
        var (width,height,upright) = Measure(data);
        return new(image,width,height,upright);
    }

    static Reference? Jpeg(ObjectPlan plan,byte[] data)
    {
        if (Dct.Describe(data) is not { Height:>0,Count:1 or 3 or 4 } header || Dct.RequiresSampleDecoding(data)) return null;
        var image = Samples(header.Width,header.Height,header.Count switch { 1 => "DeviceGray", 3 => "DeviceRGB", _ => "DeviceCMYK" });
        if (Profile(data) is { } profile && Describes(profile,header.Count))
            image["ColorSpace"] = new object[] { "ICCBased",plan.Add(PageOverlay.Stream(profile,new() { ["N"] = header.Count,["Alternate"] = image["ColorSpace"] })) };
        // Adobe's programs store ink as the light that is left.
        if (header.Count == 4 && Segments(data).Any(s => s.Marker == 0xee && data.AsSpan(s.At,Math.Min(5,s.Length)).SequenceEqual("Adobe"u8)))
            image["Decode"] = new object[] { 1,0,1,0,1,0,1,0 };
        image["Filter"] = "DCTDecode";
        image.Stream = data;
        return plan.Add(image);
    }

    static Reference? Plain(ObjectPlan plan,byte[] data,CancellationToken token)
    {
        if (PicturePixels.Decode(data) is not var (w,h,pixels)) return null;
        bool gray = true, clear = false;
        for (int i = 0; i < pixels.Length; i += 4)
        {
            gray &= pixels[i] == pixels[i+1] && pixels[i] == pixels[i+2];
            clear |= pixels[i+3] != 255;
        }
        int parts = gray ? 1 : 3;
        var colors = new byte[w*h*parts];
        byte[]? alpha = clear ? new byte[w*h] : null;
        for (int i = 0; i < w*h; i++)
        {
            for (int c = 0; c < parts; c++) colors[i*parts+c] = pixels[4*i+c];
            if (alpha != null) alpha[i] = pixels[4*i+3];
        }
        token.ThrowIfCancellationRequested();
        var image = Packed(Samples(w,h,gray ? "DeviceGray" : "DeviceRGB"),colors,w*parts,parts);
        if (alpha != null) image["SMask"] = plan.Add(Packed(Samples(w,h,"DeviceGray"),alpha,w,1));
        return plan.Add(image);
    }

    static Dict Samples(int width,int height,string space) => new()
    {
        ["Type"] = "XObject", ["Subtype"] = "Image", ["Width"] = width, ["Height"] = height, ["ColorSpace"] = space, ["BitsPerComponent"] = 8
    };

    // 7.4.4.4. Every row says how it differs from the one above it or from the pixel before.
    static Dict Packed(Dict image,byte[] samples,int row,int parts)
    {
        int rows = samples.Length/row;
        var filtered = new byte[samples.Length+rows];
        for (int y = 0; y < rows; y++)
        {
            var line = samples.AsSpan(y*row,row);
            var above = y == 0 ? default : samples.AsSpan((y-1)*row,row);
            long left = 0, up = 0;
            for (int x = 0; x < row; x++)
            {
                left += Math.Abs((int)(sbyte)(line[x]-(x >= parts ? line[x-parts] : 0)));
                up += Math.Abs((int)(sbyte)(line[x]-(y == 0 ? 0 : above[x])));
            }
            var target = filtered.AsSpan(y*(row+1),row+1);
            target[0] = (byte)(up < left ? 2 : 1);
            for (int x = 0; x < row; x++)
                target[x+1] = (byte)(line[x]-(up < left ? y == 0 ? 0 : above[x] : x >= parts ? line[x-parts] : 0));
        }
        byte[] plain = PdfFile.Deflated(samples), predicted = PdfFile.Deflated(filtered);
        image["Filter"] = "FlateDecode";
        if (predicted.Length < plain.Length)
        {
            image["DecodeParms"] = new Dict { ["Predictor"] = 15,["Colors"] = parts,["BitsPerComponent"] = 8,["Columns"] = row/parts };
            image.Stream = predicted;
        }
        else image.Stream = plain;
        return image;
    }

    static IEnumerable<(int Marker,int At,int Length)> Segments(byte[] jpeg)
    {
        for (int at = 2; at+4 <= jpeg.Length && jpeg[at] == 0xff;)
        {
            int marker = jpeg[at+1];
            if (marker == 0xff) { at++; continue; }
            int length = BinaryPrimitives.ReadUInt16BigEndian(jpeg.AsSpan(at+2));
            if (marker is 0xda or 0xd9 || length < 2 || at+2+length > jpeg.Length) yield break;
            yield return (marker,at+4,length-2);
            at += 2+length;
        }
    }

    // ICC.1, B.4. A profile can be cut into several segments.
    static byte[]? Profile(byte[] jpeg)
    {
        var parts = Segments(jpeg).Where(s => s.Marker == 0xe2 && s.Length > 14 && jpeg.AsSpan(s.At,12).SequenceEqual("ICC_PROFILE\0"u8))
            .Select(s => (Number:jpeg[s.At+12],Count:jpeg[s.At+13],s.At,s.Length)).OrderBy(s => s.Number).ToArray();
        if (parts.Length == 0 || parts.Where((p,i) => p.Number != i+1 || p.Count != parts.Length).Any()) return null;
        return parts.SelectMany(p => jpeg[(p.At+14)..(p.At+p.Length)]).ToArray();
    }

    static bool Describes(byte[] profile,int parts)
    {
        if (profile.Length < 128 || profile[8] > 4 || BinaryPrimitives.ReadUInt32BigEndian(profile) != profile.Length) return false;
        try { return new PdfColorProfile(profile).Components == parts; }
        catch (Exception ex) when (ex is InvalidDataException or NotSupportedException or ArgumentException) { return false; }
    }

    // Exif 2.3, 4.6.4: a camera that was turned says so instead of turning the picture. Where that is written, and whether
    // its lower byte is the first one.
    static IEnumerable<(int At,bool Little)> Turns(byte[] data)
    {
        if (data is not [0xff,0xd8,..]) yield break;
        foreach (var (marker,at,length) in Segments(data))
        {
            if (marker != 0xe1 || length < 14 || !data.AsSpan(at,6).SequenceEqual("Exif\0\0"u8)) continue;
            int start = at+6, size = length-6;
            bool little = data[start] == 'I';
            int Word(long i) => i < 0 || i+2 > size ? 0 : little ? BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(start+(int)i)) :
                BinaryPrimitives.ReadUInt16BigEndian(data.AsSpan(start+(int)i));
            long first = little ? BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(start+4)) : BinaryPrimitives.ReadUInt32BigEndian(data.AsSpan(start+4));
            int count = Word(first);
            for (int i = 0; i < count; i++)
                if (Word(first+2+12L*i) == 0x112 && first+2+12L*i+10 <= size) yield return (start+(int)(first+2+12L*i+8),little);
        }
    }

    /// <summary>7.4.8. What a camera says about how it was held means nothing in a PDF file. Programs that show pictures
    /// outside of one follow it.</summary>
    internal static byte[] Unturned(byte[] jpeg)
    {
        var turns = Turns(jpeg).ToArray();
        if (turns.Length == 0) return jpeg;
        jpeg = (byte[])jpeg.Clone();
        foreach (var (at,little) in turns) (jpeg[at],jpeg[at+1]) = little ? ((byte)1,(byte)0) : ((byte)0,(byte)1);
        return jpeg;
    }

    static Matrix Orientation(byte[] data)
    {
        int value = Turns(data).Select(t => t.Little ? data[t.At]|data[t.At+1]<<8 : data[t.At]<<8|data[t.At+1]).FirstOrDefault(1);
        return value switch
        {
            2 => new(-1,0,0,1,1,0), 3 => new(-1,0,0,-1,1,1), 4 => new(1,0,0,-1,0,1),
            5 => new(0,-1,-1,0,1,1), 6 => new(0,-1,1,0,0,1), 7 => new(0,1,1,0,0,0), 8 => new(0,1,-1,0,1,0), _ => Matrix.Identity
        };
    }
}
