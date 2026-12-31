using FreeSlate.Html;

namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    /// <summary>A picture without what it shows in some areas. Everything outside of them stays exactly what it was, except for
    /// JPEG blocks that reach into one, and pictures that were compressed with JPEG 2000 are bigger afterwards.</summary>
    /// <param name="areas">The areas in the unit square the picture fills.</param>
    /// <param name="ctm">From this square to the page.</param>
    /// <param name="cut">Whether it still must not be drawn in the areas: they have no color of the paper there, or pixels stay
    /// that also cover much around the areas.</param>
    /// <returns>The picture itself if it has nothing there, and null if it cannot be read.</returns>
    internal Dict? Blanked(PdfFile.PlannedObjects objects,Dict image,Dict resources,IReadOnlyList<ConvexArea> areas,Matrix ctm,out bool cut)
    {
        cut = false;
        // Every picture has the budget of a page for itself.
        pixels = 0;
        try
        {
            if (!file.DataAvailable(image)) return null;
            var space = ImageSpace(image,resources);
            var plane = Blanked(image,space,areas,ctm,file.Resolve(image.Get("ImageMask")) is true ? 1 : null,ref cut,out var opacity);
            if (opacity != null) plane!["SMask"] = objects.Add(opacity);
            foreach (string key in new[] { "SMask","Mask" })
            {
                // 11.6.5.2. A soft mask takes the place of the other one. Both can show the outline of what is there.
                if (file.Dictionary(image.Get(key)) is not { Stream:not null } mask || plane != null && !plane.ContainsKey(key)) continue;
                if (!file.DataAvailable(mask)) return null;
                bool inside = false;
                if (Blanked(mask,ImageSpace(mask,resources) ?? "DeviceGray",areas,ctm,key == "Mask" ? 1 : 0,ref inside,out _) is not { } other) continue;
                cut |= inside;
                if (plane == null)
                {
                    // The colors stay as they are stored.
                    if (image.ExplicitCryptFilter != null) return null;
                    plane = ObjectPlan.Copy(image,Shown);
                    plane.Stream = image.Stream;
                }
                plane[key] = objects.Add(other);
            }
            if (plane == null) return image;
            plane["Type"] = "XObject";
            plane["Subtype"] = "Image";
            return plane;
        }
        // One that is only too big is not damaged, so it must not vanish.
        catch (NotSupportedException) { return null; }
        catch (InvalidDataException ex) when (!PdfDiagnostics.IsProcessingLimit(ex)) { return null; }
    }

    /// <summary>Whether a picture can be drawn at all.</summary>
    internal bool Readable(Dict image,Dict resources)
    {
        pixels = imageSamples = 0;
        try
        {
            if (!file.DataAvailable(image)) return false;
            int width = (int)file.Num(image.Get("Width")), height = (int)file.Num(image.Get("Height"));
            Validate(width,height);
            _ = DecodeSamples(image,ImageSpace(image,resources),width,height);
            return true;
        }
        catch (Exception ex) when (ex is NotSupportedException or InvalidDataException) { return false; }
    }

    /// <summary>Whether some areas of a picture, or of its masks, hold more than a single color, so that something can be
    /// recognized there. Areas that have been blanked hold nothing.</summary>
    /// <param name="areas">The areas in the unit square the picture fills.</param>
    /// <returns>For each of the areas whether it does.</returns>
    internal bool[] Shows(Dict image,Dict resources,IReadOnlyList<ConvexArea> areas,Matrix ctm)
    {
        var result = new bool[areas.Count];
        pixels = imageSamples = 0;
        try
        {
            if (!file.DataAvailable(image)) return result;
            Look(image,ImageSpace(image,resources));
            foreach (string key in new[] { "SMask","Mask" })
                if (file.Dictionary(image.Get(key)) is { Stream:not null } mask && file.DataAvailable(mask)) Look(mask,ImageSpace(mask,resources) ?? "DeviceGray");
            return result;
        }
        catch (Exception ex) when (ex is NotSupportedException or InvalidDataException) { return new bool[areas.Count]; }

        void Look(Dict plane,object? space)
        {
            int width = (int)file.Num(plane.Get("Width")), height = (int)file.Num(plane.Get("Height"));
            Validate(width,height);
            PixelData? data = null;
            for (int i = 0; i < result.Length; i++)
                if (!result[i] && PixelAreas.Of([areas[i]],width,height,Coarse(ctm,width,height)) is { Any:true } own)
                    result[i] = Varied(data ??= DecodeSamples(plane,space,width,height),own,Codec(plane) is "DCTDecode" or "DCT");
        }
    }

    bool Varied(PixelData data,PixelAreas own,bool photo)
    {
        int width = own.Width, height = own.Height;
        // JPEG stores blocks. One that is blanked has a single color again, and where an area ends within a block some of the
        // rest shines through. The colors of up to four blocks belong together.
        int side = photo ? 16 : 1, channels = data.Stored;
        var low = new int[channels];
        var high = new int[channels];
        Array.Fill(low,int.MaxValue);
        Array.Fill(high,int.MinValue);
        var inside = new bool[side][];
        for (int j = 0; j < side; j++) inside[j] = new bool[width];
        for (int top = 0; top < height; top += side)
        {
            TraceToken.ThrowIfCancellationRequested();
            int rows = Math.Min(side,height-top);
            bool any = false;
            for (int j = 0; j < rows; j++)
            {
                Array.Clear(inside[j]);
                foreach (var (from,to) in own.Row(top+j))
                {
                    inside[j].AsSpan(from,to-from).Fill(true);
                    any = true;
                }
            }
            if (!any) continue;
            for (int left = 0; left < width; left += side)
            {
                int columns = Math.Min(side,width-left), count = 0;
                for (int j = 0; j < rows; j++) count += inside[j].AsSpan(left,columns).Count(true);
                if (count == 0) continue;
                if (count < rows*columns)
                {
                    if (Edge(top,left,rows,columns)) return true;
                    continue;
                }
                double least = double.MaxValue, most = double.MinValue;
                for (int j = 0; j < rows; j++)
                    for (int i = 0; i < columns; i++)
                    {
                        // Colors that are stored with fewer pixels flow a little into the block next to them, light does not.
                        if (photo && (Math.Min(i,j) < 2 || j >= rows-2 || i >= columns-2))
                        {
                            double light = Light(top+j,left+i);
                            (least,most) = (Math.Min(least,light),Math.Max(most,light));
                            continue;
                        }
                        for (int c = 0; c < channels; c++)
                        {
                            int sample = PdfFile.Sample(data.Bytes,(top+j)*data.Stride,(left+i)*channels+c,data.Bits);
                            low[c] = Math.Min(low[c],sample);
                            high[c] = Math.Max(high[c],sample);
                        }
                    }
                if (most-least > 48) return true;
                for (int c = 0; c < channels; c++)
                    if (high[c]-low[c] > (photo ? 16 : 0)) return true;
            }
        }
        return false;

        // Whether some pixels of an area stand out clearly from the rest of their block.
        bool Edge(int top,int left,int rows,int columns)
        {
            for (int v = 0; v < rows; v += 8)
                for (int h = 0; h < columns; h += 8)
                {
                    double sum = 0, least = double.MaxValue, most = double.MinValue;
                    int beside = 0, far = 0;
                    for (int pass = 0; pass < 2; pass++)
                        for (int j = v; j < Math.Min(v+8,rows); j++)
                            for (int i = h; i < Math.Min(h+8,columns); i++)
                            {
                                double light = Light(top+j,left+i);
                                if (pass == 0 && !inside[j][left+i])
                                {
                                    sum += light;
                                    beside++;
                                }
                                if (pass == 0 || !inside[j][left+i]) continue;
                                (least,most) = (Math.Min(least,light),Math.Max(most,light));
                                if (beside != 0 && Math.Abs(light-sum/beside) > 48) far++;
                            }
                    if (beside == 0 ? most-least > 48 : far >= 4) return true;
                }
            return false;
        }

        double Light(int y,int x)
        {
            double Sample(int c) => PdfFile.Sample(data.Bytes,y*data.Stride,x*channels+c,data.Bits);
            return channels < 3 ? Sample(0) : .299*Sample(0)+.587*Sample(1)+.114*Sample(2)+(channels > 3 ? Sample(3) : 0);
        }
    }

    // What a pixel shows of more than a point and a half is there for everybody to see beside an area it reaches into.
    static bool Coarse(Matrix ctm,int width,int height) => Math.Max(Math.Sqrt(ctm.A*ctm.A+ctm.B*ctm.B)/width,Math.Sqrt(ctm.C*ctm.C+ctm.D*ctm.D)/height) > 1.5;

    // What says something about the picture that is not true any more, or shows it as it was.
    static readonly string[] Shown = ["Alternates","OPI","Metadata","PieceInfo","LastModified"];
    static Dict Copy(Dict image) => ObjectPlan.Copy(image,[..Shown,"Length","Filter","DecodeParms","F","FFilter","FDecodeParms","DL","SMaskInData"]);

    // 8.9.7. An inline picture can use shorter names.
    static object? Written(object? space)
    {
        static object? Full(object? name) => name switch { "G" => "DeviceGray", "RGB" => "DeviceRGB", "CMYK" => "DeviceCMYK", "I" => "Indexed", _ => name };
        return space is object?[] list ? list.Select((v,i) => i < 2 ? Full(v) : v).ToArray() : Full(space);
    }

    /// <param name="mask">The value a mask has where nothing is shown. Null for a picture with colors.</param>
    /// <returns>Null if there is nothing in the areas.</returns>
    Dict? Blanked(Dict image,object? space,IReadOnlyList<ConvexArea> areas,Matrix ctm,int? mask,ref bool cut,out Dict? opacity)
    {
        opacity = null;
        int width = (int)file.Num(image.Get("Width")), height = (int)file.Num(image.Get("Height"));
        Validate(width,height);
        var pixels = PixelAreas.Of(areas,width,height,Coarse(ctm,width,height));
        cut |= pixels.Partly;
        if (!pixels.Any) return null;
        var codec = Codec(image);
        bool photo = codec is "DCTDecode" or "DCT", jpx = codec == "JPXDecode", stencil = file.Resolve(image.Get("ImageMask")) is true;
        var decode = jpx && !stencil && (file.Version != "2.0" || file.Resolve(image.Get("ColorSpace")) == null) ? [] : file.Numbers(image.Get("Decode"));
        var result = Copy(image);
        if (photo && Components(space) is var count and > 0)
        {
            if (Blank(space,decode,8,count,mask,ref cut) is not { } color) return null;
            int transform = (int)file.Num(ImageParameters(image)?.Get("ColorTransform"),-1);
            if (Dct.Blank(file.DecodeImage(image),width,height,transform,pixels,color,TraceToken) is { } stored)
            {
                result.Stream = stored;
                result["Filter"] = "DCTDecode";
                if (transform >= 0) result["DecodeParms"] = new Dict { ["ColorTransform"] = (double)transform };
                result["ColorSpace"] = Written(space);
                // The blocks at the border of an area hold the color of what is around it.
                cut = true;
                return result;
            }
        }
        var data = DecodeSamples(image,space,width,height);
        space = data.Space;
        var bytes = data.Bytes.AsSpan(0,data.Stride*height).ToArray();
        if (jpx)
        {
            if (decode.Length == 0) result.Remove("Decode");
            if (Transparent(image,data,width,height) is { } key) result["Mask"] = key;
            if (data.Stored > data.Channels) (bytes,opacity) = Parted(bytes,data,width,height,pixels);
        }
        int stride = checked((int)(((long)width*data.Channels*data.Bits+7)/8));
        var samples = Blank(space,decode,data.Bits,data.Channels,mask,ref cut);
        for (int y = 0; y < height; y++)
            foreach (var (from,to) in pixels.Row(y))
                for (int x = from; x < to; x++)
                    for (int c = 0; c < data.Channels; c++) Put(bytes,y*stride,x*data.Channels+c,data.Bits,samples[c]);
        PdfLosslessFilter Lossless(int predictor) => new("FlateDecode",predictor,predictor == 1 ? 1 : data.Channels,predictor == 1 ? 8 : data.Bits,predictor == 1 ? 1 : width);
        PdfLosslessFilter[] filter = [codec switch
        {
            "JBIG2Decode" => new("JBIG2Decode",Jbig2:new(width)),
            "CCITTFaxDecode" or "CCF" => new("CCITTFaxDecode",Fax:new(width,-1,BlackIs1:file.Resolve(ImageParameters(image)?.Get("BlackIs1")) is true)),
            _ => Lossless(1)
        }];
        result.Stream = FilterWriter.Encode(bytes,filter,TraceToken);
        if (filter[0].Name == "FlateDecode" && data.Bits >= 8)
        {
            PdfLosslessFilter[] other = [Lossless(15)];
            if (FilterWriter.Encode(bytes,other,TraceToken) is var packed && packed.Length < result.Stream.Length) (result.Stream,filter) = (packed,other);
        }
        FilterWriter.Describe(result,filter);
        if (!stencil)
        {
            result["ColorSpace"] = Written(space);
            result["BitsPerComponent"] = (double)data.Bits;
        }
        return result;
    }

    static void Put(byte[] data,int row,int index,int bits,int value)
    {
        if (bits == 16)
        {
            data[row+2*index] = (byte)(value >> 8);
            data[row+2*index+1] = (byte)value;
            return;
        }
        int at = row+index*bits/8, shift = 8-bits-index*bits%8, mask = (1 << bits)-1 << shift;
        data[at] = (byte)(data[at] & ~mask | value << shift & mask);
    }

    // 11.6.5.3. The opacity that is stored among the colors of a JPEG 2000 picture gets a picture of its own.
    (byte[] Colors,Dict Opacity) Parted(byte[] bytes,PixelData data,int width,int height,PixelAreas pixels)
    {
        int size = data.Bits/8, max = (1 << data.Bits)-1;
        if (size == 0) throw new NotSupportedException("JPX component layout");
        byte[] colors = new byte[width*height*data.Channels*size], opacity = new byte[width*height*size];
        for (int y = 0,at = 0; y < height; y++)
            for (int x = 0; x < width; x++,at++)
            {
                int alpha = PdfFile.Sample(bytes,y*data.Stride,x*data.Stored+data.Channels,data.Bits);
                for (int c = 0; c < data.Channels; c++)
                {
                    int sample = PdfFile.Sample(bytes,y*data.Stride,x*data.Stored+c,data.Bits);
                    if (data.EmbeddedAlpha == 2 && alpha > 0) sample = (int)Math.Min(max,Math.Round((double)sample*max/alpha));
                    Put(colors,0,at*data.Channels+c,data.Bits,sample);
                }
                Put(opacity,0,at,data.Bits,pixels.Has(x,y) ? 0 : alpha);
            }
        PdfLosslessFilter[] filter = [new("FlateDecode",15,1,data.Bits,width)];
        var mask = new Dict
        {
            ["Type"] = "XObject", ["Subtype"] = "Image", ["Width"] = (double)width, ["Height"] = (double)height, ["ColorSpace"] = "DeviceGray",
            ["BitsPerComponent"] = (double)data.Bits, Stream = FilterWriter.Encode(opacity,filter,TraceToken)
        };
        FilterWriter.Describe(mask,filter);
        return (colors,mask);
    }

    // 8.9.6.4. Which pixels of a JPEG 2000 picture are transparent because of their color can depend on what only its own form
    // of storage knows.
    Dict? Transparent(Dict image,PixelData data,int width,int height)
    {
        double[] key = data.EmbeddedAlpha == 0 && file.Dictionary(image.Get("SMask")) == null ? file.Numbers(image.Get("Mask")) : [];
        bool keyed = key.Length == 2*data.Channels;
        if (data.ChromaMiss == null && (!keyed || data.KeyMiss == null && data.NativeDepths?.Take(data.Channels).All(n => n == data.Bits) != false)) return null;
        int stride = (width+7)/8, max = (1 << data.Bits)-1;
        var bits = new byte[stride*height];
        for (int y = 0; y < height; y++)
            for (int x = 0; x < width; x++)
            {
                bool masked = keyed && (data.KeyMiss == null || !data.KeyMiss[y*width+x]);
                for (int c = 0; masked && data.KeyMiss == null && c < data.Channels; c++)
                {
                    double sample = PdfFile.Sample(data.Bytes,y*data.Stride,x*data.Stored+c,data.Bits);
                    if (data.NativeDepths is { } native && native[c] != data.Bits) sample = Math.Round(sample*((1L << native[c])-1)/max);
                    masked = sample >= key[2*c] && sample <= key[2*c+1];
                }
                if (masked || data.ChromaMiss != null && !data.ChromaMiss[y*width+x]) bits[y*stride+x/8] |= (byte)(128 >> x%8);
            }
        PdfLosslessFilter[] filter = [new("FlateDecode")];
        var mask = new Dict
        {
            ["Type"] = "XObject", ["Subtype"] = "Image", ["Width"] = (double)width, ["Height"] = (double)height, ["ImageMask"] = true,
            ["BitsPerComponent"] = 1d, Stream = FilterWriter.Encode(bits,filter,TraceToken)
        };
        FilterWriter.Describe(mask,filter);
        return mask;
    }

    /// <summary>The samples of a pixel that leaves the paper as it is.</summary>
    int[] Blank(object? space,double[] decode,int bits,int channels,int? mask,ref bool cut)
    {
        int max = (1 << bits)-1;
        var list = Written(file.Resolve(space) is object?[] some ? some : space) as object?[];
        string family = file.Name(list == null ? Written(file.Resolve(space)) : list[0]);
        if (mask == null && family == "Indexed")
        {
            // One of the colors has to do. The nearest to white is not always near.
            int high = (int)Math.Clamp(file.Num(list!.ElementAtOrDefault(2)),0,255), best = 0, least = int.MaxValue;
            for (int sample = 0; sample <= max && least != 0; sample++)
            {
                double index = decode.Length == 2 ? decode[0]+(decode[1]-decode[0])*sample/max : sample;
                if (index > high) continue;
                uint color = Color(space,[Math.Max(0,Math.Floor(index+.5))]);
                int far = Math.Max(255-(int)(color >> 16 & 255),Math.Max(255-(int)(color >> 8 & 255),255-(int)(color & 255)));
                if (far < least) (best,least) = (sample,far);
            }
            cut |= least > 5;
            return [best];
        }
        var paper = new double[channels];
        if (mask is int value) Array.Fill(paper,value);
        else if (family is "DeviceGray" or "CalGray" or "DeviceRGB" or "CalRGB" || family == "ICCBased" && channels is 1 or 3) Array.Fill(paper,1);
        var parameters = file.Dictionary(list?.ElementAtOrDefault(1));
        if (mask == null && (family == "Lab" || family == "ICCBased" && file.Name(file.Array(parameters?.Get("Alternate")).FirstOrDefault()) == "Lab")) paper = [100,0,0];
        var limits = mask != null ? [0,1] : file.ImageRanges(space,channels,max);
        if (decode.Length != 2*channels) decode = limits;
        var samples = new int[channels];
        for (int c = 0; c < channels; c++)
        {
            double from = decode[2*c], to = decode[2*c+1], at = from == to ? 0 : (paper[c]-from)/(to-from);
            samples[c] = (int)Math.Round(Math.Clamp(at,0,1)*max);
            cut |= mask == null && Math.Abs(from+(to-from)*samples[c]/max-paper[c]) > .02*Math.Max(1,Math.Abs(limits[2*c+1]-limits[2*c]));
        }
        return samples;
    }
}
