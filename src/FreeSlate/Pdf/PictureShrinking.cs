using FreeSlate.Html;

namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    // So many bytes have to go before a picture loses anything but pixels for them.
    const int Worth = 4096;
    static readonly string[] Storage = ["Length","Filter","DecodeParms","F","FFilter","FDecodeParms","DL","SMaskInData"];

    /// <summary>A picture that takes less room: with no more pixels than the place needs at which it is shown, and compressed anew.</summary>
    /// <param name="inches">The largest size at which it is shown.</param>
    /// <param name="masks">The masks that have been made smaller for other pictures.</param>
    /// <param name="saved">How many bytes less it takes, with its mask.</param>
    /// <returns>Null if it stays as it is.</returns>
    internal Dict? Smaller(PdfFile.PlannedObjects objects,Dict image,Dict resources,(double Across,double Down) inches,PdfShrinkOptions options,
        Dictionary<Dict,(Reference? Mask,long Saved)> masks,out long saved)
    {
        saved = 0;
        pixels = imageSamples = 0;
        bool stencil = file.Resolve(image.Get("ImageMask")) is true;
        // 8.9.5.4 and 8.9.6.4. Other versions of a picture belong to it, and a color that is transparent must stay exactly what it is.
        if (!file.DataAvailable(image) || image.ExplicitCryptFilter != null || image.ContainsKey("Alternates") || image.ContainsKey("OPI") ||
            file.Num(image.Get("SMaskInData")) != 0 || !stencil && file.Resolve(image.Get("Mask")) is object?[]) return null;
        try
        {
            string key = file.Dictionary(image.Get("SMask")) != null ? "SMask" : "Mask";
            var mask = stencil ? null : file.Dictionary(image.Get(key));
            // 11.6.5.2. Colors that are mixed with the ground need the same pixels as their mask.
            if (mask is { Stream:null } || mask != null && (!file.DataAvailable(mask) || mask.ExplicitCryptFilter != null || mask.ContainsKey("Matte"))) return null;
            var result = Smaller(image,ImageSpace(image,resources),inches,options,mask != null && key == "SMask" ? Weights(mask,image) : null,false);
            if (result != null) saved = image.Stream!.Length-result.Stream!.Length;
            if (mask != null)
            {
                if (!masks.TryGetValue(mask,out var other))
                {
                    if (Smaller(mask,ImageSpace(mask,resources) ?? "DeviceGray",inches,options,null,true) is { } less) other = (objects.Add(less),mask.Stream!.Length-less.Stream!.Length);
                    masks[mask] = other;
                    saved += other.Saved;
                }
                if (other.Mask is { } small)
                {
                    if (result == null)
                    {
                        // The colors stay as they are stored.
                        result = ObjectPlan.Copy(image);
                        result.Stream = image.Stream;
                    }
                    result[key] = small;
                }
            }
            return result;
        }
        // What cannot be read stays what it is.
        catch (NotSupportedException) { return null; }
        catch (InvalidDataException) { return null; }
    }

    // How much of each pixel is seen, one byte for each, if the mask has the pixels of the picture.
    byte[]? Weights(Dict mask,Dict image)
    {
        int width = (int)file.Num(mask.Get("Width")), height = (int)file.Num(mask.Get("Height"));
        if (width != (int)file.Num(image.Get("Width")) || height != (int)file.Num(image.Get("Height"))) return null;
        var data = DecodeSamples(mask,ImageSpace(mask,new()) ?? "DeviceGray",width,height);
        if (data.Channels != 1 || data.Stored != 1) return null;
        var opacity = Eight(data,width,height);
        if (file.Numbers(mask.Get("Decode")) is [var from,var to] && from > to)
            for (int i = 0; i < opacity.Length; i++) opacity[i] = (byte)(255-opacity[i]);
        return opacity;
    }

    // One byte for each sample.
    static byte[] Eight(PixelData data,int width,int height)
    {
        int row = width*data.Channels, max = (1 << data.Bits)-1;
        var result = new byte[checked(row*height)];
        for (int y = 0; y < height; y++)
        {
            if (data.Bits == 8) data.Bytes.AsSpan(y*data.Stride,row).CopyTo(result.AsSpan(y*row));
            else
                for (int x = 0; x < row; x++) result[y*row+x] = (byte)((PdfFile.Sample(data.Bytes,y*data.Stride,x,data.Bits)*255L+max/2)/max);
        }
        return result;
    }

    static (int Width,int Height) Fitting(int width,int height,(double Across,double Down) inches,double resolution,double tolerance)
    {
        if (inches.Across <= 0 || inches.Down <= 0 || width <= tolerance*resolution*inches.Across && height <= tolerance*resolution*inches.Down) return (width,height);
        static int Fit(int pixels,double wanted) => Math.Min(pixels,Math.Max(Math.Min(pixels,8),(int)Math.Ceiling(Math.Min(wanted,1e6)-1e-6)));
        return (Fit(width,resolution*inches.Across),Fit(height,resolution*inches.Down));
    }

    /// <param name="weights">How much of each pixel is seen.</param>
    /// <param name="mask">Whether it is the mask of another picture, which must not lose anything but pixels.</param>
    Dict? Smaller(Dict image,object? space,(double,double) inches,PdfShrinkOptions options,byte[]? weights,bool mask)
    {
        int width = (int)file.Num(image.Get("Width")), height = (int)file.Num(image.Get("Height"));
        Validate(width,height);
        string codec = Codec(image);
        bool lossy = codec is "DCTDecode" or "DCT" or "JPXDecode";
        var data = DecodeSamples(image,space,width,height);
        if (data.Stored != data.Channels || data.KeyMiss != null || data.ChromaMiss != null) return null;
        var result = ObjectPlan.Copy(image,Storage);
        // The same rule as for drawing it.
        if (codec == "JPXDecode" && !data.Stencil && (file.Version != "2.0" || file.Resolve(image.Get("ColorSpace")) == null)) result.Remove("Decode");
        bool plain = data.Bits == 1 && data.Channels == 1;
        var (across,down) = plain ? Fitting(width,height,inches,options.LineResolution,options.Tolerance) : Fitting(width,height,inches,options.Resolution,options.Tolerance);
        bool fewer = across != width || down != height;
        long old = image.Stream!.Length;
        var bytes = data.Bytes.AsSpan(0,data.Stride*height).ToArray();
        if (plain)
        {
            if (fewer) bytes = Lines(bytes,data.Stride,width,height,across,down);
            Lossless(bytes,across,1,1,[new("JBIG2Decode",Jbig2:new(across))],[new("CCITTFaxDecode",Fax:new(across,-1))],[new("CCITTFaxDecode",Fax:new(across,-1,BlackIs1:true))]);
        }
        else
        {
            space = data.Space;
            string family = SpaceName(space);
            int channels = data.Channels, bits = data.Bits;
            bool indexed = family is "Indexed" or "I";
            if (fewer)
            {
                if (indexed)
                {
                    (bytes,space) = Unindexed(data,width,height,file.Numbers(image.Get("Decode")));
                    (channels,family) = (Components(space),SpaceName(space));
                    result.Remove("Decode");
                }
                else bytes = Eight(data,width,height);
                bytes = Middle(bytes,width,height,channels,across,down,weights);
                (bits,indexed) = (8,false);
            }
            Lossless(bytes,across,channels,bits);
            // 7.4.8. A picture that hardly gets smaller without a loss is a photo, or a scan with all its noise. Nobody sees there what
            // is gone, unlike with the edges of letters and lines.
            bool natural = lossy || result.Stream!.Length > .25*across*down*channels*bits/8;
            if (options.Quality is int quality && !mask && !indexed && natural && family is "DeviceGray" or "CalGray" or "DeviceRGB" or "CalRGB" or "DeviceCMYK" or "ICCBased" && channels is 1 or 3 or 4)
            {
                var photo = Dct.Small(fewer || bits == 8 ? bytes : Eight(data,width,height),across,down,channels,quality,TraceToken);
                // What it loses has to be worth it. An icon stays as clear as it is.
                long exact = result.Stream!.Length;
                if (lossy ? photo.Length < exact && (fewer || photo.Length < .7*old && old-photo.Length >= Worth) : photo.Length < .6*exact && exact-photo.Length >= Worth)
                {
                    result.Stream = photo;
                    result.Remove("DecodeParms");
                    result["Filter"] = "DCTDecode";
                    bits = 8;
                }
            }
            result["ColorSpace"] = Written(space);
            result["BitsPerComponent"] = (double)bits;
        }
        (result["Type"],result["Subtype"],result["Width"],result["Height"]) = ("XObject","Image",(double)across,(double)down);
        return result.Stream!.Length < (fewer ? .9 : .95)*old ? result : null;

        void Lossless(byte[] samples,int columns,int colors,int depth,params PdfLosslessFilter[][] others)
        {
            List<PdfLosslessFilter[]> ways = [..others,[new("FlateDecode")]];
            if (depth >= 8) ways.Add([new("FlateDecode",15,colors,depth,columns)]);
            byte[]? best = null;
            PdfLosslessFilter[] chosen = [];
            foreach (var way in ways)
            {
                byte[] stored;
                // The one for faxes has a limit for the length of its lines.
                try { stored = FilterWriter.Encode(samples,way,TraceToken); }
                catch (Exception ex) when (ex is ArgumentException or NotSupportedException && way[0].Name != "FlateDecode") { continue; }
                if (best == null || stored.Length < best.Length) (best,chosen) = (stored,way);
            }
            result.Stream = best;
            result.Remove("DecodeParms");
            FilterWriter.Describe(result,chosen);
        }
    }

    // 8.6.6.3. The colors that the numbers stand for.
    (byte[] Bytes,object? Space) Unindexed(PixelData data,int width,int height,double[] decode)
    {
        var list = (object?[])file.Resolve(data.Space)!;
        if (list.Length < 4) throw new InvalidDataException("Invalid Indexed color space.");
        var space = Written(file.Resolve(list[1]));
        int channels = Components(space), high = (int)Math.Clamp(file.Num(list[2]),0,255), max = (1 << data.Bits)-1;
        var table = file.Resolve(list[3]) switch { byte[] text => text, Dict { Stream:not null } stream => file.Decode(stream), _ => [] };
        var result = new byte[checked(width*height*channels)];
        for (int y = 0,at = 0; y < height; y++)
            for (int x = 0; x < width; x++)
            {
                int sample = PdfFile.Sample(data.Bytes,y*data.Stride,x,data.Bits);
                int index = decode.Length == 2 ? (int)Math.Floor(decode[0]+(decode[1]-decode[0])*sample/max+.5) : sample;
                index = Math.Clamp(index,0,high)*channels;
                for (int c = 0; c < channels; c++,index++) result[at++] = index < table.Length ? table[index] : (byte)0;
            }
        return (result,space);
    }

    // Which part of the old pixels a new one stands for.
    static (int First,double[] Shares)[] Shares(int old,int made)
    {
        var result = new (int,double[])[made];
        for (int i = 0; i < made; i++)
        {
            double from = (double)i*old/made, to = (double)(i+1)*old/made;
            int first = Math.Min((int)from,old-1), last = Math.Clamp((int)Math.Ceiling(to-1e-9)-1,first,old-1);
            var shares = new double[last-first+1];
            for (int k = first; k <= last; k++) shares[k-first] = Math.Max(1e-9,Math.Min(to,k+1)-Math.Max(from,k));
            result[i] = (first,shares);
        }
        return result;
    }

    // Each new pixel is the middle of those it stands for. What is hardly seen of them hardly counts.
    byte[] Middle(byte[] source,int width,int height,int channels,int across,int down,byte[]? weights)
    {
        var columns = Shares(width,across);
        var rows = Shares(height,down);
        var result = new byte[checked(across*down*channels)];
        Parallel.For(0,down,new ParallelOptions { CancellationToken = TraceToken },j =>
        {
            var sums = new double[across*(channels+1)];
            var (top,parts) = rows[j];
            for (int k = 0; k < parts.Length; k++)
            {
                int line = (top+k)*width;
                for (int i = 0; i < across; i++)
                {
                    var (left,shares) = columns[i];
                    for (int n = 0; n < shares.Length; n++)
                    {
                        int at = line+left+n;
                        double share = shares[n]*parts[k]*(weights == null ? 1 : weights[at]+.01);
                        for (int c = 0; c < channels; c++) sums[i*(channels+1)+c] += share*source[at*channels+c];
                        sums[i*(channels+1)+channels] += share;
                    }
                }
            }
            for (int i = 0; i < across; i++)
                for (int c = 0; c < channels; c++)
                    result[(j*across+i)*channels+c] = (byte)Math.Clamp(Math.Round(sums[i*(channels+1)+c]/sums[i*(channels+1)+channels]),0,255);
        });
        return result;
    }

    // Black and white stays black and white: the new pixel is what most of the old ones are.
    byte[] Lines(byte[] source,int stride,int width,int height,int across,int down)
    {
        var columns = Shares(width,across);
        var rows = Shares(height,down);
        int size = (across+7)/8;
        var result = new byte[checked(size*down)];
        Parallel.For(0,down,new ParallelOptions { CancellationToken = TraceToken },j =>
        {
            var (top,parts) = rows[j];
            for (int i = 0; i < across; i++)
            {
                var (left,shares) = columns[i];
                double set = 0, all = 0;
                for (int k = 0; k < parts.Length; k++)
                    for (int n = 0; n < shares.Length; n++)
                    {
                        double share = shares[n]*parts[k];
                        all += share;
                        if ((source[(top+k)*stride+(left+n)/8] >> 7-(left+n)%8 & 1) != 0) set += share;
                    }
                if (set*2 > all) result[j*size+i/8] |= (byte)(128 >> i%8);
            }
        });
        return result;
    }
}
