using FreeSlate.Html;
using FreeSlate.Rendering;

namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    readonly Dictionary<(Dict Image, uint Tint, object? Space, string Intent, Dict? Colors, BlackPointMode BlackPoint, BlendingSpace? Blend, BlendAncestors Ancestors, bool AlphaOnly, bool Printing, bool Over, Dict? BG, Dict? UCR),
        (VectorImage Color, VectorImage? Mask)> pictures = [];
    long pixels, imageSamples;

    string Codec(Dict image) => ImageCodec(file, image);
    static string ImageCodec(PdfFile file, Dict image)
    {
        var filters = file.FilterNames(image);
        return file.Name(filters is object?[] a ? a.LastOrDefault() : filters);
    }

    Dict? ImageParameters(Dict image) => file.LastOptions(image);

    object? ImageSpace(Dict image, Dict resources)
    {
        if (file.Resolve(image.Get("ImageMask")) is true) return "DeviceGray";
        var cs = file.Resolve(image.Get("ColorSpace"));
        // A device name is never a resource alias (8.9.7, correction 19).
        // The default colour space mapping still applies in the colour pipeline.
        if (cs is "G" or "RGB" or "CMYK" or "DeviceGray" or "DeviceRGB" or "DeviceCMYK") return cs;
        return cs is string name ? Resource(resources, "ColorSpace", name) ?? name : cs;
    }

    Dict Inline(Lexer lex, Dict resources) => Inline(lex,resources,out _);
    Dict Inline(Lexer lex, Dict resources, out bool missingSeparator)
    {
        var d = new Dict();
        while (!lex.Take("ID"u8))
        {
            if (lex.Read(false) is not string key) throw lex.Error("Inline image key expected");
            var canonical = key switch
            {
                "W" => "Width", "H" => "Height", "BPC" => "BitsPerComponent", "CS" => "ColorSpace",
                "L" => "Length",
                "F" => "Filter", "DP" => "DecodeParms", "D" => "Decode", "I" => "Interpolate", "IM" => "ImageMask", _ => key
            };
            var value = lex.Read(false);
            // Only Table 93 (1.7) / Table 91 (2.0) inline keys have meaning here.
            // In particular, do not apply XObject-only masks or external streams.
            if (canonical is not ("Width" or "Height" or "BitsPerComponent" or "ColorSpace" or "Filter" or
                "DecodeParms" or "Decode" or "Interpolate" or "ImageMask" or "Intent" or "Length")) continue;
            if (canonical == "Length" && file.Version != "2.0") continue;
            // The shorter spelling wins in either order (PDF 2.0 correction 3).
            if (key != canonical) d[canonical] = value;
            else d.TryAdd(canonical, value);
        }
        int width = (int)file.Num(d.Get("Width")), height = (int)file.Num(d.Get("Height"));
        int bits = (int)file.Num(d.Get("BitsPerComponent"), 1);
        int channels = Components(ImageSpace(d, resources));
        var first = file.Name(d.Get("Filter") is object?[] a ? a.FirstOrDefault() : d.Get("Filter"));
        int length = d.ContainsKey("Filter") ? (int)file.Num(d.Get("Length"), -1)
            : checked((int)((((long)width * bits * channels + 7) / 8) * height));
        Func<byte[], int, int>? measure = null;
        if (first is "LZW" or "LZWDecode")
        {
            var args = file.Resolve(d.Get("DecodeParms"));
            var p = file.Dictionary(args is object?[] items ? items.FirstOrDefault() : args);
            int early = file.Num(p?.Get("EarlyChange"), 1) == 0 ? 0 : 1;
            measure = (data, start) => PdfFile.InlineLzwLength(data.AsSpan(start), early);
        }
        else if (first is ("CCF" or "CCITTFaxDecode") && height is > 0 and <= 100000)
        {
            var args = file.Resolve(d.Get("DecodeParms"));
            var p = file.Dictionary(args is object?[] items ? items.FirstOrDefault() : args) ?? new();
            var parameters = FaxParameters.Read(file, p);
            measure = (data, start) => Fax.InlineLength(data, start, height, parameters);
        }
        // The delimiter exemption in corrected PDF 2.0 8.9.7 (#20)
        // depends on the final filter. The first still frames the payload.
        var last = Codec(d);
        static bool TextFilter(string name) => name is "AHx" or "ASCIIHexDecode" or "A85" or "ASCII85Decode";
        bool ascii = TextFilter(last) || file.Version != "2.0" &&
            file.Array(d.Get("Filter")).Any(entry => TextFilter(file.Name(entry)));
        missingSeparator = !ascii && !Lexer.Space(lex.Peek);
        d.Stream = lex.Bytes(length, inline: true, first, measure: measure, asciiSeparator:ascii);
        return d;
    }

    void Image(State s, Dict d, Dict resources)
    {
        if (Trace != null)
        {
            TraceImage(s, d, resources);
            return;
        }
        if (!file.DataAvailable(d))
        {
            file.Warnings.Add("External PDF stream data is unavailable.");
            return;
        }
        var cs = ImageSpace(d, resources);
        if (file.Validating && cs != null) CheckColorSpace(cs);
        bool stencil = file.Resolve(d.Get("ImageMask")) is true;
        if (stencil && checkInk!=null && s.Pattern==null) CheckPlatePaint(s.FillSpace,s.FillSource?.Values);
        var imageIntent = stencil ? s.Intent : RenderingIntent(file.Name(d.Get("Intent"), s.Intent));
        bool unmarked = (!stencil || s.Pattern == null) && UnmarkedChannel(s,stencil ? s.FillSpace : cs,stencil);
        if (unmarked) s = s with { FillOverprint = false };
        uint tint = !stencil ? 0 : s.Pattern != null ? 0xffffffff : Printing ?
            PrintColor(s, s.FillSpace, s.FillSource?.Values, s.Fill, s.FillOverprint, s.NonzeroOverprint, s.FillInk) : s.Fill;
        bool inside = Codec(d) == "JPXDecode" && file.Num(d.Get("SMaskInData")) > 0;
        var soft = inside ? null : file.Dictionary(d.Get("SMask"));
        // A shared image can be converted into a subtractive group before
        // final device output. Its cached native samples then depend on BG/UCR.
        bool separate = Printing || blending?.Native == NativeCmyk;
        var key = (d, tint, cs, imageIntent, colorResources, s.BlackPoint, blending, ancestors,
            alphaOnly, Printing, Printing && s.FillOverprint, separate ? s.BlackGeneration : null, separate ? s.UndercolorRemoval : null);
        if (!pictures.TryGetValue(key, out var image) || groupDepth > 0 && !processImages.ContainsKey(image.Color.Bytes))
        {
            bool dct = Codec(d) is "DCTDecode" or "DCT";
            bool jpeg = checkInk==null && !Printing && groupDepth == 0 && blending == null && ProofProfile == null && dct && !stencil && !d.ContainsKey("SMask") && !d.ContainsKey("Mask") && !d.ContainsKey("Decode")
                && ImageParameters(d)?.Get("ColorTransform") == null && SpaceName(cs) is "DeviceRGB" or "DeviceGray" or "RGB" or "G";
            int width = (int)file.Num(d.Get("Width")), height = (int)file.Num(d.Get("Height"));
            CheckImageDimensions(width, height);
            byte[] data;
            bool interpolate = file.Resolve(d.Get("Interpolate")) is true;
            VectorImage? layer = null;
            var previous = (intent, blackPoint);
            try
            {
                (intent, blackPoint) = (imageIntent, s.BlackPoint);
                if (jpeg)
                {
                    int count = DeviceChannels(SpaceName(cs));
                    jpeg = PaintSpace(count) == null && OutputProfile(count) == null && !Dct.RequiresSampleDecoding(file.DecodeImage(d));
                }
                if (checkInk==null && !Printing && groupDepth == 0 && blending == null && ProofProfile == null && TryStreamImage(d, cs, soft, width, height, interpolate) is { } png)
                    data = png;
                else
                {
                    Validate(width, height);
                    if (jpeg) data = WrittenPicture.Unturned(file.DecodeImage(d));
                    else data = ConvertImage();
                }

                byte[] ConvertImage()
                {
                    OpacityPlane? opacity = null;
                    if (!inside && (soft ?? (stencil ? null : file.Dictionary(d.Get("Mask")))) is { } mask)
                    {
                        int mw = (int)file.Num(mask.Get("Width")), mh = (int)file.Num(mask.Get("Height"));
                        Validate(mw, mh);
                        var samples = DecodeSamples(mask, ImageSpace(mask, resources) ?? "DeviceGray", mw, mh);
                        if (samples.Channels != 1) throw new InvalidDataException("Expected a single-channel PDF mask.");
                        var decode = file.Numbers(mask.Get("Decode"));
                        double low = decode.Length == 2 ? decode[0] : 0, high = decode.Length == 2 ? decode[1] : 1;
                        if (soft == null) (low, high) = (1 - low, 1 - high);
                        double[] matte = soft == null ? [] : file.Numbers(mask.Get("Matte"));
                        bool sameSize = mw == width && mh == height;
                        if (matte.Length != 0 && !sameSize)
                        {
                            file.Warnings.Add("Ignored Matte on a differently sized PDF soft mask");
                            matte = [];
                        }
                        opacity = new(samples, low, high, matte);
                        // 8.9.6, 11.6.5. Both images occupy the unit square. Keep
                        // distinct grids and sampling modes intact at any zoom.
                        bool smooth = file.Resolve(mask.Get("Interpolate")) is true;
                        if (!sameSize || smooth != interpolate) layer = opacity.Layer(this, mw, mh, smooth);
                    }
                    var extra = blending?.Native == null ? null : new byte[width*height];
                    var rgba = Raster(d,cs,width,height,tint,opacity,layer == null,Printing ? s : null,extra,s);
                    byte[] encoded = Metafiles.Png.Encode(width,height,rgba);
                    PreservePixels(encoded,width,height,rgba,extra);
                    return encoded;
                }
            }
            catch (NotSupportedException ex) when (!Printing && dct && !jpeg)
            {
                file.Warnings.Add(ex.Message + " (JPEG passed to backend without PDF color conversion or masks)");
                data = WrittenPicture.Unturned(file.DecodeImage(d));
                jpeg = true;
                layer = null;
            }
            catch (NotSupportedException ex) when (!Printing) { file.Warnings.Add(ex.Message); return; }
            finally { (intent, blackPoint) = previous; }
            pictures[key] = image = (new(Matrix.Identity, data, jpeg, interpolate, 1), layer);
        }
        var transform = s.Ctm.Then(new Matrix(1, 0, 0, -1, 0, 1));
        if (stencil && s.Pattern != null)
        {
            var target = new List<VectorMark>();
            var state = s with { Output = target, Stroke = s.Fill, StrokePattern = null,
                Mask = null, MaskTransfer = null, Transfer = null, Blend = "normal" };
            Pattern(state, s.Pattern, new(Rect(0, 0, 1, 1), s.Ctm), resources, s.PatternBase);
            Emit(s, new VectorGroup(target, Mask: [image.Color with { Transform = transform }]) { MaskIsShape = true }, container: true);
            return;
        }
        // 11.6.4.3. An image supplies at most one mask input. Both explicit
        // masks (including colour keys) and soft masks override the graphics state.
        bool softOpacity = soft != null || inside;
        if (softOpacity || !stencil && file.Resolve(d.Get("Mask")) is Dict or object?[]) s = s with { Mask = null, MaskTransfer = null, SelectedMask = false };
        var color = image.Color with
        {
            Transform = transform, Opacity = s.FillAlpha,
            SoftMaskInPixels = image.Mask == null && softOpacity,
            RetainedPlates = RetainedPlates(blending?.Native,stencil ? s.FillSpace : cs,s.FillOverprint,
                stencil && s.NonzeroOverprint ? s.FillSource?.Values : null)
        };
        EmitComposite(s, image.Mask == null ? color :
            new VectorGroup([color], Mask: [image.Mask with { Transform = transform }]) { MaskIsShape = soft == null }, stencil ? s.FillSpace : cs, softOpacity, unmarked);
    }

    static void CheckImageDimensions(int width, int height)
    {
        if (width <= 0 || height <= 0)
            throw new InvalidDataException("PDF image dimensions must be positive.");
        long area = (long)width * height;
        if (width > 100000 || height > 100000 || area > 40_000_000)
            throw new InvalidDataException("PDF image dimensions exceed the single image size limit.");
    }

    void Validate(int width, int height)
    {
        CheckImageDimensions(width, height);
        if ((pixels += (long)width * height) > 100_000_000)
            throw new InvalidDataException("PDF cumulative image pixel budget exceeded.");
    }

    readonly record struct PixelData(byte[] Bytes, object? Space, int Bits, int Channels, int Stored, int Stride,
        int EmbeddedAlpha, bool Stencil, int[]? NativeDepths, System.Collections.BitArray? KeyMiss, System.Collections.BitArray? ChromaMiss);

    // Sample opacity directly, bypassing DeviceGray remapping and retaining
    // up to 16 bits of precision until the parent image is unblended.
    sealed record OpacityPlane(PixelData Data, double Low, double High, double[] Matte)
    {
        public double At(int x, int y)
        {
            int sample = PdfFile.Sample(Data.Bytes, y * Data.Stride, x * Data.Stored, Data.Bits);
            return Math.Clamp(Low + (High - Low) * sample / ((1 << Data.Bits) - 1), 0, 1);
        }

        public VectorImage Layer(Interpreter owner, int width, int height, bool interpolate)
        {
            var rgba = new byte[width * height * 4];
            Array.Fill(rgba, (byte)255);
            int at = 3;
            for (int y = 0; y < height; y++)
                for (int x = 0; x < width; x++, at += 4)
                    rgba[at] = (byte)Math.Round(At(x, y) * 255);
            var encoded = Metafiles.Png.Encode(width,height,rgba);
            owner.PreservePixels(encoded,width,height,rgba,null);
            return new(Matrix.Identity,encoded,false,interpolate,1);
        }
    }

    PixelData DecodeSamples(Dict d, object? space, int w, int h)
    {
        var bytes = file.DecodeImage(d);
        bool stencil = file.Resolve(d.Get("ImageMask")) is true;
        int bits = (int)file.Num(d.Get("BitsPerComponent"), stencil ? 1 : 8);
        int embeddedAlpha = 0;
        int[]? native = null;
        System.Collections.BitArray? keyMiss = null, chromaMiss = null;
        bool alphaChannel = false;
        var codec = Codec(d);
        if (codec is "DCTDecode" or "DCT")
        {
            int transform = (int)file.Num(ImageParameters(d)?.Get("ColorTransform"), -1);
            bytes = Dct.Decode(bytes, w, h, transform, out int decoded, out bits, declaredBits: bits);
            if (decoded != Components(space)) throw new NotSupportedException("JPEG color space mismatch");
        }
        else if (codec == "JBIG2Decode")
        {
            var globals = file.Dictionary(ImageParameters(d)?.Get("JBIG2Globals"));
            bytes = Jbig2.Decode(bytes, globals == null ? [] : file.Decode(globals), w, h);
            bits = 1;
            space ??= "DeviceGray";
        }
        else if (codec == "JPXDecode")
        {
            var jpx = Jpx.Decode(bytes, w, h, SpaceName(space) is "I" or "Indexed",
                space == null, file.Num(d.Get("SMaskInData")) != 0, file.Version == "2.0", file.Num(d.Get("SMaskInData")) == 2,
                stencil ? null : file.Numbers(d.Get("Mask")));
            keyMiss = jpx.KeyMiss;
            chromaMiss = jpx.ChromaMiss;
            bytes = jpx.Pixels;
            bits = jpx.Bits;
            native = jpx.Depths;
            var embeddedProfile = jpx.Profile;
            int decoded = jpx.Channels;
            embeddedAlpha = (int)file.Num(d.Get("SMaskInData"));
            if (embeddedAlpha is < 0 or > 2) throw new InvalidDataException("Invalid SMaskInData.");
            alphaChannel = jpx.HasOpacity(space == null ? 0 : Components(space), embeddedAlpha != 0);
            if (embeddedAlpha != 0 && !alphaChannel)
                throw new InvalidDataException("JPXDecode missing opacity channel for SMaskInData.");
            int count = decoded - (alphaChannel ? 1 : 0);
            if (file.Validating) file.CheckJpxSamples(d,jpx,count);
            if (space == null && embeddedProfile != null)
                space = new object[] { "ICCBased", new Dict { Stream = embeddedProfile, ["N"] = (double)count } };
            space ??= count switch { 1 => "DeviceGray", 3 => "DeviceRGB", 4 => "DeviceCMYK",
                _ => throw new NotSupportedException("JPX component layout") };
            if (count != Components(space)) throw new NotSupportedException("JPX color space mismatch");
        }
        if (file.Validating && codec is "JBIG2Decode" or "JPXDecode" or "DCTDecode" or "DCT")
            file.CheckedImageSamples(d);
        int channels = stencil ? 1 : Components(space);
        if (bits is not (1 or 2 or 4 or 8 or 16) || channels is < 1 or > PdfFile.MaxColorComponents) throw new InvalidDataException("Image sample format.");
        int stored = channels + (alphaChannel ? 1 : 0);
        // A wide DeviceN image can fit the pixel budget and still overflow
        // packed bit offsets. Bound the total sample work before indexing.
        long samples = (long)w * h * stored;
        if (samples > 256_000_000 || (imageSamples += samples) > 512_000_000)
            throw new NotSupportedException("PDF image sample limit.");
        int stride = checked((int)(((long)w * stored * bits + 7) / 8));
        if ((long)stride * h > bytes.Length) throw new InvalidDataException("Short PDF image.");
        return new(bytes, space, bits, channels, stored, stride, embeddedAlpha, stencil, native, keyMiss, chromaMiss);
    }

    byte[] Raster(Dict d, object? cs, int w, int h, uint tint, OpacityPlane? opacity, bool applyAlpha, State? deviceState = null,
        byte[]? extra = null, State? paint = null)
    {
        var (bytes, space, bits, channels, stored, stride, embeddedAlpha, stencil, native, keyMiss, chromaMiss) = DecodeSamples(d, cs, w, h);
        var name = SpaceName(space);
        int max = (1 << bits) - 1;
        bool ignoreDecode = Codec(d) == "JPXDecode" && !stencil &&
            (file.Version != "2.0" || file.Resolve(d.Get("ColorSpace")) == null);
        double[] decode = ignoreDecode ? [] : file.Numbers(d.Get("Decode"));
        double[] mask = !stencil && opacity == null && embeddedAlpha == 0 ? file.Numbers(d.Get("Mask")) : [];
        var parameters = file.Dictionary(file.Array(space).ElementAtOrDefault(1));
        double[]? matte = opacity?.Matte is { Length: > 0 } background ? background : null;
        object? baseSpace = file.MatteSpace(space);
        int matteChannels = matte == null ? 0 : Components(baseSpace);
        if (matte != null && matte.Length != matteChannels)
        {
            file.Warnings.Add("Ignored Matte with incorrect PDF image component count");
            matte = null;
        }
        var limits = file.ImageRanges(space,channels,max);
        if (decode.Length != channels * 2) decode = limits;
        var rgba = new byte[4 * w * h];
        var components = new double[channels];
        uint[]? palette = null;
        double[][]? paletteSamples = null;
        double[]? paletteLimits = null, unblended = null;
        if (!alphaOnly && name is "I" or "Indexed")
        {
            // Decode maps the stored sample into the index range. Even a
            // one-bit source can choose two widely separated palette entries.
            int high = (int)Math.Clamp(file.Num(file.Array(space).ElementAtOrDefault(2)), 0, 255);
            if (matte == null)
                palette = Enumerable.Range(0, high+1).Select(i => Color(space,[i])).ToArray();
            else
            {
                var indexed = file.Array(space);
                if (indexed.Length != 4) throw new InvalidDataException("Invalid image palette.");
                paletteLimits = file.ImageRanges(baseSpace,matteChannels);
                if ((imageSamples += (long)w * h * matteChannels) > 512_000_000)
                    throw new NotSupportedException("PDF image matte sample limit.");
                unblended = new double[matteChannels];
                paletteSamples = Enumerable.Range(0,high+1).Select(i => PaletteSample(indexed,i)
                    ?? throw new InvalidDataException("Missing image palette entry.")).ToArray();
            }
            limits = [0, high];
        }
        IccProfile? profile = null;
        // Decode in the original sample range before applying a resource default.
        bool remap = !stencil;
        if (!alphaOnly && remap && DeviceChannels(name) != 0)
        {
            if (PaintSpace(channels) is { } mapped)
            {
                space = mapped;
                name = SpaceName(space);
                parameters = file.Dictionary(file.Array(space).ElementAtOrDefault(1));
            }
            else profile = OutputProfile(channels);
            remap = false;
        }
        double[]? ranges = name == "ICCBased" ? file.Numbers(parameters?.Get("Range")) : null;
        bool fallback = !alphaOnly && name == "ICCBased" && (profile = Profile(parameters)) == null;
        uint coverageInk = !alphaOnly || stencil ? tint : InvisibleShade(space) ? 0u : 0xff000000u;
        if (fallback) space = IccAlternate(parameters,channels);
        // Pictures show the same colors again and again, and converting one can take a while. The key are the samples behind a one.
        bool plain = !stencil && !alphaOnly && matte == null && palette == null && embeddedAlpha != 2 && deviceState == null && extra == null && checkInk == null && channels*bits <= 32;
        var (keys,colors) = plain ? (new ulong[4096],new uint[4096]) : ([],[]);
        int at = 0;
        for (int y = 0; y < h; y++)
            for (int x = 0; x < w; x++)
            {
                bool masked = mask.Length == 2 * channels && (keyMiss == null || !keyMiss[y*w+x]);
                int sourceAlpha = embeddedAlpha == 0 ? max : PdfFile.Sample(bytes, y * stride, x * stored + channels, bits);
                int alpha = (sourceAlpha * 255 + max/2) / max;
                double coverage = opacity != null && (applyAlpha || matte != null) ? opacity.At(x, y) : 1;
                if (applyAlpha && opacity != null) alpha = (int)Math.Round(coverage * 255);
                ulong sampled = 1;
                for (int c = 0; c < channels; c++)
                {
                    int sample = PdfFile.Sample(bytes, y * stride, x * stored + c, bits);
                    sampled = sampled << bits | (uint)sample;
                    if (masked && keyMiss == null)
                    {
                        double key = native != null && native[c] != bits ?
                            Math.Round(sample * (double)((1L << native[c])-1) / max) : sample;
                        masked = mask.Length == 2 * channels && key >= mask[c*2] && key <= mask[c*2+1];
                    }
                    // JPX premultiplication is in the codestream. Keep the
                    // ratio precise before Decode and nonlinear colour mapping.
                    double normalized = embeddedAlpha == 2 && sourceAlpha > 0 ?
                        Math.Min(1,sample/(double)sourceAlpha) : sample/(double)max;
                    double value = decode[c*2] + (decode[c*2+1] - decode[c*2]) * normalized;
                    // 11.6.5: undo the matte in the source space, before tint
                    // functions, ICC transforms and subtractive conversion.
                    if (matte != null && paletteSamples == null && coverage is > 0 and < 1)
                        value = matte[c] + (value - matte[c]) / coverage;
                    components[c] = Math.Min(limits[c*2+1], Math.Max(limits[c*2], value));
                }
                if (chromaMiss!=null && !chromaMiss[y*w+x] && opacity==null) masked=true;
                uint color;
                int slot = (int)(sampled*0x9e3779b97f4a7c15 >> 52);
                if (plain && keys[slot] == sampled) color = colors[slot];
                else if (alphaOnly) color = coverageInk;
                else if (paletteSamples != null)
                {
                    // Undo preblending after lookup. Pixels sharing a palette
                    // entry can have different alpha and different originals.
                    var entry = paletteSamples[(int)Math.Floor(components[0]+.5)];
                    for (int c = 0; c < entry.Length; c++)
                    {
                        double source = coverage is > 0 and < 1 ?
                            matte![c] + (entry[c]-matte[c])/coverage : entry[c];
                        unblended![c] = Math.Min(paletteLimits![2*c+1], Math.Max(paletteLimits[2*c],source));
                    }
                    if (checkInk!=null && !masked && alpha>0) CheckPlatePaint(baseSpace,unblended);
                    color = Color(baseSpace,unblended!);
                    if (deviceState != null)
                        color = PrintColor(deviceState,baseSpace,unblended!,color,deviceState.FillOverprint);
                }
                else
                {
                    if (fallback) ClipSamples(space,components);
                    if (checkInk!=null && !masked && alpha>0 && !stencil) CheckPlatePaint(space,components);
                    color = stencil ? tint : palette != null
                        ? palette[(int)Math.Floor(components[0]+.5)]
                        : profile != null && ProofProfile == null ? ToBlend(profile.ToRgb(components,ranges))
                        : ProofProfile != null && !fallback ? Color(cs ?? space,components) : Color(space,components,remap: remap);
                    if (deviceState != null && !stencil)
                        color = PrintColor(deviceState,space,components,color,deviceState.FillOverprint);
                    if (plain) (keys[slot],colors[slot]) = (sampled,color);
                }
                if (extra != null && blending?.Native is { } target && paint != null)
                {
                    var value = stencil ? ProcessPaint(paint,false,tint).Color :
                        paletteSamples != null ? ProcessSample(target,baseSpace,unblended!,color,paint) :
                        ProcessSample(target,space,components,color,paint,remap);
                    uint packed = Packed(value);
                    extra[at/4] = (byte)(packed>>24);
                    color = (color & 0xff000000) | (packed & 0xffffff);
                }
                rgba[at++] = (byte)(color >> 16);
                rgba[at++] = (byte)(color >> 8);
                rgba[at++] = (byte)color;
                rgba[at++] = masked || stencil && components[0] >= 0.5 ? (byte)0 : (byte)((color >> 24) * alpha / 255);
            }
        return rgba;
    }
}
