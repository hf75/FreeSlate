using FreeSlate.Pdf;

namespace FreeSlate
{
    public sealed partial class PdfDocument
    {
        /// <summary>A picture of a page as a file. A JPEG picture stays the one that is stored, as long as nothing but itself says how it
        /// looks. Everything else becomes PNG, with what can be seen through it. What a clip path cuts off on the page is there.</summary>
        /// <param name="item">One of <see cref="PageItems"/>.</param>
        public PdfPicture Picture(PdfPictureItem item)
        {
            CheckExtraction();
            Known(item);
            using var part = file.Part();
            var page = Page(item.Page);
            var reader = ContentReader(page,default);
            reader.TracePage();
            var entry = Found(ReadItems(item.Page,page,reader,ReadLines(reader,page,default),default),item);
            var mark = (ContentTrace.ImageMark)entry.Mark!;
            var (data,photo) = Reader(page,default).Exported(mark.Image,entry.Run!.Resources,mark.Fills is { Pattern:null } paint ? paint.Color : 0xff000000);
            return new(data,photo ? "image/jpeg" : "image/png");
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class Interpreter
    {
        /// <summary>A picture as a file of its own.</summary>
        /// <param name="tint">The color of one that is only a shape.</param>
        internal (byte[] Data,bool Photo) Exported(Dict image,Dict resources,uint tint)
        {
            var (data,photo,_) = Exported(image,resources,tint,trim:false);
            return (data,photo);
        }

        /// <param name="trim">Whether an edge that is completely transparent stays away. Programs export shadows as pictures of a whole page.</param>
        /// <returns>The file, and the part of the picture that is left in it: its sides as shares of the width and the height.</returns>
        internal (byte[] Data,bool Photo,(double X,double Y,double R,double T) Part) Exported(Dict image,Dict resources,uint tint,bool trim)
        {
            pixels = imageSamples = 0;
            if (!file.DataAvailable(image)) throw new NotSupportedException("The data of this picture are in another file.");
            var space = ImageSpace(image,resources);
            int width = (int)file.Num(image.Get("Width")), height = (int)file.Num(image.Get("Height"));
            Validate(width,height);
            string codec = Codec(image);
            bool stencil = file.Resolve(image.Get("ImageMask")) is true, inside = codec == "JPXDecode" && file.Num(image.Get("SMaskInData")) > 0;
            var decode = file.Numbers(image.Get("Decode"));
            bool plain = !stencil && !inside && Masks(image).Mask == null && !image.ContainsKey("Mask");
            if (plain && codec is "DCTDecode" or "DCT" && decode.Where((v,i) => v != i%2).Count() == 0 && ImageParameters(image)?.Get("ColorTransform") == null)
            {
                var stored = file.DecodeImage(image);
                if (!Dct.RequiresSampleDecoding(stored) && Dct.Describe(stored) is { Count:1 or 3 } header && header.Count == Components(space))
                    if (SpaceName(space) is "DeviceGray" or "DeviceRGB" or "G" or "RGB") return (WrittenPicture.Unturned(stored),true,(0,0,1,1));
                    else if (SpaceName(space) == "ICCBased" && file.Dictionary(file.Array(space).ElementAtOrDefault(1)) is { Stream:not null } stream && file.Decode(stream) is { Length:>=128 } profile)
                        return (WrittenPicture.Profiled(WrittenPicture.Unturned(stored),profile),true,(0,0,1,1));
            }
            if (plain && SpaceName(space) is "DeviceGray" or "G" && file.Num(image.Get("BitsPerComponent"),8) == 1 && (decode.Length == 0 || decode is [0,1] or [1,0]))
            {
                var bits = DecodeSamples(image,space,width,height);
                if (bits is { Bits:1,Stored:1 })
                {
                    var rows = bits.Bytes.AsSpan(0,bits.Stride*height).ToArray();
                    if (decode is [1,0])
                        for (int i = 0; i < rows.Length; i++) rows[i] ^= 255;
                    return (Metafiles.Png.EncodeBits(width,height,rows),false,(0,0,1,1));
                }
            }
            var (wide,high,rgba) = Colored(image,resources,tint);
            var (left,top,right,bottom) = trim ? Seen(wide,high,rgba) : (0,0,wide,high);
            if (right <= left) return ([],false,default);
            if ((long)(right-left)*(bottom-top) > .9*wide*high) return (Metafiles.Png.Encode(wide,high,rgba),false,(0,0,1,1));
            var kept = new byte[(right-left)*(bottom-top)*4];
            for (int y = top; y < bottom; y++) rgba.AsSpan((y*wide+left)*4,(right-left)*4).CopyTo(kept.AsSpan((y-top)*(right-left)*4));
            return (Metafiles.Png.Encode(right-left,bottom-top,kept),false,((double)left/wide,(double)top/high,(double)right/wide,(double)bottom/high));
        }

        // The box around the pixels that are not completely transparent, and one pixel more on each side.
        static (int Left,int Top,int Right,int Bottom) Seen(int width,int height,byte[] rgba)
        {
            int left = width, right = 0, top = height, bottom = 0;
            for (int y = 0; y < height; y++)
            {
                var row = rgba.AsSpan(y*width*4,width*4);
                int from = 0, to = width;
                while (from < width && row[from*4+3] == 0) from++;
                if (from == width) continue;
                while (row[to*4-1] == 0) to--;
                (left,right,top,bottom) = (Math.Min(left,from),Math.Max(right,to),Math.Min(top,y),y+1);
            }
            return right <= left ? (0,0,0,0) : (Math.Max(0,left-1),Math.Max(0,top-1),Math.Min(width,right+1),Math.Min(height,bottom+1));
        }

        /// <summary>The pixels of a picture: red, green, blue and opacity.</summary>
        internal (int Width,int Height,byte[] Rgba) Colored(Dict image,Dict resources,uint tint)
        {
            pixels = imageSamples = 0;
            if (!file.DataAvailable(image)) throw new NotSupportedException("The data of this picture are in another file.");
            var space = ImageSpace(image,resources);
            int width = (int)file.Num(image.Get("Width")), height = (int)file.Num(image.Get("Height"));
            Validate(width,height);
            var (soft,mask) = Masks(image);
            if (mask == null) return (width,height,Raster(image,space,width,height,tint,null,true));

            // 11.6.5.2. Picture and mask can have pixels of different sizes.
            int w = (int)file.Num(mask.Get("Width")), h = (int)file.Num(mask.Get("Height"));
            Validate(w,h);
            var samples = DecodeSamples(mask,ImageSpace(mask,resources) ?? "DeviceGray",w,h);
            if (samples.Channels != 1) throw new InvalidDataException("Expected a single-channel PDF mask.");
            var range = file.Numbers(mask.Get("Decode"));
            var (low,high) = range.Length == 2 ? (range[0],range[1]) : (0,1);
            if (soft == null) (low,high) = (1-low,1-high);
            bool same = w == width && h == height;
            var opacity = new OpacityPlane(samples,low,high,soft != null && same ? file.Numbers(mask.Get("Matte")) : []);
            var colors = Raster(image,space,width,height,tint,opacity,same);
            if (same) return (width,height,colors);
            int wide = Math.Max(w,width), high2 = Math.Max(h,height);
            CheckImageDimensions(wide,high2);
            var result = new byte[wide*high2*4];
            for (int y = 0, at = 0; y < high2; y++)
            {
                int row = (int)((long)y*height/high2)*width, below = (int)((long)y*h/high2);
                for (int x = 0; x < wide; x++, at += 4)
                {
                    int from = (row+(int)((long)x*width/wide))*4;
                    (result[at],result[at+1],result[at+2]) = (colors[from],colors[from+1],colors[from+2]);
                    result[at+3] = (byte)Math.Round(opacity.At((int)((long)x*w/wide),below)*255);
                }
            }
            return (wide,high2,result);
        }

        // 8.9.6. A picture of its own that says what can be seen, soft or not.
        internal (Dict? Soft,Dict? Mask) Masks(Dict image)
        {
            if (Codec(image) == "JPXDecode" && file.Num(image.Get("SMaskInData")) > 0) return default;
            var soft = file.Dictionary(image.Get("SMask"));
            return (soft,soft ?? (file.Resolve(image.Get("ImageMask")) is true ? null : file.Dictionary(image.Get("Mask"))));
        }
    }

    sealed partial record WrittenPicture
    {
        /// <summary>ICC.1, B.4. A JPEG picture that says itself what its colors are.</summary>
        internal static byte[] Profiled(byte[] jpeg,byte[] profile)
        {
            const int most = 65519;
            int count = (profile.Length+most-1)/most;
            if (count > 255) return jpeg;
            var result = new MemoryStream(jpeg.Length+profile.Length+100);
            var segments = Segments(jpeg).ToArray();
            // Behind the first segments, which programs expect at the beginning. One it had before means nothing in a PDF file.
            int at = segments.TakeWhile(s => s.Marker is 0xe0 or 0xe1).Select(s => s.At+s.Length).LastOrDefault(2);
            result.Write(jpeg.AsSpan(0,at));
            for (int i = 0; i < count; i++)
            {
                var part = profile.AsSpan(i*most,Math.Min(most,profile.Length-i*most));
                int length = part.Length+16;
                result.Write([0xff,0xe2,(byte)(length >> 8),(byte)length]);
                result.Write("ICC_PROFILE\0"u8);
                result.Write([(byte)(i+1),(byte)count]);
                result.Write(part);
            }
            foreach (var (marker,start,length) in segments)
            {
                if (marker != 0xe2 || start-4 < at || length <= 14 || !jpeg.AsSpan(start,12).SequenceEqual("ICC_PROFILE\0"u8)) continue;
                result.Write(jpeg.AsSpan(at,start-4-at));
                at = start+length;
            }
            result.Write(jpeg.AsSpan(at));
            return result.ToArray();
        }
    }
}
