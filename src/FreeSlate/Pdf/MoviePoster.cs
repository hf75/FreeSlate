using System.Buffers.Binary;

namespace FreeSlate.Pdf;

// ISO 32000, 13.4 leaves movie encodings open. Read only a bounded static
// picture in a local QuickTime / ISO BMFF movie. No player is started.
sealed partial class PdfMovieClock
{
    internal readonly record struct Picture(ReadOnlyMemory<byte> Bytes,string Codec,int Track,int Sample,
        double Time,int Width=0,int Height=0,int Depth=0)
    {
        internal bool Native => Supports(Codec);
        internal static bool Supports(string codec) => codec is "jpeg" or "png " or "mjp2" or "raw " or "RGBA" or "ARGB" or "BGRA" or "ABGR";
    }

    internal Picture Poster(bool otherCodecs)
    {
        var outer = Parts(new("",0,data.Length));
        var movie = Parts(Find(outer,"moov"));
        if (movie.Exists(a=>a.Type is "rmra" or "pssh")) return default;
        var user = movie.Find(a=>a.Type=="udta");
        var metadata = user.At==0 ? movie : Parts(user);
        var meta = metadata.Find(a=>a.Type=="meta");
        if (meta.At!=0 && meta.End-meta.At>=4)
        {
            var list = Parts(meta,4).Find(a=>a.Type=="ilst");
            if (list.At!=0)
                foreach (var cover in Parts(list).Where(a=>a.Type=="covr"))
                    foreach (var image in Parts(cover))
                        if (image.Type=="data" && image.End-image.At>8 &&
                            (U32(image,0)&0xffffff) is 13 or 14)
                            return new(data.AsMemory(image.At+8,image.End-image.At-8),
                                (U32(image,0)&0xffffff)==13 ? "jpeg" : "png ",-1,-1,0);
        }

        // If no cover was stored, locate the QuickTime poster instant.
        // Independently encoded JPEG and PNG frames need no video decoder.
        var header = Find(movie,"mvhd");
        uint scale = Clock(header).Scale;
        int offset = Version(header)==0 ? 80 : 92;
        double instant = header.End-header.At>=offset+4 ? U32(header,offset)/(double)scale : 0;
        int trackIndex=-1;
        Picture pending=default;
        foreach (var track in movie.Where(a=>a.Type=="trak"))
        {
            trackIndex++;
            var fields = Parts(track);
            var trackHeader = fields.Find(a=>a.Type=="tkhd");
            if (trackHeader.At!=0 && (U32(trackHeader,0)&1)==0) continue;
            var media = Parts(Find(fields,"mdia"));
            if (Name(Find(media,"hdlr"),8)!="vide") continue;
            var info = Parts(Find(media,"minf"));
            int references=CheckData(Find(info,"dinf"));
            var table = Parts(Find(info,"stbl"));
            var description = Find(table,"stsd");
            var formats = Parts(description,8);
            if (U32(description,4)!=formats.Count) throw Bad();
            if (!otherCodecs && !formats.Exists(a=>Picture.Supports(a.Type))) continue;
            var ticks = Clock(Find(media,"mdhd")).Scale;
            double? target = TrackPoster(fields.Find(a=>a.Type=="edts"),instant,ticks,scale);
            if (!target.HasValue) continue;
            var starts = Starts(table,sorted:false);
            int sample = -1;
            for (int i=0;i<starts.Length;i++)
                if (starts[i]<=target && (sample<0 || starts[i]>starts[sample])) sample=i;
            if (sample<0) continue;
            var picture=SamplePicture(table,formats,outer,sample,starts.Length,trackIndex,instant,references);
            if (picture.Native) return picture;
            if (pending.Bytes.IsEmpty && otherCodecs) pending=picture;
        }
        return pending;
    }

    double? TrackPoster(Atom edits,double instant,uint ticks,uint scale)
    {
        if (edits.At==0) return instant*ticks;
        var list = Parts(edits).Find(a=>a.Type=="elst");
        if (list.At==0) return instant*ticks;
        bool large=Version(list)>0;
        int n=Count(list,4,10000);
        for (int i=0;i<n;i++)
        {
            int p=8+i*(large?20:12);
            double length=(large?U64(list,p):U32(list,p))/(double)scale;
            if (instant>=length) { instant-=length; continue; }
            long start=large?unchecked((long)U64(list,p+8)):unchecked((int)U32(list,p+4));
            if (start<0) return null;
            double rate=unchecked((int)U32(list,p+(large?16:8)))/65536d;
            return start+instant*rate*ticks;
        }
        return null;
    }

    Picture SamplePicture(List<Atom> table,List<Atom> formats,List<Atom> outer,int sample,int frames,
        int track,double instant,int references)
    {
        var sizes = Find(table,"stsz");
        if (U32(sizes,8)!=frames) throw Bad();
        int constant = Count(sizes,4,data.Length);
        int Size(int i) => constant==0 ? Count(sizes,12+4*i,data.Length) : constant;
        var offsets = table.Find(a=>a.Type is "stco" or "co64");
        if (offsets.At==0) throw Bad();
        int chunks = Count(offsets,4,Frames);
        var mapping = Find(table,"stsc");
        int runs = Count(mapping,4,chunks);
        int first = 0;
        for (int i=0;i<runs;i++)
        {
            int p=8+i*12;
            int start=Count(mapping,p,chunks), n=Count(mapping,p+4,Frames);
            int next=i+1==runs ? chunks+1 : Count(mapping,p+12,chunks);
            int format=Count(mapping,p+8,formats.Count);
            if (i==0 && start!=1 || next<=start || n==0 || format==0) throw Bad();
            long count=(long)(next-start)*n;
            if (count>frames-first) throw Bad();
            if (sample>=first+count) { first+=(int)count; continue; }
            var descriptor=formats[format-1];
            int U16(int position) => BinaryPrimitives.ReadUInt16BigEndian(Field(descriptor,position,2));
            int id=U16(6);
            if (id==0 || id>references) throw Bad();
            if (descriptor.Type=="encv") return default;
            int chunk=start-1+(sample-first)/n;
            ulong at=offsets.Type=="co64"?U64(offsets,8+8*chunk):U32(offsets,8+4*chunk);
            if (at>(uint)data.Length) throw Bad();
            for (int j=sample-(sample-first)%n;j<sample;j++) at+=(uint)Size(j);
            int bytes=Size(sample);
            if (!outer.Exists(a=>a.Type=="mdat" && at>=(uint)a.At && at+(uint)bytes<=(uint)a.End)) throw Bad();
            int width=0,height=0,depth=0;
            if (descriptor.End-descriptor.At>=78) (width,height,depth)=(U16(24),U16(26),U16(74));
            return new(data.AsMemory((int)at,bytes),descriptor.Type,track,sample,instant,width,height,depth);
        }
        throw Bad();
    }
}

sealed partial class Interpreter
{
    readonly Dictionary<(Dict Source,bool Host),Dict?> moviePosters = [];
    long posterBytes = 128L*1024*1024;
    long posterPixels = 16L*1024*1024;

    static byte[] RawPoster(PdfMovieClock.Picture image,out int stride)
    {
        bool rgb=image.Codec=="raw ";
        if (rgb ? image.Depth is not (16 or 24) : image.Depth!=32)
            throw new NotSupportedException("Unsupported raw movie depth.");
        int w=image.Width,h=image.Height,step=image.Depth/8,packed=step*w;
        var source=image.Bytes.Span;
        int row=source.Length/h;
        if (row*h!=source.Length || row!=packed && row!=((packed+1)&~1) && row!=((packed+3)&~3))
            throw new InvalidDataException("Raw movie row length.");
        stride=rgb ? 3 : 4;
        var output=new byte[stride*w*h];
        static byte Channel(int word) => (byte)(((word&31)*255+15)/31);
        for (int y=0;y<h;y++)
            for (int x=0;x<w;x++)
            {
                var value=source.Slice(y*row+x*step,step);
                var dest=output.AsSpan((y*w+x)*stride,stride);
                if (step==2)
                {
                    int word=BinaryPrimitives.ReadUInt16BigEndian(value);
                    dest[0]=Channel(word>>10);
                    dest[1]=Channel(word>>5);
                    dest[2]=Channel(word);
                }
                else if (step==3) value.CopyTo(dest);
                else for (int c=0;c<4;c++) dest[c]=value[image.Codec.IndexOf("RGBA"[c])];
            }
        return output;
    }

    Dict? MoviePoster(Dict? movie,int pageNumber,int annotationIndex)
    {
        if (file.Validating || file.Resolve(movie?.Get("F")) is not { } entry) return null;
        IEnumerable<Dict> Candidates()
        {
            if (file.SuppliedMedia.TryGetValue((pageNumber,annotationIndex,entry),out var supplied))
                yield return supplied;
            if (entry is not Dict { Stream:null } spec ||
                file.Dictionary(spec.Get("EF")) is not { Stream:null } embedded) yield break;
            foreach (string key in file.FileKeys(media: true))
                if (file.Dictionary(embedded.Get(key)) is { Stream:not null } item && !file.ExternalData(item))
                    yield return item;
        }
        foreach (var source in Candidates())
        {
            if (source.Stream==null) continue;
            var host=file.PosterDecoder;
            bool authorized=host!=null && host.Page==pageNumber && host.Annotation==annotationIndex && !host.Invoked;
            var key=(source,authorized);
            if (moviePosters.TryGetValue(key,out var previous)) return previous;
            if (moviePosters.Count>=512 || source.Stream.LongLength>posterBytes) return null;
            moviePosters[key]=null;
            try
            {
                file.CheckAssetGrant(source);
                byte[] bytes=file.Decode(source);
                if ((posterBytes-=bytes.Length)<0) return null;
                var picture=new PdfMovieClock(bytes).Poster(authorized);
                var encoded=picture.Bytes;
                if (encoded.Length is 0 or >16*1024*1024) return null;
                int w=picture.Width,h=picture.Height;
                bool Size() => w>0 && h>0 && (posterPixels-=(long)w*h)>=0;
                int stride;
                byte[] raw;
                if (!picture.Native)
                {
                    if (!authorized || host==null) return null;
                    // Verify the self-contained data references of every
                    // track before the host receives a private copy.
                    var payload=new PdfMovieClock(bytes.ToArray()).Read();
                    if (payload.ContentType!="video/mp4") return null;
                    host.Invoked=true;
                    var frame=host.Read(new(payload,picture.Codec,picture.Track,picture.Sample,picture.Time,w,h));
                    if (frame==null) return null;
                    (w,h)=(frame.Width,frame.Height);
                    if (!Size() || frame.Pixels.Length!=4*w*h) return null;
                    stride=4;
                    raw=frame.Pixels.ToArray();
                }
                else if (picture.Codec=="mjp2")
                {
                    if (!Size()) return null;
                    var jp=Jpx.Decode(encoded.ToArray(),w,h,useOpacity:true,modern:file.Version=="2.0");
                    if (jp.Bits!=8 || jp.Profile!=null || jp.Channels-(jp.Alpha?1:0) is not (1 or 3)) return null;
                    (raw,stride)=(jp.Pixels,jp.Channels);
                }
                else if (picture.Codec is "jpeg" or "png ")
                {
                    if (encoded.Length<24) return null;
                    bool png=encoded.Span.StartsWith(new byte[]{137,80,78,71,13,10,26,10});
                    if (png)
                    {
                        w=BinaryPrimitives.ReadInt32BigEndian(encoded.Span[16..]);
                        h=BinaryPrimitives.ReadInt32BigEndian(encoded.Span[20..]);
                    }
                    else if (Dct.Describe(encoded.Span) is { } info)
                        (w,h)=(info.Width,info.Height);
                    else return null;
                    if (!Size()) return null;
                    raw=png ? U3dReader.ReadPng(encoded.ToArray(),w,h,out stride)
                            : Dct.Decode(encoded.ToArray(),w,h,-1,out stride,out _);
                    if (!png && stride is not (1 or 3)) return null;
                }
                else
                {
                    if (!Size()) return null;
                    raw=RawPoster(picture,out stride);
                }
                if (stride is <1 or >4 || raw.Length!=w*h*stride) return null;
                Dict ImagePlane(byte[] values,int channels) => new()
                {
                    Stream=values,CryptProcessed=true,["Type"]="XObject",["Subtype"]="Image",
                    ["Width"]=(double)w,["Height"]=(double)h,["BitsPerComponent"]=8d,
                    ["ColorSpace"]=channels==1?"DeviceGray":"DeviceRGB"
                };
                if (stride is 1 or 3) return moviePosters[key]=ImagePlane(raw,stride);
                byte[] color=new byte[w*h*(stride-1)],alpha=new byte[w*h];
                for (int i=0;i<alpha.Length;i++)
                {
                    raw.AsSpan(i*stride,stride-1).CopyTo(color.AsSpan(i*(stride-1)));
                    alpha[i]=raw[i*stride+stride-1];
                }
                var poster=ImagePlane(color,stride-1);
                poster["SMask"]=ImagePlane(alpha,1);
                return moviePosters[key]=poster;
            }
            catch (Exception ex) when (ex is InvalidDataException or IOException or NotSupportedException or
                UnauthorizedAccessException or OverflowException or ArgumentException)
            {
                return null;
            }
        }
        return null;
    }
}
