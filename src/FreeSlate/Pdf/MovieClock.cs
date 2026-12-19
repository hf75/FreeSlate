using System.Buffers.Binary;
using System.Text;

namespace FreeSlate.Pdf;

// Extract the clock needed by PDF 13.2.4 and 13.4 from a self-contained
// QuickTime or ISO base media file. There is deliberately no resolver.
// Unknown media structures are left for an explicitly selected host codec.
sealed partial class PdfMovieClock(byte[] data)
{
    readonly record struct Atom(string Type,int At,int End);
    int left=100000;
    const int Frames=2_000_000;
    static InvalidDataException Bad() => new("Malformed movie timing or data reference.");

    ReadOnlySpan<byte> Field(Atom box,int offset,int size)
    {
        if (offset<0 || size<0 || box.End-box.At-size<offset) throw Bad();
        return data.AsSpan(box.At+offset,size);
    }
    uint U32(Atom box,int at) => BinaryPrimitives.ReadUInt32BigEndian(Field(box,at,4));
    ulong U64(Atom box,int at) => BinaryPrimitives.ReadUInt64BigEndian(Field(box,at,8));
    int Count(Atom box,int at,int max)
    {
        uint n=U32(box,at);
        return n<=max ? (int)n : throw Bad();
    }
    string Name(Atom box,int at) => Encoding.Latin1.GetString(Field(box,at,4));
    int Version(Atom box) => Field(box,0,1)[0] switch
    {
        0=>0,1=>1,_=>throw new NotSupportedException("Movie atom version.")
    };

    List<Atom> Parts(Atom parent,int skip=0)
    {
        List<Atom> result=[];
        for (int p=parent.At+skip;p<parent.End;)
        {
            if (--left<0) throw new InvalidDataException("Movie atom limit.");
            int start=p-parent.At;
            ulong size=U32(parent,start);
            string type=Name(parent,start+4);
            int header=8;
            if (size==1) { size=U64(parent,start+8); header=16; }
            else if (size==0) size=(uint)(parent.End-p);
            if (size<(uint)header || size>(uint)(parent.End-p)) throw Bad();
            result.Add(new(type,p+header,p+(int)size));
            p+=(int)size;
        }
        return result;
    }

    static Atom Find(List<Atom> items,string name)
    {
        var found=items.Find(a=>a.Type==name);
        return found.At>0 ? found : throw Bad();
    }

    (uint Scale,double? Duration) Clock(Atom header)
    {
        bool large=Version(header)>0;
        uint time=U32(header,large?20:12);
        if (time==0) throw Bad();
        ulong duration=large?U64(header,24):U32(header,16);
        return (time,duration==(large?ulong.MaxValue:uint.MaxValue) ? null : duration/(double)time);
    }

    int CheckData(Atom info)
    {
        var box=Find(Parts(info),"dref");
        var refs=Parts(box,8);
        if (refs.Count==0 || refs.Count!=U32(box,4)) throw Bad();
        foreach (var r in refs)
            if ((U32(r,0)&1)==0 || r.Type is not ("url " or "alis"))
                throw new NotSupportedException("External movie data is inactive.");
        return refs.Count;
    }

    // Decode timestamps in track units. Composition offsets can be negative
    // (ctts version 1) and reorder frames within a GOP.
    long[] Starts(List<Atom> sampleTable,bool sorted=true)
    {
        var stts=Find(sampleTable,"stts");
        int runs=Count(stts,4,Frames);
        int n=0;
        for (int i=0;i<runs;i++) n+=Count(stts,8+i*8,Frames-n);
        long[] ts=new long[n];
        long position=0;
        int k=0;
        for (int i=0;i<runs;i++)
        {
            int run=(int)U32(stts,8+i*8);
            uint delta=U32(stts,12+i*8);
            for (int j=0;j<run;j++) { ts[k++]=position; position+=delta; }
        }
        var ctts=sampleTable.Find(a=>a.Type=="ctts");
        if (ctts.At==0) return ts;
        bool signed=Version(ctts)>0;
        runs=Count(ctts,4,Frames);
        k=0;
        for (int i=0;i<runs;i++)
        {
            int run=Count(ctts,8+i*8,n-k);
            uint raw=U32(ctts,12+i*8);
            long offset=signed?unchecked((int)raw):(long)raw;
            for (int j=0;j<run;j++) ts[k++]+=offset;
        }
        if (k!=n) throw Bad();
        if (sorted) Array.Sort(ts);
        return ts;
    }

    IReadOnlyList<double>? Edit(long[] ts,Atom edits,uint ticks,uint scale,double? duration)
    {
        if (ts.Length==0) return null;
        if (edits.At==0)
            return Array.AsReadOnly(ts.Where(t=>t>=0 && !(t/(double)ticks>=duration))
                .Select(t=>t/(double)ticks).Prepend(0).Distinct().ToArray());
        var elst=Parts(edits).Find(a=>a.Type=="elst");
        if (elst.At==0) return Edit(ts,default,ticks,scale,duration);
        int count=Count(elst,4,10000);
        bool large=Version(elst)>0;
        double start=0;
        List<double> frames=[0];
        for (int i=0;i<count;i++)
        {
            int p=8+i*(large?20:12);
            double length=(large?U64(elst,p):U32(elst,p))/(double)scale;
            long time=large?unchecked((long)U64(elst,p+8)):unchecked((int)U32(elst,p+4));
            if (time< -1) throw Bad();
            if (time!=-1)
            {
                double rate=unchecked((int)U32(elst,p+(large?16:8)))/65536d;
                if (rate<0) return null;
                if (start>frames[^1] && !(start>=duration)) frames.Add(start);
                if (rate>0)
                {
                    int j=Array.BinarySearch(ts,time);
                    if (j<0) j=~j;
                    for (;j<ts.Length;j++)
                    {
                        if (ts[j]<time) throw Bad();
                        double local=(ts[j]-time)/(ticks*rate);
                        if (local>=length || start+local>=duration) break;
                        if (--frameWork<0) throw new InvalidDataException("Movie edit limit.");
                        if (start+local>frames[^1]) frames.Add(start+local);
                    }
                }
            }
            start+=length;
        }
        return frames.AsReadOnly();
    }

    int frameWork=Frames;
    IReadOnlyDictionary<string,double>? Chapters(List<Atom> movie)
    {
        var user=movie.Find(a=>a.Type=="udta");
        if (user.At==0) return null;
        var list=Parts(user).Find(a=>a.Type=="chpl");
        if (list.At==0) return null;
        int p=Version(list)==0?4:8;
        int n=Field(list,p++,1)[0];
        var result=new Dictionary<string,double>(StringComparer.Ordinal);
        for (int i=0;i<n;i++)
        {
            double at=U64(list,p)/10_000_000d;
            p+=8;
            int k=Field(list,p++,1)[0];
            result.TryAdd(Encoding.UTF8.GetString(Field(list,p,k)),at);
            p+=k;
        }
        return result.AsReadOnly();
    }

    internal PdfMediaPayload Read()
    {
        var outer=Parts(new("",0,data.Length));
        var movie=Parts(Find(outer,"moov"));
        if (movie.Exists(a=>a.Type is "rmra" or "pssh") || !outer.Exists(a=>a.Type=="mdat"))
            throw new NotSupportedException("Movie needs external data or a key system.");
        var (scale,duration)=Clock(Find(movie,"mvhd"));
        if (duration==0 && outer.Exists(a=>a.Type=="moof")) duration=null;
        bool video=false,audio=false;
        IReadOnlyList<double>? frames=null;
        foreach (var track in movie.Where(a=>a.Type=="trak"))
        {
            var fields=Parts(track);
            var media=Parts(Find(fields,"mdia"));
            var info=Parts(Find(media,"minf"));
            CheckData(Find(info,"dinf"));
            string kind=Name(Find(media,"hdlr"),8);
            if (kind=="soun") audio=true;
            if (kind!="vide") continue;
            video=true;
            var header=fields.Find(a=>a.Type=="tkhd");
            if (frames!=null || header.At!=0 && (U32(header,0)&1)==0) continue;
            uint ticks=Clock(Find(media,"mdhd")).Scale;
            long[] ts=Starts(Parts(Find(info,"stbl")));
            frames=Edit(ts,fields.Find(a=>a.Type=="edts"),ticks,scale,duration);
        }
        if (!video && !audio) throw new NotSupportedException("No video or audio track.");
        var timing=new PdfMediaTiming(duration,TimeScale:scale,FrameStarts:frames,Markers:Chapters(movie));
        timing.Validate();
        return new(video?"video/mp4":"audio/mp4",data,timing);
    }
}
