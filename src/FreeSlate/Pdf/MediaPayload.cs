using System.Buffers.Binary;
using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>A local audio, video or image resource for an explicit playback
/// request. ContentType comes from a small set of recognised signatures, never
/// from the untrusted file name. A platform decoder must still verify the bytes.
/// Timing is unavailable when only the platform knows the duration.</summary>
public sealed record PdfMediaPayload(string ContentType, ReadOnlyMemory<byte> Bytes, PdfMediaTiming? Timing)
{
    internal static PdfMediaPayload Read(byte[] data,string requested)
    {
        ReadOnlySpan<byte> b=data;
        if (b.Length<4 || b.Length>128*1024*1024) throw new InvalidDataException("Media size limit.");
        bool Match(ReadOnlySpan<byte> signature,int offset=0) =>
            data.Length>=offset && data.AsSpan(offset).StartsWith(signature);
        string type;
        if ((Match("RIFF"u8) || Match("RIFX"u8)) && Match("WAVE"u8,8) ||
            Match("FORM"u8) && (Match("AIFF"u8,8) || Match("AIFC"u8,8)) || Match(".snd"u8))
        {
            var audio=PdfPcmAudio.Decode(b);
            var markers=Match("RIFF"u8)?CuePoints(b,audio):null;
            return new("audio/wav",audio.ToWave(),new(audio.Seconds,Markers:markers));
        }
        if (Match("ftyp"u8,4) || Match("moov"u8,4) || Match("wide"u8,4) || Match("mdat"u8,4))
            return new PdfMovieClock(data).Read();
        if (Match([137,80,78,71,13,10,26,10])) type="image/png";
        else if (Match([255,216,255])) type="image/jpeg";
        else if (Match("GIF87a"u8) || Match("GIF89a"u8)) type="image/gif";
        else if (Match("RIFF"u8) && Match("WEBP"u8,8)) type="image/webp";
        else if (Match("BM"u8)) type="image/bmp";
        else if (Match("fLaC"u8)) type="audio/flac";
        else if (Match("ID3"u8) || b[0]==255 && (b[1]&0xe6)==0xe2) type="audio/mpeg";
        else if (b[0]==255 && (b[1]&0xf6)==0xf0) type="audio/aac";
        else if (Match("OggS"u8)) type=Audio(requested) ? "audio/ogg":"video/ogg";
        else if (Match([26,69,223,163])) type=Audio(requested) ? "audio/webm":"video/webm";
        else throw new NotSupportedException("Unsupported local media signature.");
        return new(type,data,type.StartsWith("image/",StringComparison.Ordinal) ? new(null) : null);

        static bool Audio(string hint) => hint.StartsWith("audio/",StringComparison.OrdinalIgnoreCase) || hint=="Sound";
    }

    // Only the simple RIFF waveform is expressible on a single sample
    // timeline. Associate labels by cue identifier regardless of chunk order.
    static IReadOnlyDictionary<string,double>? CuePoints(ReadOnlySpan<byte> data,PdfPcmAudio audio)
    {
        static uint Word(ReadOnlySpan<byte> span) => BinaryPrimitives.ReadUInt32LittleEndian(span);
        int budget=100000;
        var samples=new Dictionary<uint,uint>();
        var labels=new Dictionary<uint,string>();
        int end=checked((int)Word(data[4..])+8);
        if (end>data.Length) throw new InvalidDataException("Short WAVE file.");
        for (int p=12;p<=end-8;)
        {
            var tag=data.Slice(p,4);
            uint size=Word(data[(p+4)..]);
            p+=8;
            if (size>end-p || --budget<0) throw new InvalidDataException("Invalid WAVE chunk.");
            var value=data.Slice(p,(int)size);
            p+=((int)size+1)&~1;
            if (tag.SequenceEqual("plst"u8)) return null;
            if (tag.SequenceEqual("cue "u8))
            {
                if (size<4) continue;
                uint count=Word(value);
                if (count>(size-4)/24 || count>budget) return null;
                budget-=(int)count;
                for (int j=0;j<count;j++)
                {
                    var cue=value.Slice(4+24*j,24);
                    if (cue[8..12].SequenceEqual("data"u8) && Word(cue[12..])==0 && Word(cue[16..])==0)
                        samples.TryAdd(Word(cue),Word(cue[20..]));
                }
            }
            if (!tag.SequenceEqual("LIST"u8) || !value.StartsWith("adtl"u8)) continue;
            for (int j=4;j<=value.Length-8;)
            {
                int n=checked((int)Word(value[(j+4)..]));
                if (n>value.Length-j-8 || --budget<0) return null;
                if (n is >4 and <=65540 && value.Slice(j,4).SequenceEqual("labl"u8))
                {
                    var text=value.Slice(j+12,n-4);
                    int zero=text.IndexOf((byte)0);
                    if (zero>=0) text=text[..zero];
                    string name;
                    try { name=new UTF8Encoding(false,true).GetString(text); }
                    catch (DecoderFallbackException) { name=Encoding.Latin1.GetString(text); }
                    labels.TryAdd(Word(value[(j+8)..]),name);
                }
                j+=8+((n+1)&~1);
            }
        }
        if (labels.Count==0) return null;
        var result=new Dictionary<string,double>(StringComparer.Ordinal);
        foreach (var (id,label) in labels)
            if (samples.TryGetValue(id,out uint offset) && offset<=audio.Frames)
                result.TryAdd(label,offset/audio.Rate);
        return result.AsReadOnly();
    }
}

public sealed partial class PdfDocument
{
    /// <summary>Decode a sound or copy a local media container into memory.
    /// No path, URL, script, playlist or external source is opened. Use
    /// OpenArtwork for 3D assets and MediaFormScene for PDF forms.</summary>
    public PdfMediaPayload ReadPlaybackSource(PdfMediaPlan plan)
    {
        CheckExtraction();
        if (!RequirementAssessment.CanPresent) throw new NotSupportedException("Document presentation restrictions.");
        if (plan.Identity==null || plan.Identity!=MediaOwner(plan.MediaIndex))
            throw new ArgumentException("Foreign media plan.",nameof(plan));
        if (plan.AssetIndex is not int id) throw new NotSupportedException("No embedded media.");
        int index=plan.MediaIndex;
        if (Media[index].Type is "Sound" or "SoundAction")
        {
            var audio=ReadAudio(index,id);
            return new("audio/wav",audio.ToWave(),new(audio.Seconds));
        }
        if (Media[index].Type=="3D") throw new NotSupportedException("Use a 3D view.");
        return PdfMediaPayload.Read(ReadMediaAsset(index,id),plan.ContentType);
    }
}
