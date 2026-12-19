using System.Buffers.Binary;
using System.Text;
using System.Xml;
using System.Xml.Schema;
using FreeSlate.Pdf;

namespace FreeSlate
{
    /// <summary>Metadata for a locally supplied profile, including signatures
    /// with trailing spaces. Mismatch keys refer to the profile reference.</summary>
    public sealed record PdfOutputProfileComparison(string ColorSpace,string DeviceClass,
        IReadOnlyList<string> Mismatches)
    {
        public bool Matches => Mismatches.Count==0;
    }

    public sealed partial class PdfDocument
    {
        Dict IntentAt(int page,int index)
        {
            ObjectDisposedException.ThrowIf(disposed,this);
            CheckExtraction();
            var owner=Page(page).Page;
            var intents=file.Array(file.Resolve(owner.Get("OutputIntents")) ?? file.Catalog.Get("OutputIntents"));
            if ((uint)index>=intents.Length) throw new ArgumentOutOfRangeException(nameof(index));
            return file.Dictionary(intents[index]) is { Stream:null } entry ? entry :
                throw new InvalidDataException("Expected an output intent dictionary.");
        }

        /// <summary>Compare caller-supplied bytes to the declared reference.
        /// This comparison can also be used for N-component profiles for
        /// which no local colour transform is available.</summary>
        public PdfOutputProfileComparison CompareOutputProfile(int page,int index,ReadOnlySpan<byte> profile)
        {
            var entry=IntentAt(page,index);
            if (file.Dictionary(entry.Get("DestOutputProfileRef")) is not { Stream:null } reference)
                throw new InvalidOperationException("The selected intent has no profile reference.");
            if (profile.Length is <132 or >64*1024*1024 || !profile[36..40].SequenceEqual("acsp"u8) ||
                BinaryPrimitives.ReadUInt32BigEndian(profile)!=profile.Length)
                throw new InvalidDataException("Expected the complete uncompressed ICC profile.");
            var issues=new List<string>();
            file.CheckProfileReference(reference,profile,(key,_)=>issues.Add(key));
            return new(Encoding.Latin1.GetString(profile[16..20]),Encoding.Latin1.GetString(profile[12..16]),
                issues.AsReadOnly());
        }

        /// <summary>Use an explicitly supplied local ICC profile for a
        /// reference in this open document. Pass null to detach it.
        /// A direct destination profile remains authoritative.</summary>
        public void BindOutputIntentProfile(int page,int index,PdfColorProfile? profile)
        {
            var entry=IntentAt(page,index);
            if (profile!=null)
            {
                if (file.Resolve(entry.Get("DestOutputProfile"))!=null)
                    throw new InvalidOperationException("A direct destination profile is already present.");
                if (!CompareOutputProfile(page,index,profile.Encoding).Matches)
                    throw new InvalidDataException("The supplied ICC profile disagrees with the reference.");
            }
            file.BindOutputProfile(entry,profile);
        }

        /// <summary>Return the colourants failing a supplied, locally
        /// compiled CxF schema or the per-ink spectral checks. The
        /// validator never processes schema locations in the input XML.</summary>
        public IReadOnlyList<string> CheckOutputSpectra(int page,int index,XmlSchemaSet schemas,
            CancellationToken cancellation=default)
        {
            ArgumentNullException.ThrowIfNull(schemas);
            if (!schemas.IsCompiled || schemas.Count==0)
                throw new ArgumentException("Supply a compiled set of local schemas.",nameof(schemas));
            var entry=IntentAt(page,index);
            if (file.Resolve(entry.Get("SpectralData")) is not { } raw) return [];
            if (raw is not Dict { Stream:null } spectra) throw new InvalidDataException("Expected spectral data.");
            var checkedStreams=new Dictionary<Dict,bool>();
            var failures=new List<string>();
            int remaining=1_000_000;
            long bytes=64L<<20;
            foreach (var (ink,reference) in spectra)
            {
                cancellation.ThrowIfCancellationRequested();
                if (--remaining<0) throw new InvalidDataException("Spectral colourant limit.");
                if (file.Dictionary(reference) is not { Stream:not null } d || file.Resolve(d.Get("F"))!=null)
                {
                    failures.Add(ink);
                    continue;
                }
                if (!checkedStreams.TryGetValue(d,out bool valid))
                {
                    var data=file.Decode(d);
                    if ((bytes-=data.Length)<0) throw new InvalidDataException("Spectral XML size limit.");
                    using var input=new MemoryStream(data,writable:false);
                    var settings=new XmlReaderSettings
                    {
                        DtdProcessing=DtdProcessing.Prohibit,XmlResolver=null,MaxCharactersInDocument=8_000_000,
                        Schemas=schemas,ValidationType=ValidationType.Schema,
                        ValidationFlags=XmlSchemaValidationFlags.ReportValidationWarnings |
                            XmlSchemaValidationFlags.ProcessIdentityConstraints
                    };
                    valid=true;
                    settings.ValidationEventHandler+=(_,_)=>valid=false;
                    try
                    {
                        using var reader=XmlReader.Create(input,settings);
                        while (reader.Read())
                        {
                            cancellation.ThrowIfCancellationRequested();
                            if (--remaining<0 || reader.Depth>128) throw new InvalidDataException("Spectral XML limit.");
                        }
                    }
                    catch (Exception e) when (e is XmlException or XmlSchemaException) { valid=false; }
                    checkedStreams.Add(d,valid);
                }
                if (!valid || file.SpotSpectrum(d,ink,cancellation)==null) failures.Add(ink);
            }
            return failures.AsReadOnly();
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        readonly Dictionary<Dict,byte[]> suppliedProfiles=[];
        long suppliedBytes;

        internal void BindOutputProfile(Dict entry,PdfColorProfile? profile)
        {
            long length=suppliedBytes-(suppliedProfiles.GetValueOrDefault(entry)?.Length??0);
            if (profile==null) suppliedProfiles.Remove(entry);
            else
            {
                length+=profile.Encoding.Length;
                if (length>128L<<20) throw new InvalidDataException("Local output profile budget exceeded.");
                suppliedProfiles[entry]=profile.Encoding.ToArray();
            }
            suppliedBytes=length;
        }

        // ICC.1 v2 textDescriptionType stores a terminated invariant
        // string and can include a second Unicode rendition. ICC.1 v4
        // multiLocalizedUnicodeType stores tag-relative string offsets.
        static bool ProfileDescription(ReadOnlySpan<byte> profile,string expected)
        {
            static uint Word(ReadOnlySpan<byte> data,int at)=>BinaryPrimitives.ReadUInt32BigEndian(data[at..]);
            uint count=Word(profile,128);
            if (count>4096 || count>(profile.Length-132)/12) return false;
            for (int i=0;i<count;i++)
            {
                var tag=profile[(132+12*i)..];
                if (!tag.StartsWith("desc"u8)) continue;
                uint at=Word(tag,4),length=Word(tag,8);
                if (at<132+count*12 || at>profile.Length || length<12 || length>profile.Length-at) return false;
                var data=profile.Slice((int)at,(int)length);
                uint n=Word(data,8);
                if (data.StartsWith("desc"u8))
                {
                    if (n>length-12) return false;
                    var value=data.Slice(12,(int)n);
                    if (n!=0 && value[^1]==0 && !value[..^1].ContainsAnyInRange((byte)128,byte.MaxValue) &&
                        Encoding.ASCII.GetString(value[..^1])==expected) return true;
                    var local=data[(12+(int)n)..];
                    if (local.Length<8) return false;
                    uint chars=Word(local,4);
                    if (chars==0 || chars>(local.Length-8)/2) return false;
                    var body=local.Slice(8,(int)chars*2);
                    if (body[^2]!=0 || body[^1]!=0) return false;
                    body=body[..^2];
                    if (body.StartsWith((ReadOnlySpan<byte>)[254,255])) body=body[2..];
                    return Encoding.BigEndianUnicode.GetBytes(expected).AsSpan().SequenceEqual(body);
                }
                if (!data.StartsWith("mluc"u8) || length<16 || n>65536) return false;
                uint stride=Word(data,12);
                if (stride<12 || n>(length-16)/stride) return false;
                byte[] encoded=Encoding.BigEndianUnicode.GetBytes(expected);
                long budget=64L<<20;
                bool matched=false;
                for (uint j=0;j<n;j++)
                {
                    var record=data[(16+(int)(j*stride))..];
                    uint size=Word(record,4),offset=Word(record,8);
                    if ((size&1)!=0 || offset<16+n*stride || offset>length || size>length-offset) return false;
                    if (matched || size!=encoded.Length) continue;
                    if ((budget-=size)<0) throw new InvalidDataException("ICC description comparison limit.");
                    matched=data.Slice((int)offset,(int)size).SequenceEqual(encoded);
                }
                return matched;
            }
            return false;
        }
    }
}
