using System.Security.Cryptography.X509Certificates;
using FreeSlate.Pdf;

namespace FreeSlate
{
    /// <summary>Bytes before FFilter decoding, supplied by the caller for one
    /// stream object in this revision. A path in the PDF is never opened.
    /// The external bytes do not inherit PDF encryption or signature trust.</summary>
    public sealed record PdfExternalStream(int ObjectNumber, int Generation, ReadOnlyMemory<byte> EncodedData)
    {
        internal Func<ReadOnlyMemory<byte>>? Acquire { get; init; }

        /// <summary>Bind a byte provider to one exact stream in this input. The PDF
        /// never supplies an argument to the callback. With a volatile file specification
        /// every new decoding asks for fresh bytes. No file or URL is opened implicitly.</summary>
        public static PdfExternalStream FromProvider(int objectNumber,int generation,
            Func<ReadOnlyMemory<byte>> acquire) => new(objectNumber,generation,default)
            { Acquire=acquire ?? throw new ArgumentNullException(nameof(acquire)) };
    }

    public sealed partial class PdfDocument
    {
        static Dictionary<Reference,ExternalInput> ExternalInputs(IEnumerable<PdfExternalStream> inputs)
        {
            ArgumentNullException.ThrowIfNull(inputs);
            var result = new Dictionary<Reference,ExternalInput>();
            int remaining = PdfFile.Limit;
            foreach (var item in inputs)
            {
                ArgumentNullException.ThrowIfNull(item);
                if (item.ObjectNumber <= 0 || item.Generation is < 0 or >= 65535)
                    throw new ArgumentException("Invalid PDF stream reference.",nameof(inputs));
                if (result.Count >= 4096 || (remaining -= item.EncodedData.Length) < 0)
                    throw new ArgumentException("External PDF stream input limit.",nameof(inputs));
                if (item.Acquire!=null && !item.EncodedData.IsEmpty)
                    throw new ArgumentException("Expected static data or a provider.",nameof(inputs));
                if (!result.TryAdd(new(item.ObjectNumber,item.Generation),new(item.EncodedData.ToArray(),item.Acquire)))
                    throw new ArgumentException("Duplicate external stream input.",nameof(inputs));
            }
            return result;
        }

        /// <summary>Supply encoded data without resolving a path or URI from the PDF.
        /// Each reference identifies a stream with F, not a file specification.
        /// The inputs cannot replace a local or embedded stream.</summary>
        public static PdfDocument OpenWithExternalStreams(Stream stream, IEnumerable<PdfExternalStream> inputs,
            string? password = null, X509Certificate2? recipient = null)
        {
            var file = ReadSource(stream,password,recipient,null,ExternalInputs(inputs));
            return new PdfDocument(file).PrepareSignedHistory(password,recipient);
        }

        /// <summary>Validate the current revision with explicit external stream bytes.
        /// Prior revisions have no access to the supplied data.</summary>
        public static PdfValidationReport ValidateWithExternalStreams(Stream stream, IEnumerable<PdfExternalStream> inputs,
            string? password = null, X509Certificate2? recipient = null, CancellationToken cancellationToken = default)
        {
            cancellationToken.ThrowIfCancellationRequested();
            return ValidateCore(stream,password,recipient,cancellationToken,external:ExternalInputs(inputs));
        }
    }
}

namespace FreeSlate.Pdf
{
    internal sealed record ExternalInput(byte[] Fixed,Func<ReadOnlyMemory<byte>>? Acquire);

    sealed partial class PdfFile
    {
        readonly Dictionary<Reference,ExternalInput>? external;
        internal Dictionary<Reference,ExternalInput>? ExternalInputs => external;
        readonly HashSet<Dict> decoding = [];

        // An EF entry contains the file, with its own local encryption and
        // stream filters. Only after extraction does FFilter apply.
        internal Dict? EmbeddedExternal(Dict owner, bool physical = false)
        {
            if (Dictionary(owner.Get("F")) is not { Stream:null } spec ||
                Dictionary(spec.Get("EF")) is not { Stream:null } ef) return null;
            foreach (string key in FileKeys(physical: physical))
                if (Resolve(spec.Get(key)) is byte[] && Dictionary(ef.Get(key)) is { Stream:not null } stream)
                    return stream;
            return null;
        }

        bool AcceptsExternal(Dict owner) => Resolve(owner.Get("F")) switch
        {
            byte[] => true,
            Dict { Stream:null } spec => Resolve(spec.Get("EF")) == null,
            _ => false
        };

        void CheckExternalInputs()
        {
            if (external == null) return;
            foreach (var target in external.Keys)
            {
                diagnostics?.Cancellation.ThrowIfCancellationRequested();
                if (Resolve(target) is Dict { Stream:not null } stream &&
                    AcceptsExternal(stream))
                    continue;
                const string message = "External data require a matching stream reference with an external file specification.";
                if (diagnostics == null) throw new ArgumentException(message);
                var number = diagnostics.ObjectNumber;
                diagnostics.ObjectNumber = target.Id;
                diagnostics.Add("7.3.8.2","ExternalStreamBinding",message,"Limitation");
                diagnostics.ObjectNumber = number;
            }
        }

        ExternalInput? SuppliedExternal(Dict stream, bool physical = false)
        {
            if (!physical && IgnorePlatformFileData && Dictionary(stream.Get("F")) is { Stream:null } spec &&
                Resolve(spec.Get("UF")) is not byte[] && Resolve(spec.Get("F")) is not byte[]) return null;
            if (external != null && stream.Number is int n && index.TryGetValue(n,out var entry) &&
                external.TryGetValue(new(n,entry.Generation),out var bytes) &&
                AcceptsExternal(stream)) return bytes;
            return null;
        }

        // A wrapper decoded through an embedded file cannot outlive an
        // underlying volatile source or a one-use private authorization.
        bool Reacquire(Dict stream)
        {
            for (int depth=0;depth<64;depth++)
            {
                if (stream.OpenPrivateEmbedded!=null) return true;
                if (Dictionary(stream.Get("F")) is not { Stream:null } spec) return false;
                if (Resolve(spec.Get("V")) is true) return true;
                if (EmbeddedExternal(stream) is not { } next) return false;
                stream = next;
            }
            return true;
        }

        internal bool ExternalData(Dict stream) => Resolve(stream.Get("F")) != null;
        internal bool DataAvailable(Dict stream, bool physical = false)
        {
            // An embedded file can in turn be a filtered stream backed by F.
            // Missing bytes at any depth are unavailable to every consumer.
            HashSet<Dict>? ancestry = null;
            while (ExternalData(stream))
            {
                if (EmbeddedExternal(stream, physical) is not { } next) return SuppliedExternal(stream, physical) != null;
                ancestry ??= [];
                if (ancestry.Count >= 64) throw new InvalidDataException("PDF stream dependency limit.");
                if (!ancestry.Add(stream))
                    throw FilterError("7.3.8.2", "StreamDependency", "Cyclic stream data dependency.");
                stream = next;
            }
            return true;
        }

        internal object? FilterNames(Dict stream) => Resolve(stream.Get(ExternalData(stream) ? "FFilter" : "Filter"));
        internal object? FilterOptions(Dict stream) => Resolve(stream.Get(ExternalData(stream) ? "FDecodeParms" : "DecodeParms"));

        internal Dict? LastOptions(Dict stream)
        {
            var options = FilterOptions(stream);
            return Dictionary(options is object?[] items ? items.LastOrDefault() : options);
        }

        byte[] DecodeSource(Dict stream, bool retainCodec, bool freshSource)
        {
            if (!ExternalData(stream)) return DecodeFilters(stream, retainCodec:retainCodec);
            if (EmbeddedExternal(stream) is { } embedded && DataAvailable(stream))
                return DecodeFilters(stream, DecodeCore(embedded,false,freshSource), retainCodec);
            if (SuppliedExternal(stream) is { } input)
            {
                if (input.Acquire is { } acquire)
                {
                    ReadOnlyMemory<byte> fresh = acquire();
                    Charge(fresh.Length);
                    return DecodeFilters(stream, fresh.ToArray(), retainCodec);
                }
                Charge(input.Fixed.Length);
                return DecodeFilters(stream, input.Fixed, retainCodec);
            }
            Warnings.Add("External PDF stream data is unavailable.");
            return [];
        }
    }
}
