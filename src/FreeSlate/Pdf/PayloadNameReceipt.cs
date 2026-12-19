using System.Security.Cryptography;

namespace FreeSlate;

/// <summary>In-process evidence that a specific PDF was written with a fresh
/// independent key. No source name, key or payload is retained. A receipt
/// cannot be loaded from an untrusted PDF or a caller-supplied digest.</summary>
public sealed class PdfPayloadNameReceipt
{
    readonly byte[] digest;
    internal PdfPayloadNameReceipt(ReadOnlySpan<byte> original) => digest=SHA256.HashData(original);
    internal bool Matches(ReadOnlySpan<byte> original) => digest.AsSpan().SequenceEqual(SHA256.HashData(original));
}

public sealed partial class PdfDocument
{
    /// <summary>Create a new unencrypted PDF 2.0 wrapper using only a random
    /// public alias. Declare the real original basename even on buffered or
    /// renamed inputs. Use Nameless only if no source name ever existed.
    /// The complete payload, including earlier revisions, is preserved.
    /// The receipt covers the wrapper bytes, not the inner document's secrecy.</summary>
    public static PdfPayloadNameReceipt WriteIndependentPayloadWrapper(Stream destination,Stream encryptedPdf,
        PdfPayloadSourceName origin,string? handlerVersion=null,CancellationToken cancellationToken=default)
    {
        ArgumentNullException.ThrowIfNull(origin);
        PdfPayloadNameReceipt? receipt=null;
        WritePayloadCore(destination,encryptedPdf,origin,null,handlerVersion,cancellationToken,
            bytes=>receipt=new PdfPayloadNameReceipt(bytes.Span));
        return receipt!;
    }

    /// <summary>Compare the complete opened input against a receipt kept by
    /// the originating application. Any change, including an incremental
    /// revision, invalidates the association. Requires extraction rights.</summary>
    public bool MatchesPayloadNameReceipt(PdfPayloadNameReceipt receipt)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        ArgumentNullException.ThrowIfNull(receipt);
        CheckExtraction();
        return receipt.Matches(file.Original.Span);
    }
}
