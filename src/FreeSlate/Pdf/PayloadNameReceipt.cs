using System.Security.Cryptography;

namespace FreeSlate;

/// <summary>Evidence that a specific PDF was written with a fresh independent
/// key. No source name, key or payload is retained. Only the writer or a
/// verified detached statement from a trusted issuer can supply a receipt.</summary>
public sealed class PdfPayloadNameReceipt
{
    readonly byte[] digest;
    readonly bool issuedHere;
    internal PdfPayloadNameReceipt(ReadOnlySpan<byte> original,bool issuedHere)
    {
        digest=SHA256.HashData(original);
        this.issuedHere=issuedHere;
    }
    internal bool Matches(ReadOnlySpan<byte> original) => digest.AsSpan().SequenceEqual(SHA256.HashData(original));

    // Domain separation keeps these statements distinct from PDF signatures
    // and approvals of other aspects of the document. No name or name hash is
    // exposed. The verifier derives the digest from the opened file itself.
    byte[] Statement() => [.."FreeSlate/PDF/independent-payload-names/v1\0"u8, ..digest];

    /// <summary>Sign a detached naming statement for use by a later process.
    /// Give the verifier the issuer's public key through a trusted channel.
    /// The caller owns the signing key. This does not sign or change the PDF.</summary>
    public byte[] Sign(ECDsa issuer)
    {
        ArgumentNullException.ThrowIfNull(issuer);
        if (!issuedHere) throw new InvalidOperationException("Only a newly issued wrapper can be attested.");
        return issuer.SignData(Statement(), HashAlgorithmName.SHA256, DSASignatureFormat.Rfc3279DerSequence);
    }

    internal bool Verify(ECDsa trustedIssuer,ReadOnlySpan<byte> signature) =>
        trustedIssuer.VerifyData(Statement(),signature,HashAlgorithmName.SHA256,DSASignatureFormat.Rfc3279DerSequence);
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
            bytes=>receipt=new PdfPayloadNameReceipt(bytes.Span,issuedHere:true));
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

    /// <summary>Restore a naming receipt only if the detached signature verifies
    /// for the entire opened input. Supply a trusted issuer independently of the
    /// wrapper and signature. Trust in that issuer and the accuracy of the
    /// original source declaration are external prerequisites. No PDF signature
    /// or certificate path is evaluated. The caller retains the key.</summary>
    public PdfPayloadNameReceipt? VerifyPayloadNameReceipt(ECDsa trustedIssuer,ReadOnlySpan<byte> signature)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        ArgumentNullException.ThrowIfNull(trustedIssuer);
        CheckExtraction();
        if (signature.Length is <8 or >512) return null;
        var receipt=new PdfPayloadNameReceipt(file.Original.Span,issuedHere:false);
        return receipt.Verify(trustedIssuer,signature) ? receipt : null;
    }
}
