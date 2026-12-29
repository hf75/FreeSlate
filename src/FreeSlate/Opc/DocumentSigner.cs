using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;

namespace FreeSlate.Opc;

/// <summary>
/// Who signs a file of OpenDocument when it is saved, with what key, and what is said with it (see
/// <see cref="OpenDocumentSecurity.Signers"/>). Nothing is looked for in the computer's stores of certificates or asked of
/// anybody: the caller brings the key.
/// </summary>
public sealed class DocumentSigner
{
    readonly Func<byte[], byte[]> sign;

    /// <summary>Signs with the private key of a certificate, one of RSA or of a curve (P-256, P-384, P-521).</summary>
    /// <param name="certificate">The certificate; it has to be there, and its key to be used, until the file is saved.</param>
    /// <exception cref="ArgumentException">The certificate has no private key at hand, or one of another kind.</exception>
    public DocumentSigner(X509Certificate2 certificate)
    {
        ArgumentNullException.ThrowIfNull(certificate);
        Certificate = new SignerCertificate(certificate.RawData);
        if (!certificate.HasPrivateKey)
            throw new ArgumentException("The certificate has no private key at hand to sign with.", nameof(certificate));
        if (!Certificate.IsRsa && !Certificate.IsCurve)
            throw new ArgumentException("The certificate has a key of another kind than RSA and the curves.", nameof(certificate));
        sign = bytes =>
        {
            var hash = new HashAlgorithmName(Certificate.Strength);
            if (Certificate.IsRsa)
            {
                using var rsa = certificate.GetRSAPrivateKey() ?? throw new CryptographicException("The certificate's private key cannot be used.");
                return rsa.SignData(bytes, hash, RSASignaturePadding.Pkcs1);
            }
            using var curve = certificate.GetECDsaPrivateKey() ?? throw new CryptographicException("The certificate's private key cannot be used.");
            return curve.SignData(bytes, hash);
        };
    }

    /// <summary>Signs with a key .NET does not have at hand: in a browser, on a card without a driver for the system, or at a service.</summary>
    /// <param name="certificate">The certificate that belongs to the key.</param>
    /// <param name="sign">
    /// Gives the signature of the bytes it gets: with a key of RSA in SHA-256 and the padding of PKCS #1 version 1.5, with one of a
    /// curve ECDSA in the digest of its size (SHA-256 for P-256, SHA-384 for P-384, SHA-512 for P-521), the two numbers one behind the
    /// other as .NET gives them (IEEE P1363).
    /// </param>
    public DocumentSigner(SignerCertificate certificate, Func<byte[], byte[]> sign)
    {
        ArgumentNullException.ThrowIfNull(certificate);
        ArgumentNullException.ThrowIfNull(sign);
        if (!certificate.IsRsa && !certificate.IsCurve)
            throw new ArgumentException("The certificate has a key of another kind than RSA and the curves.", nameof(certificate));
        (Certificate, this.sign) = (certificate, sign);
    }

    /// <summary>The certificate the signature is made with.</summary>
    public SignerCertificate Certificate { get; }

    /// <summary>
    /// The certificates of the authorities between the signer's and one that readers trust: they go into the signature, so that these
    /// find the way.
    /// </summary>
    public IReadOnlyList<SignerCertificate> Authorities { get; init; } = [];

    /// <summary>
    /// What is signed: the document with all that is in the file, or its macros alone, which stay signed when the document is changed
    /// and saved. Whoever signs both gives two signers.
    /// </summary>
    public SignatureScope Scope { get; init; }

    /// <summary>What the signer says to it, for instance why; null for nothing.</summary>
    public string? Comment { get; init; }

    /// <summary>When it is signed; now when null.</summary>
    public DateTimeOffset? Time { get; init; }

    /// <summary>The signature of bytes.</summary>
    /// <exception cref="CryptographicException">The key is not the certificate's.</exception>
    internal byte[] Sign(byte[] bytes) => sign(bytes) is { } value && Certificate.Verifies(Certificate.Strength, bytes, value) ? value
        : throw new CryptographicException("What signed the file is not the key of the certificate: the signature would not hold.");
}

/// <summary>How a file of OpenDocument is protected when it is saved: what it is encrypted with, and who signs it.</summary>
public readonly record struct OpenDocumentSecurity
{
    /// <summary>A password the file is encrypted with; it is asked for on opening. Null or empty for none.</summary>
    public string? Password { get; init; }

    /// <summary>
    /// Who signs the file, one after the other; null for nobody. The signatures a file had when it was opened stay beside these where
    /// nothing was changed since; of a changed one they go, except those of its macros while these are unchanged.
    /// </summary>
    public IReadOnlyList<DocumentSigner>? Signers { get; init; }
}
