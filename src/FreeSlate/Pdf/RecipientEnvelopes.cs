using System.Formats.Asn1;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using Org.BouncyCastle.Crypto.Engines;
using Org.BouncyCastle.Crypto.Parameters;

namespace FreeSlate.Pdf;

sealed partial class Security
{
    static Asn1Tag ExplicitTag(int n) => new(TagClass.ContextSpecific,n,true);

    // CMS ContentInfo and EnvelopedData, RFC 5652 sections 3 and 6.
    // Certificates are public inputs. Only the issuer and serial, never
    // the certificate or private-key material, enter the recipient record.
    static byte[] RecipientEnvelope(List<X509Certificate2> members,ReadOnlySpan<byte> message,CancellationToken token)
    {
        const string ecPublicKey="1.2.840.10045.2.1";
        var encoding=new AsnWriter(AsnEncodingRules.DER);
        byte[] contentKey=RandomNumberGenerator.GetBytes(32);
        try
        {
            using var aes=Aes.Create();
            aes.Key=contentKey;
            byte[] iv=RandomNumberGenerator.GetBytes(16);
            using (encoding.PushSequence())
            {
                encoding.WriteObjectIdentifier("1.2.840.113549.1.7.3");
                using var explicitValue=encoding.PushSequence(ExplicitTag(0));
                using var envelope=encoding.PushSequence();
                encoding.WriteInteger(members.Any(c=>c.PublicKey.Oid.Value==ecPublicKey) ? 2 : 0);
                using (encoding.PushSetOf())
                    foreach (var cert in members)
                    {
                        token.ThrowIfCancellationRequested();
                        switch (cert.PublicKey.Oid.Value)
                        {
                            case "1.2.840.113549.1.1.1": SendTransportKey(encoding,cert,contentKey);break;
                            case ecPublicKey: SendAgreementKey(encoding,cert,contentKey);break;
                            default: throw new NotSupportedException("Unsupported recipient certificate algorithm.");
                        }
                    }
                using var content=encoding.PushSequence();
                encoding.WriteObjectIdentifier("1.2.840.113549.1.7.1");
                using (encoding.PushSequence())
                {
                    encoding.WriteObjectIdentifier("2.16.840.1.101.3.4.1.42");
                    encoding.WriteOctetString(iv);
                }
                encoding.WriteOctetString(aes.EncryptCbc(message,iv),new Asn1Tag(TagClass.ContextSpecific,0));
            }
            return encoding.Encode();
        }
        finally { CryptographicOperations.ZeroMemory(contentKey); }
    }

    static void WriteRecipientId(AsnWriter encoding,X509Certificate2 cert)
    {
        using var id=encoding.PushSequence();
        encoding.WriteEncodedValue(cert.IssuerName.RawData);
        encoding.WriteIntegerUnsigned(cert.SerialNumberBytes.Span.TrimStart((byte)0));
    }

    // RFC 3560. Write both digest identifiers explicitly. A missing
    // parameter field would select a different default digest.
    static void SendTransportKey(AsnWriter encoding,X509Certificate2 cert,byte[] contentKey)
    {
        CheckUsage(cert,X509KeyUsageFlags.KeyEncipherment);
        using var rsa=cert.GetRSAPublicKey() ?? throw new NotSupportedException("Expected an RSA public key.");
        if (rsa.KeySize<2048) throw new NotSupportedException("New protected copies require RSA keys of 2048 bits or more.");
        using var info=encoding.PushSequence();
        encoding.WriteInteger(0);
        WriteRecipientId(encoding,cert);
        using (encoding.PushSequence())
        {
            encoding.WriteObjectIdentifier("1.2.840.113549.1.1.7");
            using var parameters=encoding.PushSequence();
            using (encoding.PushSequence(ExplicitTag(0))) Digest();
            using (encoding.PushSequence(ExplicitTag(1)))
            using (encoding.PushSequence())
            {
                encoding.WriteObjectIdentifier("1.2.840.113549.1.1.8");
                Digest();
            }
        }
        encoding.WriteOctetString(rsa.Encrypt(contentKey,RSAEncryptionPadding.OaepSHA256));

        void Digest()
        {
            using var algorithm=encoding.PushSequence();
            encoding.WriteObjectIdentifier("2.16.840.1.101.3.4.2.1");
            encoding.WriteNull();
        }
    }

    // RFC 5753. A fresh ephemeral key for each EC recipient. The originator
    // named curve repeats the recipient curve for readers that import
    // the originator directly as an independent public key (RFC 5753 §7.1.2).
    static void SendAgreementKey(AsnWriter encoding,X509Certificate2 cert,byte[] contentKey)
    {
        CheckUsage(cert,X509KeyUsageFlags.KeyAgreement);
        using var peer=cert.GetECDiffieHellmanPublicKey() ?? throw new NotSupportedException("Expected an agreement public key.");
        using var peerKey=peer.PublicKey;
        var curve=peer.ExportParameters(false).Curve;
        if (curve.Oid.Value is not ("1.2.840.10045.3.1.7" or "1.3.132.0.34" or "1.3.132.0.35"))
            throw new NotSupportedException("Unsupported CMS agreement curve.");
        using var ephemeral=ECDiffieHellman.Create(curve);
        var point=ephemeral.ExportParameters(false).Q;
        const string wrap="2.16.840.1.101.3.4.1.45";
        using var info=encoding.PushSequence(ExplicitTag(1));
        encoding.WriteInteger(3);
        using (encoding.PushSequence(ExplicitTag(0)))
        using (encoding.PushSequence(ExplicitTag(1)))
        {
            using (encoding.PushSequence())
            {
                encoding.WriteObjectIdentifier("1.2.840.10045.2.1");
                encoding.WriteObjectIdentifier(curve.Oid.Value);
            }
            encoding.WriteBitString([4,..point.X!,..point.Y!]);
        }
        using (encoding.PushSequence())
        {
            encoding.WriteObjectIdentifier("1.3.132.1.11.1");
            using (encoding.PushSequence()) encoding.WriteObjectIdentifier(wrap);
        }
        using var keys=encoding.PushSequence();
        using var recipient=encoding.PushSequence();
        WriteRecipientId(encoding,cert);
        byte[] kek=AgreementWrappingKey(ephemeral,peerKey,HashAlgorithmName.SHA256,wrap,null,32);
        try
        {
            var engine=new AesWrapEngine();
            engine.Init(true,new KeyParameter(kek));
            encoding.WriteOctetString(engine.Wrap(contentKey,0,contentKey.Length));
        }
        finally { CryptographicOperations.ZeroMemory(kek); }
    }
}
