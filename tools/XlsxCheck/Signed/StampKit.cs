using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using Org.BouncyCastle.Asn1;
using Org.BouncyCastle.Crypto;
using Org.BouncyCastle.Math;
using Org.BouncyCastle.Security;
using Org.BouncyCastle.Tsp;
using Org.BouncyCastle.Utilities.Collections;

namespace XlsxCheck.Signed;

/// <summary>An authority for time stamps, for the checks: it answers as one on the web does (RFC 3161), from memory and at the time it is told.</summary>
sealed class StampKit(X509Certificate2 service, DateTime time)
{
    /// <summary>The purpose a certificate has to be given for to vouch for times.</summary>
    public const string Purpose = "1.3.6.1.5.5.7.3.8";

    /// <summary>The certificate of the authority, without its key.</summary>
    public static X509Certificate2 Certificate(string name = "CN=Clock Example, O=Example", X509Certificate2? issuer = null) => SigningKit.Certificate(name, issuer: issuer, purpose: Purpose);

    /// <summary>The whole answer to a request about bytes, or the token alone.</summary>
    public byte[] Stamp(byte[] bytes, bool alone = false)
    {
        var key = DotNetUtilities.GetKeyPair(service.GetRSAPrivateKey()!).Private;
        var certificate = DotNetUtilities.FromX509Certificate(service);
        var tokens = new TimeStampTokenGenerator(key, certificate, TspAlgorithms.Sha256, "1.3.6.1.4.1.99999.1");
        tokens.SetCertificates(CollectionUtilities.CreateStore([certificate]));
        var asks = new TimeStampRequestGenerator();
        asks.SetCertReq(true);
        var request = asks.Generate(TspAlgorithms.Sha256, SHA256.HashData(bytes), BigInteger.One);
        var answer = new TimeStampResponseGenerator(tokens, TspAlgorithms.Allowed).Generate(request, BigInteger.ValueOf(7), time);
        return alone ? answer.TimeStampToken.GetEncoded() : answer.GetEncoded();
    }
}
