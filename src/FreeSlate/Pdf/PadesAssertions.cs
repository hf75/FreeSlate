using System.Formats.Asn1;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using Bc = Org.BouncyCastle.X509;

namespace FreeSlate;

/// <summary>One externally defined value carried inside the signed attributes.
/// Kind is AttributeCertificate, OtherAttributeCertificate, SignedAssertion
/// or SignedAttribute. Only the standard attribute certificate has no TypeId.
/// Sha256 identifies the exact DER value, with its tag and length.</summary>
public sealed record PdfPadesAssertion(string Kind, string? TypeId, string Sha256, int EncodedLength)
{
    internal ReadOnlyMemory<byte> Encoded { get; init; }

    /// <summary>Check a standard attribute certificate against a separately
    /// chosen authority certificate. The caller must independently authorize
    /// that authority, evaluate its status and verify the certified claims.
    /// This helper checks only the issuer, signature and validity intervals.</summary>
    public bool MatchesAttributeAuthority(X509Certificate2 authority, DateTimeOffset at)
    {
        ArgumentNullException.ThrowIfNull(authority);
        if (Kind != "AttributeCertificate" || Encoded.IsEmpty) return false;
        try
        {
            var issuer = new Bc.X509CertificateParser().ReadCertificate(authority.RawData);
            var claim = new Bc.X509V2AttributeCertificate(Encoded.ToArray());
            return issuer.IsValid(at.UtcDateTime) && claim.IsValid(at.UtcDateTime) &&
                claim.Issuer.Match(issuer) && claim.IsSignatureValid(issuer.GetPublicKey());
        }
        catch (Exception ex) when (ex is not (OutOfMemoryException or OperationCanceledException)) { return false; }
    }
}

/// <summary>Explicit offline decision on one signed assertion. The supplied
/// bytes are the DER value matching the descriptor. Return true to accept
/// that value under the caller's independent policy, false to reject it, or
/// null if the policy cannot decide. No implicit evaluator is installed.</summary>
public delegate bool? PdfPadesAssertionEvaluator(PdfSignatureChain signed, PdfPadesAssertion assertion,
    ReadOnlySpan<byte> encoded, CancellationToken cancellationToken);

public sealed partial class PdfDocument
{
    static PdfSignatureChain ApplyAssertionRules(PdfSignatureChain result, PdfPadesAttributes info,
        PdfSignaturePolicy rules, CancellationToken token, ref int remaining)
    {
        PdfSignatureChain Stop(string code, bool reject = false) => result with
        {
            PolicyStatus = reject || result.PolicyStatus == "Rejected" ? "Rejected" : "NotChecked",
            ExternalAssertionStatus = reject ? "Rejected" : "NotChecked",
            Findings = [..result.Findings, code]
        };
        if (result.PolicyStatus != "Satisfied" || result.Revocation is not ("Good" or "NotListed"))
            return Stop("PadesAssertionPathIncomplete");
        if (rules.EvaluatePadesAssertion is not { } evaluate) return Stop("PadesExternalAssertion");
        foreach (var assertion in info.ExternalAssertions)
        {
            token.ThrowIfCancellationRequested();
            if (--remaining < 0) return Stop("PadesAssertionCheckLimit");
            try
            {
                if (assertion.Kind == "AttributeCertificate")
                {
                    var certificate = new Bc.X509V2AttributeCertificate(assertion.Encoded.ToArray());
                    var holder = new Bc.X509CertificateParser().ReadCertificate(result.AssertionHolder.ToArray());
                    if (!certificate.IsValid(result.VerificationTimeUtc.UtcDateTime) || !certificate.Holder.Match(holder))
                        return Stop("PadesAttributeCertificateBinding", true);
                }
                bool? decision = evaluate(result, assertion, assertion.Encoded.Span, token);
                token.ThrowIfCancellationRequested();
                if (decision == null) return Stop("PadesAssertionUndecided");
                if (!decision.Value) return Stop("PadesAssertionRejected", true);
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                token.ThrowIfCancellationRequested();
                return Stop("PadesAssertionEvaluatorFailed");
            }
        }
        return result with { ExternalAssertionStatus = "AcceptedByCaller" };
    }

    sealed partial class PadesReader
    {
        readonly List<PdfPadesAssertion> external = [];
        int remainingBytes = 1 << 20, remainingNodes = 8192;

        void External(string kind, string? oid, ReadOnlyMemory<byte> value)
        {
            Require(external.Count < 128 && (remainingBytes -= value.Length) >= 0);
            var input = new AsnReader(value, AsnEncodingRules.DER);
            ValidateValue(input, 0);
            input.ThrowIfNotEmpty();
            if (kind == "AttributeCertificate")
            {
                try
                {
                    var certificate = new Bc.X509V2AttributeCertificate(value.ToArray());
                    Require(certificate.Version == 2 && certificate.SerialNumber.SignValue > 0 &&
                        certificate.NotAfter >= certificate.NotBefore &&
                        certificate.GetAttributes().Length is > 0 and <= 128 &&
                        certificate.GetSignature().Length is > 0 and <= 16384 &&
                        certificate.AttributeCertificate.ACInfo.Signature.Equals(certificate.SignatureAlgorithm) &&
                        certificate.GetEncoded().AsSpan().SequenceEqual(value.Span));
                }
                catch (Exception ex) when (ex is not (OutOfMemoryException or OperationCanceledException))
                {
                    throw new InvalidDataException("Malformed attribute certificate.", ex);
                }
            }
            external.Add(new(kind, oid, Convert.ToHexString(SHA256.HashData(value.Span)), value.Length)
                { Encoded = value });
            unsupported.Add("PadesExternalAssertion");
        }

        internal void SignedExtension(string key, AsnReader values)
        {
            if (errors.Count != 0 || !values.HasData) return;
            try
            {
                Require(key.Length <= 1024);
                while (values.HasData) External("SignedAttribute", key, values.ReadEncodedValue());
            }
            catch (Exception ex) when (ex is AsnContentException or InvalidDataException or ArgumentException)
            {
                Problem("PadesAttributeEncoding");
            }
        }

        // Bound and check the nested DER before calling an external parser.
        // An external profile still determines its own type and value rules.
        void ValidateValue(AsnReader input, int depth)
        {
            Require(depth <= 20 && --remainingNodes >= 0);
            var tag = input.PeekTag();
            if (tag.IsConstructed)
            {
                bool universal = tag.TagClass == TagClass.Universal;
                Require(!universal || tag == Asn1Tag.Sequence || tag == Asn1Tag.SetOf);
                var children = tag == Asn1Tag.SetOf ? input.ReadSetOf() : input.ReadSequence(tag);
                while (children.HasData) ValidateValue(children, depth + 1);
                return;
            }
            if (tag.TagClass != TagClass.Universal) { input.ReadEncodedValue(); return; }
            var number = (UniversalTagNumber)tag.TagValue;
            switch (number)
            {
                case UniversalTagNumber.Boolean: input.ReadBoolean(); break;
                case UniversalTagNumber.Integer: input.ReadIntegerBytes(); break;
                case UniversalTagNumber.Enumerated: input.ReadEnumeratedBytes(); break;
                case UniversalTagNumber.OctetString: Require(input.TryReadPrimitiveOctetString(out _)); break;
                case UniversalTagNumber.BitString: Require(input.TryReadPrimitiveBitString(out _, out _)); break;
                case UniversalTagNumber.Null: input.ReadNull(); break;
                case UniversalTagNumber.ObjectIdentifier: Oid(input); break;
                case UniversalTagNumber.UtcTime: input.ReadUtcTime(); break;
                case UniversalTagNumber.GeneralizedTime: input.ReadGeneralizedTime(); break;
                case UniversalTagNumber.UTF8String:
                case UniversalTagNumber.IA5String:
                case UniversalTagNumber.PrintableString:
                case UniversalTagNumber.BMPString:
                case UniversalTagNumber.VisibleString:
                case UniversalTagNumber.NumericString:
                case UniversalTagNumber.TeletexString:
                    input.ReadCharacterString(number);
                    break;
                case UniversalTagNumber.EndOfContents:
                case UniversalTagNumber.Sequence:
                case UniversalTagNumber.Set:
                    throw new InvalidDataException("Invalid primitive attribute value.");
                default: input.ReadEncodedValue(); break;
            }
        }
    }
}
