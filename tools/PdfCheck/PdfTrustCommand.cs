using System.Globalization;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Text.Json;
using FreeSlate;

static class PdfTrustCommand
{
    // One DER or PEM object per option. Never infer trust from document contents or the OS.
    public static int Run(string[] args, Func<string, PdfDocument> open)
    {
        if (args.Length < 4 || args.Length % 2 != 0) return 2;
        List<X509Certificate2> roots = [], issuers = [];
        List<ReadOnlyMemory<byte>> crls = [], ocsp = [];
        DateTimeOffset? at = null;
        bool archive = false;
        List<string> accepted = [], policies = [], authorized = [];
        Dictionary<string, string> expected = [];
        Dictionary<string,PdfPadesPolicy> pades = [];
        Dictionary<string,DateTimeOffset> captures = new(StringComparer.OrdinalIgnoreCase);
        var policy = new PdfSignaturePolicy { TimestampPolicies = accepted, CertificatePolicies = policies, PadesPolicies = pades,
            RequiredExtensionSha256 = expected, OcspResponses = ocsp, UsageRightsSigners = authorized,
            EvidenceCaptureBounds = captures };
        int budget = 32 * 1024 * 1024;
        try
        {
            for (int i = 2; i < args.Length; i += 2)
            {
                string value = args[i + 1];
                switch (args[i])
                {
                    case "--pades-assertions" when policy.EvaluatePadesAssertion == null:
                        policy = policy with { EvaluatePadesAssertion = PdfAssertionProfile.Load(value) };
                        break;
                    case "--pades-policy":
                        PdfPadesRules.Add(value,pades,ref budget);
                        break;
                    case "--root" when roots.Count < 128:
                        roots.Add(X509CertificateLoader.LoadCertificate(Read(value, "CERTIFICATE")));
                        break;
                    case "--intermediate" when issuers.Count < 128:
                        issuers.Add(X509CertificateLoader.LoadCertificate(Read(value, "CERTIFICATE")));
                        break;
                    case "--crl" when crls.Count < 128:
                        crls.Add(Read(value, "X509 CRL"));
                        break;
                    case "--ocsp" when ocsp.Count < 256:
                        ocsp.Add(Read(value, "OCSP RESPONSE"));
                        break;
                    case "--max-ocsp-age-seconds":
                        policy = policy with { MaximumOcspAgeWithoutNextUpdate = TimeSpan.FromSeconds(Seconds(value, int.MaxValue)) };
                        break;
                    case "--tsa-policy": accepted.Add(value); break;
                    case "--usage-rights-signer": authorized.Add(value); break;
                    case "--certificate-policy": policies.Add(value); break;
                    case "--max-skew-seconds":
                        policy = policy with { MaximumClockSkew = TimeSpan.FromSeconds(Seconds(value, 86400)) };
                        break;
                    case "--accuracy-us":
                        policy = policy with { MaximumTimestampAccuracy = TimeSpan.FromTicks(10L * Seconds(value, int.MaxValue)) };
                        break;
                    case "--nonce": policy = policy with { ExpectedNonceHex = value }; break;
                    case "--ordered": policy = policy with { RequireOrdering = bool.Parse(value) }; break;
                    case "--require-timestamp": policy = policy with { RequireSignatureTimestamp = bool.Parse(value) }; break;
                    case "--archive": archive = bool.Parse(value); break;
                    case "--embedded-evidence": policy = policy with { UseEmbeddedEvidence = bool.Parse(value) }; break;
                    case "--allow-legacy": policy = policy with { AllowLegacyDigests = bool.Parse(value) }; break;
                    case "--strict-extensions": policy = policy with { RejectAdditionalExtensions = bool.Parse(value) }; break;
                    case "--tsa-extension":
                        var parts = value.Split('=');
                        if (parts.Length != 2 || !expected.TryAdd(parts[0], parts[1]))
                            throw new ArgumentException("Expected a distinct timestamp extension OID=SHA256.");
                        break;
                    case "--capture":
                        var bound = value.Split('=');
                        if (bound.Length != 2 || bound[0].Length != 64 || !captures.TryAdd(bound[0], Instant(bound[1])))
                            throw new ArgumentException("Expected a distinct evidence SHA256=capture time.");
                        break;
                    case "--at" when !at.HasValue:
                        at = Instant(value);
                        break;
                    default: return 2;
                }
            }
            if (roots.Count == 0) throw new ArgumentException("Supply at least one --root.");
            using var document = open(args[1]);
            if (archive)
            {
                string? certificate = Environment.GetEnvironmentVariable("FREESLATE_PDF_CERT_PEM");
                using var recipient = certificate == null ? null :
                    X509Certificate2.CreateFromPemFile(certificate, Environment.GetEnvironmentVariable("FREESLATE_PDF_KEY_PEM"));
                var history = document.VerifySignatureHistory(roots, at ?? DateTimeOffset.UtcNow, issuers, crls, policy,
                    Environment.GetEnvironmentVariable("FREESLATE_PDF_PASSWORD"), recipient);
                Console.WriteLine(JsonSerializer.Serialize(history));
                return history.Status switch { "Verified" => 0, "Invalid" => 1, _ => 3 };
            }
            var results = document.VerifySignatureChains(roots, at ?? DateTimeOffset.UtcNow, issuers, crls, policy);
            Console.WriteLine(JsonSerializer.Serialize(results));
            static bool Invalid(PdfSignatureChain r) => r.Chain == "Invalid" || r.Revocation == "Revoked" ||
                r.PolicyStatus == "Rejected" || r.Signature.Integrity is "Mismatch" or "InvalidByteRange" or "Malformed" ||
                r.ContentTimestamp != null && Invalid(r.ContentTimestamp) ||
                r.SigningTimestampProof != null && Invalid(r.SigningTimestampProof) ||
                r.SignatureTimestamps.Where((_, i) => i != r.SigningTimestampIndex).Any(Invalid) ||
                r.VriTimestamp != null && Invalid(r.VriTimestamp);
            static bool Incomplete(PdfSignatureChain r) => r.Chain != "Valid" || r.Revocation == "Unknown" ||
                r.Signature.Pades != null && r.PolicyStatus != "Satisfied" ||
                r.ContentTimestamp != null && Incomplete(r.ContentTimestamp) ||
                r.SigningTimestampProof != null && Incomplete(r.SigningTimestampProof) ||
                r.SignatureTimestamps.Where((_, i) => i != r.SigningTimestampIndex).Any(Incomplete) ||
                r.VriTimestamp != null && Incomplete(r.VriTimestamp);
            if (results.Any(Invalid)) return 1;
            return results.Count == 0 || results.Any(Incomplete) ? 3 : 0;
        }
        catch (Exception ex) when (ex is IOException or InvalidDataException or ArgumentException or
            CryptographicException or NotSupportedException or UnauthorizedAccessException or FormatException)
        {
            Console.Error.WriteLine(ex.Message);
            return 2;
        }
        finally
        {
            foreach (var cert in roots.Concat(issuers)) cert.Dispose();
        }

        static DateTimeOffset Instant(string value) =>
            DateTimeOffset.TryParseExact(value,
                ["yyyy-MM-dd'T'HH:mm:ss.FFFFFFF'Z'", "yyyy-MM-dd'T'HH:mm:ss.FFFFFFFzzz"],
                CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal,
                out var instant) ? instant : throw new ArgumentException("Expected a UTC or offset time.");

        static int Seconds(string value, int maximum) =>
            int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out int n) && n <= maximum
                ? n : throw new ArgumentException("Invalid time interval.");

        byte[] Read(string path, string label)
        {
            using var input = File.OpenRead(path);
            if (input.Length <= 0 || input.Length > budget) throw new InvalidDataException("Invalid input size.");
            var bytes = new byte[(int)input.Length];
            budget -= bytes.Length;
            input.ReadExactly(bytes);
            if (bytes[0] == 0x30) return bytes;
            var pem = Encoding.ASCII.GetString(bytes).AsSpan().Trim();
            if (!PemEncoding.TryFind(pem, out var fields) || !pem[fields.Label].SequenceEqual(label) ||
                pem[fields.Location].Length != pem.Length)
                throw new InvalidDataException("Expected one " + label + " in DER or PEM per option.");
            return Convert.FromBase64String(pem[fields.Base64Data].ToString());
        }
    }
}
