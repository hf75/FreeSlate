using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text.Json;
using FreeSlate;

static class ValidationDataWriteCheck
{
    sealed record Message(byte[] Root, byte[][] Issuers, byte[][] Crls, byte[][] Ocsp,
        DateTimeOffset At, bool Vri, DateTimeOffset? Created = null, string? Stamp = null,
        byte[]? Tsa = null, bool Cancel = false, string[]? Policies = null, string? Assertions = null);

    // Independent test peer for an optional final timestamp. No external
    // service, key material, implicit trust anchors or credential store.
    internal static int Run(string[] args, string? password)
    {
        if (args.Length != 3 || !Console.IsInputRedirected || !Console.IsOutputRedirected) return 2;
        using var buffer = new MemoryStream();
        List<X509Certificate2> certificates = [];
        try
        {
            using var document = PdfDocument.Open(args[1], password);
            var input = JsonSerializer.Deserialize<Message>(Console.ReadLine() ?? "")
                ?? throw new InvalidDataException("Missing request.");
            using var root = X509CertificateLoader.LoadCertificate(input.Root);
            foreach (var encoded in input.Issuers) certificates.Add(X509CertificateLoader.LoadCertificate(encoded));
            var lists = input.Crls.Select(value => (ReadOnlyMemory<byte>)value).ToArray();
            var responses = input.Ocsp.Select(value => (ReadOnlyMemory<byte>)value).ToArray();
            var policies = new Dictionary<string,PdfPadesPolicy>();
            int budget = 1 << 20;
            foreach (var path in input.Policies ?? []) PdfPadesRules.Add(path, policies, ref budget);
            var assertions = PdfAssertionProfile.Load(input.Assertions);
            var request = new PdfValidationDataRequest(input.At, [root])
            {
                Intermediates = certificates, Crls = lists, IncludeVri = input.Vri, VriCreationTime = input.Created,
                Policy = new() { OcspResponses = responses, PadesPolicies = policies, EvaluatePadesAssertion = assertions }
            };
            using var tsa = input.Tsa == null ? null : X509CertificateLoader.LoadCertificate(input.Tsa);
            var identity = tsa == null ? null : new PdfSigningIdentity(tsa, input.At, [root])
                { Intermediates = certificates, Crls = lists, OcspResponses = responses, PadesPolicies = policies,
                    EvaluatePadesAssertion = assertions };
            using var cancellation = new CancellationTokenSource();
            if (input.Cancel) cancellation.Cancel();
            byte[] Supply(ReadOnlySpan<byte> before, ReadOnlySpan<byte> after, CancellationToken token)
            {
                Console.WriteLine(JsonSerializer.Serialize(new
                    { Before = Convert.ToBase64String(before), After = Convert.ToBase64String(after) }));
                Console.Out.Flush();
                string answer = Console.ReadLine() ?? "";
                if (answer == "cancel")
                {
                    cancellation.Cancel();
                    return [];
                }
                return Convert.FromBase64String(answer);
            }
            var stamp = input.Stamp == null ? null : new PdfSignatureRequest(input.Stamp, "Adobe.PPKLite")
                { SubFilter = "ETSI.RFC3161", Capacity = 4096 };
            var result = document.WriteValidationDataCopy(buffer, request, stamp, stamp == null ? null : Supply,
                password, timestampIdentity: identity, cancellationToken: cancellation.Token);
            using var output = File.Open(args[2], FileMode.CreateNew, FileAccess.Write);
            buffer.WriteTo(output);
            Console.WriteLine(JsonSerializer.Serialize(result));
            return 0;
        }
        catch (Exception ex) when (ex is IOException or InvalidDataException or UnauthorizedAccessException or
            ArgumentException or FormatException or ArithmeticException or NotSupportedException or JsonException or
            InvalidOperationException or OperationCanceledException or CryptographicException)
        {
            Console.Error.WriteLine(JsonSerializer.Serialize(new { Error = ex.GetType().Name, ex.Message, Bytes = buffer.Length }));
            return 1;
        }
        finally { foreach (var certificate in certificates) certificate.Dispose(); }
    }
}
