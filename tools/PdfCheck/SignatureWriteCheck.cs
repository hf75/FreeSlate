using System.Security.Cryptography.X509Certificates;
using System.Text.Json;
using FreeSlate;

internal static class SignatureWriteCheck
{
    sealed record Evidence(byte[] Signer, byte[] Issuer, byte[] Root, DateTimeOffset At, byte[][] Lists);
    sealed record Message(PdfSignatureRequest Request, Evidence? Identity, string[]? Policies = null,
        string? Assertions = null);

    // Test harness only. A cooperating local test process receives the two
    // ranges and supplies the CMS bytes. No keys or certificates on disk.
    internal static int Run(string[] args, string? password)
    {
        if (args.Length != 3 || !Console.IsInputRedirected || !Console.IsOutputRedirected) return 2;
        using var buffer = new MemoryStream();
        try
        {
            using var pdf = PdfDocument.Open(args[1], password);
            var message = JsonSerializer.Deserialize<Message>(Console.ReadLine() ?? "")
                ?? throw new InvalidDataException("Missing request.");
            var request = message.Request;
            var evidence = message.Identity;
            using var signer = evidence == null ? null : X509CertificateLoader.LoadCertificate(evidence.Signer);
            using var issuer = evidence == null ? null : X509CertificateLoader.LoadCertificate(evidence.Issuer);
            using var root = evidence == null ? null : X509CertificateLoader.LoadCertificate(evidence.Root);
            Dictionary<string,PdfPadesPolicy> rules = [];
            int budget = 1 << 20;
            foreach (var path in message.Policies ?? []) PdfPadesRules.Add(path, rules, ref budget);
            var identity = evidence == null ? null : new PdfSigningIdentity(signer!, evidence.At, [root!])
                { Intermediates = [issuer!], Crls = evidence.Lists.Select(item => (ReadOnlyMemory<byte>)item).ToArray(),
                    PadesPolicies = rules, EvaluatePadesAssertion = PdfAssertionProfile.Load(message.Assertions) };
            using var cancel = new CancellationTokenSource();
            byte[] Supply(ReadOnlySpan<byte> before, ReadOnlySpan<byte> after, CancellationToken token)
            {
                Console.WriteLine(JsonSerializer.Serialize(new
                    { Before = Convert.ToBase64String(before), After = Convert.ToBase64String(after) }));
                Console.Out.Flush();
                string answer = Console.ReadLine() ?? "";
                if (answer == "cancel")
                {
                    cancel.Cancel();
                    return [];
                }
                if (answer == "fail") throw new InvalidOperationException("Provider stopped.");
                return Convert.FromBase64String(answer);
            }
            var record = pdf.WriteSignedCopy(buffer, request, Supply, password, identity: identity, cancellationToken: cancel.Token);
            using var output = File.Open(args[2], FileMode.CreateNew, FileAccess.Write);
            buffer.WriteTo(output);
            Console.WriteLine(JsonSerializer.Serialize(record));
            return 0;
        }
        catch (Exception ex) when (ex is IOException or InvalidDataException or UnauthorizedAccessException or
            ArgumentException or FormatException or ArithmeticException or NotSupportedException or JsonException or
            InvalidOperationException or OperationCanceledException or System.Security.Cryptography.CryptographicException)
        {
            Console.Error.WriteLine(JsonSerializer.Serialize(new { Error = ex.GetType().Name, ex.Message, Bytes = buffer.Length }));
            return 1;
        }
    }
}
