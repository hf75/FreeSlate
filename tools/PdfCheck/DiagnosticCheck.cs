using System.Text.Json;
using FreeSlate;

internal static class DiagnosticCheck
{
    internal static int Run(string[] args, string? password, PdfNameRegistrations? registrations,
        IEnumerable<PdfExternalStream>? externalInputs)
    {
        bool system = args.Length == 5 && args[4] == "system";
        if (args.Length is < 3 or > 20 || !int.TryParse(args[2], out int capacity) ||
            capacity is < 1 or > 65536 || !system && args.Skip(4).Any(path => !Directory.Exists(path)))
            return 2;
        try
        {
            PdfColorProfile? proof = null;
            if (args.Length >= 4 && args[3] != "-")
            {
                using var source = File.OpenRead(args[3]);
                if (source.Length is < 132 or > 64 * 1024 * 1024) return 2;
                var bytes = new byte[(int)source.Length];
                source.ReadExactly(bytes);
                proof = new PdfColorProfile(bytes);
            }
            var options = new PdfValidationOptions
            {
                IssueCapacity = capacity,
                Registrations = registrations,
                ExternalStreams = externalInputs,
                CmykProofProfile = proof,
                Fonts = args.Length < 5 ? null : system ? FreeSlate.Fonts.FontLocator.Default
                    : new FreeSlate.Fonts.FontLocator(args.Skip(4).Distinct(StringComparer.Ordinal), [])
            };
            using var stream = File.OpenRead(args[1]);
            var report = PdfDocument.ValidateWithOptions(stream, options, password);
            Console.WriteLine(JsonSerializer.Serialize(report));
            return report.Outcome switch { "ViolationsFound" => 1, "Incomplete" => 3, _ => 0 };
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or InvalidDataException
            or ArgumentException or NotSupportedException)
        {
            Console.Error.WriteLine("Unable to read the PDF or apply the supplied validation options.");
            return 2;
        }
    }
}
