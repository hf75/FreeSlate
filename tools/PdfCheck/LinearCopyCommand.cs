using FreeSlate;
using FreeSlate.Skia;
using System.Globalization;

internal static class LinearCopyCommand
{
    internal static int Run(string[] args, string? password)
    {
        try
        {
            if (args.Length < 3) return 2;
            string version = "1.7";
            int first = 1;
            int[]? pages = null;
            for (int i=3;i<args.Length;i++)
                switch (args[i])
                {
                    case "--pdf20": version = "2.0"; break;
                    case "--open" when ++i < args.Length:
                        first = int.Parse(args[i],CultureInfo.InvariantCulture);
                        break;
                    case "--pages" when ++i < args.Length:
                        pages = args[i].Split(',').Select(s=>int.Parse(s,CultureInfo.InvariantCulture)).ToArray();
                        break;
                    default: return 2;
                }
            using var pdf = PdfDocument.Open(args[1],password);
            using var buffer = new MemoryStream();
            pdf.WriteLinearizedStaticCopy(buffer,version,pages,first);
            using var output = File.Open(args[2],FileMode.CreateNew,FileAccess.Write);
            buffer.WriteTo(output);
            return 0;
        }
        catch (Exception ex) when (ex is IOException or InvalidDataException or UnauthorizedAccessException or
            ArgumentException or FormatException or ArithmeticException or NotSupportedException or
            InvalidOperationException or System.Security.Cryptography.CryptographicException)
        {
            Console.Error.WriteLine(ex.GetType().Name);
            return 1;
        }
    }
}
