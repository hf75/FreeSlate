using System.Formats.Asn1;
using System.Globalization;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;

namespace FreeSlate
{
    /// <summary>A verified message authentication code for the active revision.
    /// This is distinct from a certificate signature and confers no signer identity.</summary>
    public sealed record PdfMacIntegrity(string Location, string DigestAlgorithm, bool Required, int RevisionsVerified);

    public sealed partial class PdfDocument
    {
        public PdfMacIntegrity? DocumentIntegrity => file.DocumentIntegrity;
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class Security
    {
        internal bool CanUseMac => file.Num(encryption.Get("V")) is 5 or 6;
        // Both document-level recipient lists apply if strings and streams
        // use different filters. Never let a header change clear a MAC
        // requirement stored inside a protected permission word.
        internal bool MacRequired => CanUseMac && (RequiresMac(Permissions) ||
            publicKey && RequiresMac(EffectiveWord(strings.RawGrant)));
        static bool RequiresMac(int? word) => word is int value && (value & 0x1000) == 0;

        internal byte[] MacWrappingKey()
        {
            if (!CanUseMac) throw new InvalidDataException("PDF MAC requires encryption version 5 or 6.");
            if (encryption.Get("KDFSalt") is not byte[] { Length: 32 } salt)
                throw new InvalidDataException("PDF MAC requires a direct 32-byte KDFSalt.");
            byte[]? secret = publicKey ? methods.GetValueOrDefault("DefaultCryptFilter").Key : key;
            if (secret == null || secret.Length != 32)
                throw new InvalidDataException("No document encryption key for PDF MAC.");
            return HKDF.DeriveKey(HashAlgorithmName.SHA256, secret, 32, salt, "PDFMAC"u8.ToArray());
        }
    }

    sealed partial class PdfFile
    {
        object? latestAuthCode;
        internal PdfMacIntegrity? DocumentIntegrity { get; private set; }

        void CheckMac(string? password, X509Certificate2? recipient, bool history)
        {
            bool required = security?.MacRequired == true;
            if (latestAuthCode == null && !required) return;
            try
            {
                if (preview) throw new InvalidDataException("A PDF MAC requires the complete revision.");
                if (security == null || !security.CanUseMac)
                    throw new InvalidDataException("PDF MAC requires encryption version 5 or 6.");
                if (latestAuthCode is not Dict { Stream: null } auth)
                    throw new InvalidDataException("Missing direct AuthCode dictionary for PDF MAC.");
                if (Version != "2.0" || !PdfDocument.DeclaredExtensions(this).Any(x =>
                        x.ExtensionLevel == 32004 && x.MatchesKnownDeclaration == true))
                    Violation("7.12.3", "MacExtension", "Missing ISO/TS 32004:2024 PDF MAC declaration.");
                if (Revisions.Count == 0 || inconsistentHistory)
                    throw new InvalidDataException("Unverified PDF MAC revision boundaries.");
                if (Version != "2.0")
                    Violation("7.6", "MacVersion", "PDF MAC requires PDF 2.0.");
                bool standalone = auth.Get("MACLocation") is "Standalone";
                Dict holder;
                int start, end;
                byte[] token;
                byte[]? signature = null;
                if (standalone)
                {
                    if (auth.Get("SigObjRef") != null || auth.Get("MAC") is not byte[] bytes)
                        throw new InvalidDataException("Invalid standalone PDF MAC dictionary.");
                    (start, end) = (auth.MacStart, auth.MacEnd);
                    holder = auth;
                    token = bytes;
                }
                else if (auth.Get("MACLocation") is "AttachedToSig")
                {
                    if (auth.Get("MAC") != null || auth.Get("ByteRange") != null ||
                        auth.Get("SigObjRef") is not Reference r || !index.TryGetValue(r.Id, out var address) ||
                        address.Container != 0 || Dictionary(r) is not { Stream: null } signed ||
                        signed.Get("Type") is not (null or "Sig" or "DocTimeStamp") ||
                        signed.Get("Contents") is not byte[] { Length: > 0 and <= 16_777_216 } contents)
                        throw new InvalidDataException("Invalid signature reference for PDF MAC.");
                    holder = signed;
                    (start, end) = (holder.ContentsStart, holder.ContentsEnd);
                    (token, signature) = PdfMacToken.Attached(contents);
                }
                else if (auth.Get("MACLocation") is string)
                    throw new NotSupportedException("Unsupported PDF MAC location.");
                else throw new InvalidDataException("Missing PDF MAC location.");

                // Only the exact value token in the actual dictionary may be
                // excluded. A semantically equivalent second string elsewhere
                // is not a valid range. Standalone MAC hex has no padding.
                if (holder.Get("ByteRange") is not object?[] range || range.Length != 4 ||
                    !range.All(v => IntegerValue(v)) || range is not [0.0, double size, double offset, double tail] ||
                    start <= 0 || end <= start + 2 || end > data.Length || size != start || offset != end ||
                    tail != data.Length - end || data[start] != '<' || data[end-1] != '>' ||
                    standalone && (end-start-2 != 2L*token.Length ||
                        data.AsSpan(start+1, end-start-2).IndexOfAnyExcept("0123456789ABCDEFabcdef"u8) >= 0))
                    throw new InvalidDataException("Invalid PDF MAC byte coverage.");
                var kek = security.MacWrappingKey();
                string digest;
                try { digest = PdfMacToken.Verify(token, kek, data.AsSpan(0, start), data.AsSpan(end), signature); }
                finally { CryptographicOperations.ZeroMemory(kek); }

                int verified = 1;
                // The current token covers the whole current file, but bit
                // 13 also requires an independently valid token at each save.
                if (history && required)
                {
                    long remaining = 512L << 20;
                    for (int i = 0; i < Revisions.Count - 1; i++)
                    {
                        diagnostics?.Cancellation.ThrowIfCancellationRequested();
                        if (Revisions[i].ByteLength is not int length || (remaining -= length) < 0)
                            throw new NotSupportedException("PDF MAC history verification limit.");
                        var prior = new PdfFile(data.AsSpan(0, length).ToArray(), password, recipient, verifyPriorMacs: false);
                        if (prior.DocumentIntegrity == null || prior.Revisions.Count != i+1)
                            throw new InvalidDataException("Missing PDF MAC in an earlier revision.");
                        verified++;
                    }
                }
                DocumentIntegrity = new((string)auth.Get("MACLocation")!, digest, required, verified);
                ExtensionOperation(32004, true);
            }
            catch (Exception ex) when (ex is AsnContentException or CryptographicException or InvalidDataException or
                NotSupportedException or UnauthorizedAccessException)
            {
                var message = ex is AsnContentException ? "Malformed PDF MAC CMS data." :
                    ex is CryptographicException ? "Invalid PDF MAC key or authentication code." : ex.Message;
                if (Validating)
                {
                    ExtensionOperation(32004, false, ex is NotSupportedException or UnauthorizedAccessException);
                    diagnostics!.Add("7.5.5", "DocumentMac", message, ex is NotSupportedException ? "Limitation" : "Error");
                    return;
                }
                if (ex is NotSupportedException) throw;
                throw new InvalidDataException(message, ex);
            }
        }

        // Reserve the entire string including delimiters. All offsets are
        // physical byte positions in the concatenation of source and suffix.
        (int Range, int Start, int End) ReserveMac(MemoryStream output)
        {
            if (DocumentIntegrity == null) return default;
            var kek = security!.MacWrappingKey();
            int length;
            try { length = PdfMacToken.Create(kek, new byte[32]).Length; }
            finally { CryptographicOperations.ZeroMemory(kek); }
            output.Write("\n/AuthCode << /MACLocation /Standalone /ByteRange [0 "u8);
            int range = (int)output.Position;
            output.Write("0000000000 0000000000 0000000000] /MAC "u8);
            int start = (int)output.Position;
            output.WriteByte((byte)'<');
            output.Write(Encoding.ASCII.GetBytes(new string('0', 2 * length)));
            output.WriteByte((byte)'>');
            int end = (int)output.Position;
            output.Write(" >>"u8);
            return (range, start, end);
        }

        void SealMac(MemoryStream output, (int Range, int Start, int End) positions, bool complete = false)
        {
            // A complete new file has no earlier bytes in front of it.
            ReadOnlySpan<byte> data = complete ? [] : this.data;
            var (range, start, end) = positions;
            if (start == 0) return;
            var bytes = output.GetBuffer().AsSpan(0, (int)output.Length);
            var fields = string.Create(CultureInfo.InvariantCulture,
                $"{data.Length + start:D10} {data.Length + end:D10} {bytes.Length - end:D10}");
            if (fields.Length != 32) throw new InvalidDataException("PDF MAC range overflow.");
            Encoding.ASCII.GetBytes(fields, bytes[range..]);
            using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
            hash.AppendData(data);
            hash.AppendData(bytes[..start]);
            hash.AppendData(bytes[end..]);
            var kek = security!.MacWrappingKey();
            try
            {
                var token = PdfMacToken.Create(kek, hash.GetHashAndReset());
                if (token.Length*2 != end-start-2) throw new InvalidDataException("Inconsistent PDF MAC size.");
                Encoding.ASCII.GetBytes(Convert.ToHexString(token), bytes[(start+1)..]);
            }
            finally { CryptographicOperations.ZeroMemory(kek); }
        }
    }
}
