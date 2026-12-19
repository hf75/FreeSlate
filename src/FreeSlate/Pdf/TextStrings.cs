using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate
{
    /// <summary>A language change within a decoded text string. Start and Length are UTF-16
    /// offsets in the displayed text, after removing PDF language escape sequences.</summary>
    public sealed record PdfTextLanguageRange(int Start, int Length, string Language);

    public sealed partial class PdfDocument
    {
        /// <summary>Explicit language runs in an Info text string. Text before the first
        /// language marker keeps its enclosing language and has no explicit run.</summary>
        public IReadOnlyList<PdfTextLanguageRange> DocumentInfoLanguages(string name)
        {
            ObjectDisposedException.ThrowIf(disposed, this);
            ArgumentNullException.ThrowIfNull(name);
            if (file.Resolve(file.Info?.Get(name)) is not byte[] data || data.Length > PacketLimit) return [];
            var ranges = new List<PdfTextLanguageRange>();
            file.DecodeTextString(data, ranges: ranges);
            return ranges.AsReadOnly();
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        static readonly Encoding StrictBigEndian = new UnicodeEncoding(true, false, true);
        static readonly Encoding StrictUtf8 = new UTF8Encoding(false, true);
        long validationTextBudget = 64 * 1024 * 1024;

        // Only callers that know the type of the entry may check its encoding.
        // File identifiers, name tree keys, signatures and glyph strings are bytes.
        internal string CheckedText(byte[] bytes, bool stream = false, int? owner = null)
        {
            if ((validationTextBudget -= bytes.Length) < 0)
                throw new InvalidDataException("PDF text validation limit.");
            if (owner == null || diagnostics == null) return DecodeTextString(bytes, true, stream);
            // Text validation can be requested while walking a nested graph
            // outside the per-object scan. Retain the actual owning object
            // so that equal failures in distinct elements stay distinct.
            int? saved = diagnostics.ObjectNumber;
            diagnostics.ObjectNumber = owner;
            try { return DecodeTextString(bytes, true, stream); }
            finally { diagnostics.ObjectNumber = saved; }
        }

        internal bool ValidDate(object? raw)
        {
            if (raw is not byte[] { Length: <= 128 } bytes) return false;
            string value = CheckedText(bytes);
            if (PdfMetadataDate.Parse(value, pdfOnly: true) is not { } parsed) return false;
            if (parsed.OffsetMinutes.HasValue && parsed.Second == null)
                diagnostics?.Advise("DateSeconds", "Include seconds before the time zone.", clause:"7.9.4");
            if (value.EndsWith('\'') && value.Count(c=>c=='\'') == 2)
                diagnostics?.Advise("DateFinalApostrophe", "Omit the apostrophe after offset minutes.", clause:"7.9.4");
            return true;
        }

        // 7.9.2.2, 7.9.3 and D.3. UTF-8 has a signature only in PDF 2.0.
        internal static bool UndefinedPdfDocByte(byte b) =>
            b is < 9 or 11 or 12 or >= 14 and <= 23 or 127 or 159 or 173;

        internal static string DecodePdfDoc(byte[] bytes)
        {
            return string.Create(bytes.Length, bytes, static (target, input) =>
            {
                for (int i = 0; i < input.Length; i++)
                    target[i] = input[i] switch
                    {
                        >= 24 and <= 31 => "˘ˇˆ˙˝˛˚˜"[input[i] - 24],
                        >= 128 and <= 158 => "•†‡…—–ƒ⁄‹›−‰„“”‘’‚™ﬁﬂŁŒŠŸŽıłœšž"[input[i] - 128],
                        160 => '€', _ => (char)input[i]
                    };
            });
        }

        internal string DecodeTextString(byte[] bytes, bool check = false, bool stream = false,
            List<PdfTextLanguageRange>? ranges = null)
        {
            bool be = bytes is [254, 255, ..];
            bool utf8 = Version == "2.0" && bytes is [239, 187, 191, ..];
            if (!be && !utf8)
            {
                if (check && bytes.Any(UndefinedPdfDocByte))
                    Violation("D.3", "UndefinedPdfDocEncoding", "Undefined byte in a PDFDocEncoding text string.");
                return DecodePdfDoc(bytes);
            }

            var decoder = be ? Encoding.BigEndianUnicode : Encoding.UTF8;
            var strict = be ? StrictBigEndian : StrictUtf8;
            string Segment(int start, int end)
            {
                if (check)
                {
                    try { return strict.GetString(bytes, start, end - start); }
                    catch (DecoderFallbackException)
                    {
                        Violation(stream ? "7.9.3" : Version == "2.0" ? "7.9.2.2.1" : "7.9.2.2",
                            "TextEncoding", be ? "Malformed UTF-16BE text." : "Malformed UTF-8 text.");
                        check = false;
                    }
                }
                return decoder.GetString(bytes, start, end - start);
            }

            // The ESC delimiters use the outer Unicode encoding. The two
            // language and optional two country bytes between them are ASCII.
            int first = be ? 2 : 3;
            if (!bytes.AsSpan(first).Contains((byte)27)) return Segment(first, bytes.Length);
            int unit = be ? 2 : 1;
            bool Escape(int at) => at <= bytes.Length - unit && (!be || bytes[at] == 0) && bytes[at + unit - 1] == 27;
            bool Pair(int at) => at <= bytes.Length - 2 && char.IsAsciiLetter((char)bytes[at]) &&
                char.IsAsciiLetter((char)bytes[at + 1]);

            var text = new StringBuilder();
            int runStart = 0;
            string? language = null;
            void FinishRun()
            {
                if (ranges != null && language != null && text.Length > runStart)
                {
                    if (ranges.Count == 65536) throw new InvalidDataException("PDF language range limit.");
                    ranges.Add(new(runStart, text.Length - runStart, language));
                }
                runStart = text.Length;
            }
            bool invalid = false, checkMarkers = check;
            int markers = 0;
            for (int i = first; i <= bytes.Length - unit; i += unit)
            {
                if (!Escape(i)) continue;
                int at = i + unit;
                int count = Escape(at + 2) ? 2 : Escape(at + 4) ? 4 : 0;
                if (count == 0 || !Pair(at) || count == 4 && !Pair(at + 2))
                {
                    invalid = true;
                    continue;
                }
                text.Append(Segment(first, i));
                FinishRun();
                if (++markers > 65536) throw new InvalidDataException("PDF language marker limit.");
                if (ranges != null || checkMarkers)
                {
                    language = Encoding.ASCII.GetString(bytes, at, 2).ToLowerInvariant();
                    if (count == 4) language += "-" + Encoding.ASCII.GetString(bytes, at + 2, 2).ToUpperInvariant();
                    if (!PdfLanguage.EscapeTag(language))
                    {
                        // Consume a complete marker even when its tag is unknown.
                        // It must neither leak into the text nor select a voice.
                        invalid = true;
                        language = "";
                    }
                }
                i = at + count;
                first = i + unit;
            }
            if (invalid && checkMarkers)
                Violation(Version == "2.0" ? "7.9.2.2.2" : "7.9.2.2", "TextLanguageEscape",
                    "Expected a registered two-letter language and optional country between Unicode ESC delimiters.");
            text.Append(Segment(first, bytes.Length));
            FinishRun();
            return text.ToString();
        }
    }
}
