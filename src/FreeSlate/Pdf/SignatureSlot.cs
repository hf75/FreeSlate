namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // Signature contents alone remain clear. Ordinary claims, strings inside
    // transform parameters, and all prior objects keep their normal protection.
    internal sealed class SignatureSlot(Dict properties, int capacity)
    {
        internal int Start { get; private set; }
        internal int End { get; private set; }
        int range;

        internal void Write(MemoryStream output, int origin, Func<byte[],byte[]>? protect)
        {
            if (Start != 0) throw new InvalidOperationException("Repeated signature slot.");
            var writer = new ValueWriter(output, protect);
            output.Write("<<"u8);
            writer.Entries(properties);
            output.Write("\n/ByteRange [0 "u8);
            range = checked(origin + (int)output.Position);
            output.Write("0000000000 0000000000 0000000000]\n/Contents "u8);
            Start = checked(origin + (int)output.Position);
            WriteString(output, new byte[capacity]);
            End = checked(origin + (int)output.Position);
            output.Write("\n>>\nendobj\n"u8);
        }

        // All offsets are relative to the PDF header, including in an
        // enclosing byte stream. No pattern search crosses into old data.
        internal void SetRange(Span<byte> pdf)
        {
            if (range <= 0 || End >= pdf.Length || End - Start != 2 * capacity + 2 ||
                pdf[Start] != '<' || pdf[End - 1] != '>')
                throw new InvalidDataException("Invalid signature reservation.");
            var target = pdf.Slice(range, 32);
            Number(target[..10], Start);
            Number(target.Slice(11, 10), End);
            Number(target.Slice(22, 10), pdf.Length - End);
            static void Number(Span<byte> target, int number)
            {
                if (!number.TryFormat(target, out int count, "D10", System.Globalization.CultureInfo.InvariantCulture) ||
                    count != target.Length) throw new InvalidDataException("Invalid signature byte range.");
            }
        }

        internal void Fill(Span<byte> pdf, byte[] cms)
        {
            if (cms is not { Length: > 0 } || cms.Length > capacity)
                throw new InvalidDataException("Signature provider returned no data or exceeded the reserved capacity.");
            if (!Convert.TryToHexString(cms, pdf.Slice(Start + 1, 2 * capacity), out int count) || count != cms.Length * 2)
                throw new InvalidDataException("Unable to serialize signature contents.");
        }
    }
}
