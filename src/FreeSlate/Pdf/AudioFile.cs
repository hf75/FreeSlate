using System.Buffers.Binary;
using System.Text;

namespace FreeSlate.Pdf;

// The caller supplies the complete file bytes. Never resolve a path, a media
// reference, a codec library name or an external dependency from a document.
static class AudioFile
{
    static int Word(ReadOnlySpan<byte> data, bool little = false) => little
        ? BinaryPrimitives.ReadUInt16LittleEndian(data) : BinaryPrimitives.ReadUInt16BigEndian(data);
    static int Number(ReadOnlySpan<byte> data, bool little = false)
    {
        int value = little ? BinaryPrimitives.ReadInt32LittleEndian(data) : BinaryPrimitives.ReadInt32BigEndian(data);
        return value < 0 ? throw new InvalidDataException("Audio length or number exceeds the available range.") : value;
    }

    static void Check(double rate, int channels)
    {
        if (!double.IsFinite(rate) || rate <= 0 || channels <= 0) throw new InvalidDataException("Audio rate or channels.");
        if (rate > 768000 || channels > 32) throw new NotSupportedException("Audio rate or channel limit.");
    }

    internal static PdfPcmAudio Read(ReadOnlySpan<byte> data, string? expected = null)
    {
        if (data.Length < 12) throw new InvalidDataException("Truncated audio file.");
        bool little = data.StartsWith("RIFF"u8);
        bool wave = little || data.StartsWith("RIFX"u8);
        string kind = data.StartsWith(".snd"u8) ? "AU" : Encoding.ASCII.GetString(data.Slice(8, 4));
        if (expected != null && kind != expected) throw new InvalidDataException("Audio file signature mismatch.");
        if (data.StartsWith(".snd"u8)) return Au(data);
        if (!(wave && kind == "WAVE" || data.StartsWith("FORM"u8) && kind is "AIFF" or "AIFC"))
            throw new NotSupportedException("Unrecognised audio file type.");
        int end = Number(data[4..], little);
        if (end < 4 || end > data.Length - 8) throw new InvalidDataException("Truncated audio file body.");
        data = data.Slice(12, end - 4);
        ReadOnlySpan<byte> header = default, samples = default;
        bool found = false;
        int? frames = null;
        int budget = 65536;
        while (!data.IsEmpty)
        {
            if (--budget < 0 || data.Length < 8) throw new InvalidDataException("Audio chunk limit or truncated header.");
            int size = Number(data[4..], little);
            if (size > data.Length - 8) throw new InvalidDataException("Truncated audio chunk.");
            var chunk = data.Slice(8, size);
            if (data.StartsWith(wave ? "fmt "u8 : "COMM"u8))
            {
                if (!header.IsEmpty || size < (wave ? 16 : 18))
                    throw new InvalidDataException("Invalid audio format chunk.");
                header = chunk;
            }
            else if (data.StartsWith(wave ? "data"u8 : "SSND"u8))
            {
                if (found) throw new InvalidDataException("Multiple audio payload chunks.");
                found = true;
                samples = chunk;
            }
            else if (wave && data.StartsWith("fact"u8))
            {
                if (frames != null || size < 4) throw new InvalidDataException("Invalid WAVE fact chunk.");
                frames = Number(chunk, little);
            }
            data = data[(8 + size)..];
            if (!data.IsEmpty && (size & 1) != 0) data = data[1..];
        }
        if (!found || header.IsEmpty) throw new InvalidDataException("Missing audio format or payload.");
        return wave ? Wave(header, samples, little, frames) : Aiff(header, samples, kind == "AIFC");
    }

    static PdfPcmAudio Wave(ReadOnlySpan<byte> header, ReadOnlySpan<byte> data, bool little, int? frames)
    {
        int kind = Word(header, little), channels = Word(header[2..], little);
        int rate = Number(header[4..], little), block = Word(header[12..], little), bits = Word(header[14..], little);
        Check(rate, channels);
        int extra = header.Length >= 18 ? Word(header[16..], little) : 0;
        if (header.Length == 17 || extra > 0 && extra > header.Length - 18 || block == 0)
            throw new InvalidDataException("Invalid WAVE format length or block alignment.");
        if (kind == 0xfffe)
        {
            if (!little || extra < 22 || Word(header[18..], true) > bits)
                throw new InvalidDataException("Invalid extended WAVE format.");
            var id = new Guid(header[24..40]);
            kind = Word(header[24..], true);
            if (id != new Guid(kind, 0, 0x10, 0x80, 0, 0, 0xaa, 0, 0x38, 0x9b, 0x71))
                throw new NotSupportedException("Unknown extended WAVE codec.");
        }
        if (kind is 2 or 17)
        {
            if (!little || bits != 4) throw new NotSupportedException("Unsupported WAVE ADPCM layout.");
            if (extra < 2) throw new InvalidDataException("Missing WAVE ADPCM extension.");
            int perBlock = Word(header[18..], true);
            ReadOnlySpan<byte> table = default;
            if (kind == 2)
            {
                if (extra < 4) throw new InvalidDataException("Missing ADPCM coefficient count.");
                int count = Word(header[20..], true);
                if (count is 0 or > 256 || 4 + 4 * count > extra) throw new InvalidDataException("ADPCM coefficient count.");
                table = header.Slice(22, count * 4);
            }
            return Adpcm.Wave(data, channels, rate, block, kind == 2, frames, table, perBlock);
        }
        if (block != channels * ((bits + 7) / 8))
            throw new InvalidDataException("WAVE block size and channels disagree.");
        return Samples(data, channels, rate, bits, kind switch
        {
            1 => bits <= 8 ? "unsigned" : "signed", 3 => "float", 6 => "alaw", 7 => "ulaw",
            _ => throw new NotSupportedException("Unsupported WAVE sample encoding.")
        }, little, frames);
    }

    static PdfPcmAudio Aiff(ReadOnlySpan<byte> header, ReadOnlySpan<byte> sound, bool compressed)
    {
        if (sound.Length < 8 || compressed && header.Length < 22)
            throw new InvalidDataException("Short AIFF header.");
        int channels = Word(header), frames = Number(header[2..]), bits = Word(header[6..]);
        // AIFF stores a positive extended-precision number with explicit integer bit.
        int exponent = Word(header[8..]);
        ulong significand = BinaryPrimitives.ReadUInt64BigEndian(header[10..]);
        double rate = Math.ScaleB(significand, exponent - 16383 - 63);
        Check(rate, channels);
        int start = Number(sound);
        if (start > sound.Length - 8) throw new InvalidDataException("AIFF sample offset.");
        var data = sound[(start + 8)..];
        string codec = compressed ? Encoding.ASCII.GetString(header.Slice(18, 4)) : "NONE";
        if (codec == "ima4") return Adpcm.Apple(data, channels, rate,
            frames == data.Length / (34 * channels) ? null : frames);
        if (codec is "ALAW" or "alaw" or "ULAW" or "ulaw") bits = 8;
        if ((codec is "fl32" or "FL32") && bits != 32 || (codec is "fl64" or "FL64") && bits != 64)
            throw new InvalidDataException("AIFF-C floating-point sample width.");
        return Samples(data, channels, rate, bits, codec switch
        {
            "NONE" or "twos" or "sowt" or "in24" or "in32" => "signed", "raw " => "unsigned",
            "ALAW" or "alaw" => "alaw", "ULAW" or "ulaw" => "ulaw", "fl32" or "FL32" or "fl64" or "FL64" => "float",
            _ => throw new NotSupportedException("Unsupported AIFF-C sample encoding.")
        }, codec == "sowt", frames);
    }

    static PdfPcmAudio Au(ReadOnlySpan<byte> data)
    {
        if (data.Length < 24) throw new InvalidDataException("Short AU header.");
        int start = Number(data[4..]);
        int size = BinaryPrimitives.ReadUInt32BigEndian(data[8..]) == uint.MaxValue ? data.Length - start : Number(data[8..]);
        int codec = Number(data[12..]), rate = Number(data[16..]), channels = Number(data[20..]);
        if (start < 24 || size < 0 || size > data.Length - start)
            throw new InvalidDataException("AU sound extent.");
        Check(rate, channels);
        (int bits, string mode) = codec switch
        {
            1 => (8, "ulaw"), 27 => (8, "alaw"), >= 2 and <= 5 => ((codec - 1) * 8, "signed"),
            6 => (32, "float"), 7 => (64, "float"),
            _ => throw new NotSupportedException("Unsupported AU sample encoding.")
        };
        return Samples(data.Slice(start, size), channels, rate, bits, mode, false, null);
    }

    static PdfPcmAudio Samples(ReadOnlySpan<byte> data, int channels, double rate, int bits, string mode,
        bool little, int? frames)
    {
        if (mode == "float" ? bits is not (32 or 64) : bits is < 1 or > 32)
            throw new NotSupportedException("Audio sample width.");
        if (mode is "ulaw" or "alaw" && bits != 8) throw new InvalidDataException("G.711 sample width.");
        int size = (bits + 7) / 8;
        int available = data.Length / (channels * size);
        if (data.Length % (channels * size) != 0 || frames > available)
            throw new InvalidDataException("Incomplete audio frame.");
        int count = (frames ?? available) * channels;
        if (count > PdfPcmAudio.SampleLimit) throw new NotSupportedException("Audio frame count limit.");
        var output = new short[count];
        for (int i = 0; i < count; i++, data = data[size..])
        {
            int value;
            if (mode == "ulaw") value = PdfDocument.MuLaw(data[0]);
            else if (mode == "alaw") value = PdfDocument.ALaw(data[0]);
            else if (mode == "float")
            {
                double sample = size == 4 ? little ? BinaryPrimitives.ReadSingleLittleEndian(data) : BinaryPrimitives.ReadSingleBigEndian(data)
                    : little ? BinaryPrimitives.ReadDoubleLittleEndian(data) : BinaryPrimitives.ReadDoubleBigEndian(data);
                if (!double.IsFinite(sample)) throw new InvalidDataException("Non-finite sound sample.");
                value = (int)Math.Clamp(Math.Round(sample * 32768), -32768, 32767);
            }
            else
            {
                // Stored in whole bytes, left justified in AIFF. Rounding to
                // 16-bit retains the most significant bits for integer sources.
                value = data[little ? size - 1 : 0] << 8;
                if (size > 1) value |= data[little ? size - 2 : 1];
                if (bits < 16) value &= 0xffff << (16 - bits);
                if (mode == "unsigned") value ^= 0x8000;
            }
            output[i] = unchecked((short)value);
        }
        return new(rate, channels, output);
    }
}
