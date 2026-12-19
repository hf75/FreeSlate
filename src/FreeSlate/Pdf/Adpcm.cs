using System.Buffers.Binary;

namespace FreeSlate.Pdf;

/// <summary>Four-bit IMA ADPCM in Microsoft and Apple block layouts,
/// and Microsoft ADPCM with its two-sample predictor.</summary>
static class Adpcm
{
    static ReadOnlySpan<short> Steps => [
        7,8,9,10,11,12,13,14,16,17,19,21,23,25,28,31,34,37,41,45,50,55,60,66,73,80,
        88,97,107,118,130,143,157,173,190,209,230,253,279,307,337,371,408,449,494,544,598,658,
        724,796,876,963,1060,1166,1282,1411,1552,1707,1878,2066,2272,2499,2749,3024,3327,3660,
        4026,4428,4871,5358,5894,6484,7132,7845,8630,9493,10442,11487,12635,13899,15289,16818,
        18500,20350,22385,24623,27086,29794,32767
    ];

    struct Ima
    {
        public int Value, Index;

        public short Next(int nibble, bool apple)
        {
            ReadOnlySpan<int> change = [-1,-1,-1,-1,2,4,6,8];
            int step = Steps[Index], magnitude = nibble & 7;
            int delta = (magnitude * 2 + 1) * step / 8;
            if (apple)
            {
                // In ima4 truncate the summands separately.
                delta = step >> 3;
                if ((magnitude & 4) != 0) delta += step;
                if ((magnitude & 2) != 0) delta += step >> 1;
                if ((magnitude & 1) != 0) delta += step >> 2;
            }
            Value = Math.Clamp(Value + ((nibble & 8) == 0 ? delta : -delta), -32768, 32767);
            Index = Math.Clamp(Index + change[magnitude], 0, 88);
            return (short)Value;
        }
    }

    struct Microsoft
    {
        public int Last, Previous, Delta, A, B;

        public short Next(int nibble)
        {
            ReadOnlySpan<int> factors = [230,230,230,230,307,409,512,614,768,614,512,409,307,230,230,230];
            int code = nibble < 8 ? nibble : nibble - 16;
            long predicted = ((long)Last * A + (long)Previous * B) / 256 + code * (long)Delta;
            Previous = Last;
            Last = (int)Math.Clamp(predicted, -32768L, 32767L);
            Delta = (int)Math.Clamp((long)Delta * factors[nibble] / 256, 16, int.MaxValue);
            return (short)Last;
        }
    }

    static int Length(long frames, int channels, int? declared)
    {
        if (declared.HasValue)
        {
            if (declared.Value < 0 || declared.Value > frames)
                throw new InvalidDataException("Invalid compressed frame count.");
            frames = declared.Value;
        }
        if (channels is < 1 or > 32 || frames * channels > PdfPcmAudio.SampleLimit)
            throw new NotSupportedException("ADPCM size limit.");
        return (int)frames * channels;
    }

    // One 34-byte packet for each channel in turn. Only the upper
    // nine predictor bits are stored, even at a packet boundary.
    internal static PdfPcmAudio Apple(ReadOnlySpan<byte> data, int channels, double rate, int? frames = null)
    {
        int group = 34 * channels;
        if (data.Length % group != 0)
            throw new InvalidDataException("Truncated Apple IMA packet.");
        var output = new short[Length(data.Length / group * 64L, channels, frames)];
        var state = new Ima[channels];
        for (int start = 0; start < output.Length; start += 64 * channels)
        {
            for (int c = 0; c < channels; c++)
            {
                ref var coder = ref state[c];
                int predictor = BinaryPrimitives.ReadInt16BigEndian(data);
                int index = predictor & 127;
                predictor &= ~127;
                if (index > 88) throw new InvalidDataException("Apple IMA step index.");
                if (start == 0 || index != coder.Index || Math.Abs(coder.Value - predictor) > 127)
                    coder = new() { Value = predictor, Index = index };
                for (int i = 0, p = start + c; i < 64 && p < output.Length; i++, p += channels)
                    output[p] = coder.Next((data[2 + (i >> 1)] >> (4 * (i & 1))) & 15, true);
                data = data[34..];
            }
        }
        return new(rate, channels, output);
    }

    internal static PdfPcmAudio Wave(ReadOnlySpan<byte> data, int channels, double rate, int block,
        bool ms, int? frames = null, ReadOnlySpan<byte> coefficients = default, int? perBlock = null)
    {
        if (ms && channels > 2) throw new NotSupportedException("Microsoft ADPCM channel limit.");
        int header = (ms ? 7 : 4) * channels;
        int n = (ms ? 2 : 1) + (block - header) * 2 / channels;
        int tail = data.Length % block;
        if (block < header || !ms && block % (4 * channels) != 0 ||
            tail > 0 && (tail < header || !ms && tail % (4 * channels) != 0) ||
            perBlock != null && perBlock != n)
            throw new InvalidDataException("Invalid ADPCM block layout.");
        long total = data.Length / block * (long)n;
        if (tail > 0) total += (ms ? 2 : 1) + (tail - header) * 2 / channels;
        var output = new short[Length(total, channels, frames)];
        for (int pos = 0; pos < output.Length; pos += n * channels)
        {
            var packet = data[..Math.Min(block, data.Length)];
            var values = output.AsSpan(pos, Math.Min(n * channels, output.Length - pos));
            if (ms) DecodeMs(packet, channels, coefficients, values);
            else DecodeIma(packet, channels, values);
            data = data[packet.Length..];
        }
        return new(rate, channels, output);
    }

    static void DecodeIma(ReadOnlySpan<byte> packet, int channels, Span<short> output)
    {
        for (int c = 0; c < channels; c++)
        {
            int header = 4 * c;
            var state = new Ima
            {
                Value = BinaryPrimitives.ReadInt16LittleEndian(packet[header..]),
                Index = packet[header + 2]
            };
            if (state.Index > 88 || packet[header + 3] != 0)
                throw new InvalidDataException("Invalid IMA step header.");
            output[c] = (short)state.Value;
            int p = c + channels;
            // Each channel owns a contiguous four-byte group in each round.
            for (int group = header + 4 * channels; group < packet.Length && p < output.Length; group += 4 * channels)
                for (int i = 0; i < 8 && p < output.Length; i++, p += channels)
                    output[p] = state.Next((packet[group + (i >> 1)] >> (4 * (i & 1))) & 15, false);
        }
    }

    static void DecodeMs(ReadOnlySpan<byte> packet, int channels, ReadOnlySpan<byte> table, Span<short> output)
    {
        ReadOnlySpan<short> standard = [256,0,512,-256,0,0,192,64,240,0,460,-208,392,-232];
        Span<Microsoft> states = stackalloc Microsoft[2];
        for (int c = 0; c < channels; c++)
        {
            ref var state = ref states[c];
            int i = packet[c];
            if (i >= (table.IsEmpty ? standard.Length / 2 : table.Length / 4))
                throw new InvalidDataException("Microsoft ADPCM predictor index.");
            state.A = table.IsEmpty ? standard[2*i] : BinaryPrimitives.ReadInt16LittleEndian(table[(4*i)..]);
            state.B = table.IsEmpty ? standard[2*i+1] : BinaryPrimitives.ReadInt16LittleEndian(table[(4*i+2)..]);
            state.Delta = BinaryPrimitives.ReadUInt16LittleEndian(packet[(channels + c*2)..]);
            state.Last = BinaryPrimitives.ReadInt16LittleEndian(packet[(3*channels + c*2)..]);
            state.Previous = BinaryPrimitives.ReadInt16LittleEndian(packet[(5*channels + c*2)..]);
            output[c] = (short)state.Previous;
            if (c + channels < output.Length) output[c + channels] = (short)state.Last;
        }
        int p = 2 * channels;
        foreach (byte value in packet[(7*channels)..])
        {
            if (p >= output.Length) break;
            output[p++] = states[0].Next(value >> 4);
            if (p < output.Length) output[p++] = states[channels - 1].Next(value & 15);
        }
    }
}
