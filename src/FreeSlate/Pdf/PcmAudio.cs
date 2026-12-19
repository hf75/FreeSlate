using System.Buffers.Binary;
using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Interleaved 16-bit samples in channel order. Rate is per channel.
/// No file or device is opened when probing or converting audio.</summary>
public sealed class PdfPcmAudio
{
    internal const int SampleLimit = 32 * 1024 * 1024;
    public double Rate { get; }
    public int Channels { get; }
    public ReadOnlyMemory<short> Samples { get; }
    public int Frames => Samples.Length / Channels;
    public double Seconds => Frames / Rate;

    internal PdfPcmAudio(double rate, int channels, short[] samples)
    {
        if (!double.IsFinite(rate) || rate <= 0 || channels <= 0 || samples.Length % channels != 0)
            throw new InvalidDataException("Invalid audio layout.");
        if (rate > 768000 || channels > 32 || samples.Length > SampleLimit)
            throw new NotSupportedException("Audio format or size limit.");
        (Rate, Channels, Samples) = (rate, channels, samples);
    }

    /// <summary>Read a self-describing RIFF/RIFX WAVE, AIFF, AIFF-C or AU sound
    /// supplied explicitly by the caller, including data provided for an external F.</summary>
    public static PdfPcmAudio Decode(ReadOnlySpan<byte> data) => AudioFile.Read(data);

    /// <summary>Select the frames whose start time is at or after start and strictly
    /// before end. Both positions count seconds from the beginning of the sound.</summary>
    public PdfPcmAudio Section(double start, double end)
    {
        if (!double.IsFinite(start) || !double.IsFinite(end) || start < 0 || end < start || start > Seconds)
            throw new ArgumentOutOfRangeException(nameof(start));
        int Frame(double t)
        {
            double sample = Math.Min(Frames, t * Rate);
            // Stabilize an exact sample index after a seconds round trip.
            if (Math.Abs(sample - Math.Round(sample)) < 1e-8) return (int)Math.Round(sample);
            return (int)Math.Ceiling(sample);
        }
        int first = Frame(start), last = Frame(end);
        return new(Rate, Channels, Samples.Slice(first * Channels, (last - first) * Channels).ToArray());
    }

    /// <summary>Adapt PCM to an explicit host format. Preserve channel order,
    /// average to mono, or combine alternating channels for stereo. PDF Sound
    /// does not supply speaker assignments for layouts wider than stereo.</summary>
    public PdfPcmAudio ForPlayback(int sampleRate, int channels)
    {
        if (sampleRate is < 1 or > 768000) throw new ArgumentOutOfRangeException(nameof(sampleRate));
        if (channels != Channels && channels is not (1 or 2))
            throw new ArgumentOutOfRangeException(nameof(channels));
        if (sampleRate == Rate && channels == Channels) return this;
        double length = Math.Round(Frames * (double)sampleRate / Rate);
        if (length * channels > SampleLimit) throw new NotSupportedException("Resampled sound size limit.");
        int frames = (int)length;
        if (Frames != 0 && frames == 0) frames = 1;
        var samples = Samples.Span;
        if (channels != Channels)
        {
            if (Frames * channels > SampleLimit) throw new NotSupportedException("Mixed sound size limit.");
            var mixed = new short[Frames * channels];
            for (int i = 0; i < Frames; i++)
                for (int c = 0; c < channels; c++)
                {
                    int sum = 0, count = 0;
                    for (int k = c % Channels; k < Channels; k += channels)
                    {
                        sum += samples[i * Channels + k];
                        count++;
                    }
                    mixed[i * channels + c] = (short)Math.Round((double)sum / count);
                }
            if (sampleRate == Rate) return new(sampleRate,channels,mixed);
            samples = mixed;
        }
        var result = new short[frames * channels];
        for (int i = 0; i < frames; i++)
        {
            if (sampleRate > Rate)
            {
                double source = Math.Min(Frames - 1, i * Rate / sampleRate);
                int a = (int)source, b = Math.Min(a + 1, Frames - 1);
                for (int c = 0; c < channels; c++)
                {
                    int x = samples[a * channels + c], y = samples[b * channels + c];
                    result[i * channels + c] = (short)Math.Round(x + (y - x) * (source - a));
                }
                continue;
            }
            // Average the complete interval covered by each output frame.
            // Account for fractional source frames at both boundaries.
            double start = i * (double)Frames / frames, end = (i + 1d) * Frames / frames;
            for (int c = 0; c < channels; c++)
            {
                double total = 0;
                for (int k = (int)start; k < end; k++)
                    total += (Math.Min(k + 1, end) - Math.Max(k, start)) * samples[k * channels + c];
                result[i * channels + c] = (short)Math.Round(total / (end - start));
            }
        }
        return new(sampleRate,channels,result);
    }

    /// <summary>Serialize to little-endian PCM. WAVE needs an integral sample rate.
    /// For fractional input rates, resample at the nearest integral rate. More than
    /// two channels use WAVEFORMATEXTENSIBLE with unspecified speaker assignments.</summary>
    public byte[] ToWave()
    {
        int rate = Math.Max(1, (int)Math.Round(Rate));
        if (Rate != rate) return ForPlayback(rate,Channels).ToWave();
        int count = Samples.Length;
        bool extended = Channels > 2;
        int offset = extended ? 68 : 44;
        var bytes = new byte[offset + 2 * count];
        using (var header = new BinaryWriter(new MemoryStream(bytes), Encoding.ASCII))
        {
            header.Write("RIFF"u8);
            header.Write(bytes.Length - 8);
            header.Write("WAVEfmt "u8);
            header.Write(extended ? 40 : 16);
            header.Write((ushort)(extended ? 0xfffe : 1));
            header.Write((ushort)Channels);
            header.Write(rate);
            header.Write(rate * Channels * 2);
            header.Write((ushort)(Channels * 2));
            header.Write((ushort)16);
            if (extended)
            {
                header.Write((ushort)22);
                header.Write((ushort)16);
                header.Write(0);
                header.Write(new Guid("00000001-0000-0010-8000-00aa00389b71").ToByteArray());
            }
            header.Write("data"u8);
            header.Write(count * 2);
        }
        var values = Samples.Span;
        if (BitConverter.IsLittleEndian)
        {
            System.Runtime.InteropServices.MemoryMarshal.AsBytes(values).CopyTo(bytes.AsSpan(offset));
            return bytes;
        }
        for (int i = 0; i < count; i++)
            BinaryPrimitives.WriteInt16LittleEndian(bytes.AsSpan(offset + 2*i),values[i]);
        return bytes;
    }
}
