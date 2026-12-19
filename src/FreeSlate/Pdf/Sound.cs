using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    /// <summary>Convert one embedded Sound stream to an interleaved 16-bit PCM RIFF/WAVE file.
    /// No audio device is opened. Returned bytes include the WAVE header.</summary>
    public byte[] ReadSoundWave(int index, int asset = 0) => ReadAudio(index, asset).ToWave();

    /// <summary>Decode a local Sound object or a self-describing audio asset.
    /// No resolver is called for external content. Extraction permission is required.</summary>
    public PdfPcmAudio ReadAudio(int index, int asset = 0)
    {
        CheckExtraction();
        var stream = MediaStream(index, asset);
        CheckMediaGrant(stream);
        // 13.3. F identifies a self-describing audio file. The PDF
        // stream's R, E and channel defaults describe only inline PCM.
        if (file.ExternalData(stream) || Media[index].Type is not ("Sound" or "SoundAction"))
            return PdfPcmAudio.Decode(DecodeMedia(stream));
        if (file.Resolve(stream.Get("R")) is not double rate || rate <= 0 || !double.IsFinite(rate))
            throw new InvalidDataException("Invalid PDF sound sampling rate.");
        if (rate > 768000) throw new NotSupportedException("PDF sound sampling rate limit.");
        int Integer(string key, int fallback, int limit)
        {
            if (file.Resolve(stream.Get(key)) is not { } entry) return fallback;
            if (entry is not double value || !file.IntegerValue(entry,1))
                throw new InvalidDataException("Invalid PDF sound parameter.");
            if (value > limit) throw new NotSupportedException("PDF sound channel or sample width limit.");
            return (int)value;
        }
        int channels = Integer("C", 1, 32), bits = Integer("B", 8, 32);
        var encoding = file.Resolve(stream.Get("E")) ?? "Raw";
        if (encoding is not ("Raw" or "Signed" or "muLaw" or "ALaw"))
            throw new InvalidDataException("Unknown PDF sound encoding.");
        if (encoding is "muLaw" or "ALaw" && bits != 8) throw new InvalidDataException("G.711 requires 8-bit PDF sound samples.");
        if (file.Resolve(stream.Get("CO")) is { } compression)
        {
            // Table 294 / 305 defines no compression names or parameters.
            // These are explicit local extensions, never a guess at raw PCM.
            if (compression is not string codec) throw new InvalidDataException("Invalid PDF sound compression name.");
            if (codec is not ("WAVE" or "AIFF" or "AIFC" or "AU" or "ima4" or "IMA_ADPCM" or "MS_ADPCM"))
                throw new NotSupportedException("Unregistered PDF sound compression.");
            var cp = file.Resolve(stream.Get("CP"));
            if (codec == "ima4" && cp == null)
                return Adpcm.Apple(DecodeMedia(stream), channels, rate);
            if (codec is "IMA_ADPCM" or "MS_ADPCM")
            {
                if (cp is not Dict { Stream: null, Count: 1 } parameters ||
                    file.Resolve(parameters.Get("BlockAlign")) is not double block ||
                    block is < 1 or > 65535 || block != Math.Truncate(block))
                    throw new InvalidDataException("Expected a PDF sound BlockAlign parameter.");
                return Adpcm.Wave(DecodeMedia(stream), channels, rate, (int)block, codec == "MS_ADPCM");
            }
            if (cp != null) throw new NotSupportedException("Unsupported PDF sound compression parameters.");
            var supplied = AudioFile.Read(DecodeMedia(stream), codec);
            if (rate != supplied.Rate || channels != supplied.Channels)
                throw new InvalidDataException("Inconsistent PDF sound envelope.");
            return supplied;
        }
        if (file.Resolve(stream.Get("CP")) != null)
            throw new InvalidDataException("Sound compression parameters without a compression name.");
        var input = DecodeMedia(stream);
        long frames = input.LongLength * 8 / (bits * channels);
        if (input.LongLength * 8 - frames * bits * channels >= 8)
            throw new InvalidDataException("Incomplete PDF sound frame.");
        if (frames * channels > PdfPcmAudio.SampleLimit) throw new NotSupportedException("Decoded PDF sound size limit.");
        int samples = checked((int)(frames * channels));
        var values = new short[samples];

        // 13.3. Samples are packed MSB-first across byte boundaries. Raw has
        // its zero at midscale. Signed is two's complement at the declared B.
        int pos = 0, available = 0;
        ulong buffer = 0;
        for (int i = 0; i < samples; i++)
        {
            while (available < bits)
            {
                buffer = (buffer << 8) | input[pos++];
                available += 8;
            }
            available -= bits;
            uint value = (uint)((buffer >> available) & ((1UL << bits) - 1));
            int pcm = encoding switch
            {
                "muLaw" => MuLaw((int)value),
                "ALaw" => ALaw((int)value),
                "Raw" => unchecked((int)((value << (32 - bits)) ^ 0x80000000u)) >> 16,
                _ => unchecked((int)(value << (32 - bits))) >> 16
            };
            values[i] = (short)pcm;
        }
        return new(rate, channels, values);
    }

    // ITU-T G.711. Undo the transmitted bit masks before expanding the segment.
    internal static int MuLaw(int sample)
    {
        int code = sample ^ 0xff;
        int magnitude = (((code & 15) * 8 + 132) << ((code >> 4) & 7)) - 132;
        return (code & 128) == 0 ? magnitude : -magnitude;
    }

    internal static int ALaw(int sample)
    {
        int code = sample ^ 0x55;
        int segment = (code >> 4) & 7;
        int magnitude = (code & 15) * 16 + 8;
        if (segment > 0) magnitude = (magnitude + 256) << (segment - 1);
        return (code & 128) == 0 ? -magnitude : magnitude;
    }
}
