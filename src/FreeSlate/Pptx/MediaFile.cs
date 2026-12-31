using System.Buffers.Binary;

namespace FreeSlate.Pptx;

/// <summary>
/// What a presentation says of a film or a sound it takes in, read from the file's own first pieces: its kind, how large the film's pictures are, how long it lasts. Nothing is decoded.
/// </summary>
/// <param name="Extension">The ending its part gets.</param>
/// <param name="Width">The width of the pictures in pixels as they are shown; 0 where the file does not say.</param>
/// <param name="Seconds">How long it lasts; null where the file does not say.</param>
sealed record MediaFile(string Extension, string ContentType, bool IsVideo, int Width = 0, int Height = 0, double? Seconds = null)
{
    /// <summary>Reads a file; null for one of a kind PowerPoint does not list among those it plays.</summary>
    /// <param name="video">Whether it is taken as a film: some containers hold either.</param>
    public static MediaFile? Read(byte[] bytes, bool video)
    {
        ReadOnlySpan<byte> data = bytes;
        if (data.Length < 16)
            return null;
        if (data[4..].StartsWith("ftyp"u8) || data[4..].StartsWith("moov"u8) || data[4..].StartsWith("mdat"u8) || data[4..].StartsWith("wide"u8) || data[4..].StartsWith("free"u8))
            return Boxes(data, video);
        if (data.StartsWith("RIFF"u8) && data[8..].StartsWith("AVI "u8))
        {
            // RIFF, AVI, LIST hdrl, and in it the main header first (avih): how long a picture stands, how many there are, how large they are.
            if (data.Length < 72 || !data[24..].StartsWith("avih"u8))
                return new(".avi", "video/avi", true);
            uint Number(ReadOnlySpan<byte> all, int at) => BinaryPrimitives.ReadUInt32LittleEndian(all[(32 + at)..]);
            return new(".avi", "video/avi", true, Side(Number(data, 32)), Side(Number(data, 36)), Length(Number(data, 0) / 1e6 * Number(data, 16)));
        }
        if (data.StartsWith("RIFF"u8) && data[8..].StartsWith("WAVE"u8))
            return new(".wav", "audio/x-wav", false, Seconds: Wave(data));
        if (data.StartsWith((ReadOnlySpan<byte>)[0x30, 0x26, 0xB2, 0x75, 0x8E, 0x66, 0xCF, 0x11]))
            return Windows(data, video);
        if (data.StartsWith((ReadOnlySpan<byte>)[0, 0, 1, 0xBA]) || data.StartsWith((ReadOnlySpan<byte>)[0, 0, 1, 0xB3]))
        {
            var at = data[..Math.Min(data.Length, 1 << 20)].IndexOf((ReadOnlySpan<byte>)[0, 0, 1, 0xB3]);
            return at < 0 || at + 7 >= data.Length ? new(".mpg", "video/mpeg", true) : new(".mpg", "video/mpeg", true, data[at + 4] << 4 | data[at + 5] >> 4, (data[at + 5] & 15) << 8 | data[at + 6]);
        }
        if (data.StartsWith("ID3"u8) || data[0] == 0xFF && (data[1] & 0xE6) == 0xE2)
            return new(".mp3", "audio/mpeg", false, Seconds: Layer3(data));
        if (data.StartsWith("FORM"u8) && (data[8..].StartsWith("AIFF"u8) || data[8..].StartsWith("AIFC"u8)))
            return new(".aiff", "audio/x-aiff", false);
        if (data.StartsWith("MThd"u8))
            return new(".mid", "audio/mid", false);
        return data.StartsWith(".snd"u8) ? new(".au", "audio/basic", false) : null;
    }

    static int Side(uint pixels) => pixels is > 0 and <= 32768 ? (int)pixels : 0;

    static double? Length(double seconds) => seconds is > 0 and < 1e7 ? seconds : null;

    /// <summary>The containers of MP4 and QuickTime: boxes in boxes, the movie's own (moov) with its clock (mvhd) and its tracks (ISO/IEC 14496-12, 8.2 and 8.3).</summary>
    static MediaFile Boxes(ReadOnlySpan<byte> data, bool video)
    {
        var quick = !data[4..].StartsWith("ftyp"u8) || data[8..].StartsWith("qt  "u8);
        var (width, height, seconds) = (0, 0, (double?)null);
        if (Inner(data, "moov"u8, 0) is var movie && !movie.IsEmpty)
        {
            if (Inner(movie, "mvhd"u8, 0) is { Length: >= 20 } clock)
            {
                var large = clock[0] == 1 && clock.Length >= 32;
                var scale = BinaryPrimitives.ReadUInt32BigEndian(clock[(large ? 20 : 12)..]);
                double length = large ? BinaryPrimitives.ReadUInt64BigEndian(clock[24..]) : BinaryPrimitives.ReadUInt32BigEndian(clock[16..]);
                seconds = scale > 0 ? Length(length / scale) : null;
            }
            for (var number = 0; number < 64 && Inner(movie, "trak"u8, number) is var track && !track.IsEmpty; number++)
            {
                var head = Inner(track, "tkhd"u8, 0);
                var more = head.Length > 0 && head[0] == 1 ? 12 : 0;
                if (head.Length < 84 + more)
                    continue;
                int Number(ReadOnlySpan<byte> all, int at) => BinaryPrimitives.ReadInt32BigEndian(all[(at + more)..]);
                var (wide, high) = (Side((uint)Number(head, 76) >> 16), Side((uint)Number(head, 80) >> 16));
                if (wide == 0 || high == 0)
                    continue;
                // A film taken with the camera held upright says so by a quarter turn.
                (width, height) = Number(head, 40) == 0 && Number(head, 56) == 0 ? (high, wide) : (wide, high);
                break;
            }
        }
        return video ? new(quick ? ".mov" : ".mp4", quick ? "video/quicktime" : "video/mp4", true, width, height, seconds) : new(".m4a", "audio/mp4", false, Seconds: seconds);
    }

    /// <summary>What the numbered box of a kind holds among those that follow one another in some bytes; nothing where there is none.</summary>
    static ReadOnlySpan<byte> Inner(ReadOnlySpan<byte> data, ReadOnlySpan<byte> kind, int number)
    {
        for (var left = 100_000; data.Length >= 8 && left > 0; left--)
        {
            long size = BinaryPrimitives.ReadUInt32BigEndian(data);
            var head = 8;
            if (size == 1 && data.Length >= 16)
                (size, head) = (BinaryPrimitives.ReadInt64BigEndian(data[8..]), 16);
            else if (size == 0)
                size = data.Length;
            if (size < head)
                return default;
            var whole = data[..(int)Math.Min(size, data.Length)];
            if (data[4..].StartsWith(kind) && number-- == 0)
                return whole[head..];
            data = data[whole.Length..];
        }
        return default;
    }

    static double? Wave(ReadOnlySpan<byte> data)
    {
        uint rate = 0;
        for (var at = 12L; at + 8 <= data.Length;)
        {
            var piece = data[(int)at..];
            var size = BinaryPrimitives.ReadUInt32LittleEndian(piece[4..]);
            if (piece.StartsWith("fmt "u8) && piece.Length >= 20)
                rate = BinaryPrimitives.ReadUInt32LittleEndian(piece[16..]);
            else if (piece.StartsWith("data"u8))
                return rate > 0 ? Length((double)size / rate) : null;
            at += 8 + size + (size & 1);
        }
        return null;
    }

    /// <summary>Windows Media (Advanced Systems Format, Microsoft's published specification, sections 3.2 and 3.3): the length less the time played ahead, the pictures of the stream of films.</summary>
    static MediaFile Windows(ReadOnlySpan<byte> data, bool video)
    {
        var (width, height, seconds) = (0, 0, (double?)null);
        for (var (at, left) = (30L, 10_000); at + 24 <= data.Length && left > 0; left--)
        {
            var piece = data[(int)at..];
            var size = BinaryPrimitives.ReadInt64LittleEndian(piece[16..]);
            if (size < 24)
                break;
            if (piece.StartsWith((ReadOnlySpan<byte>)[0xA1, 0xDC, 0xAB, 0x8C, 0x47, 0xA9, 0xCF, 0x11]) && piece.Length >= 88)
                seconds = Length(BinaryPrimitives.ReadInt64LittleEndian(piece[64..]) / 1e7 - BinaryPrimitives.ReadInt64LittleEndian(piece[80..]) / 1e3);
            else if (piece.StartsWith((ReadOnlySpan<byte>)[0x91, 0x07, 0xDC, 0xB7, 0xB7, 0xA9, 0xCF, 0x11]) && piece.Length >= 86 && piece[24..].StartsWith((ReadOnlySpan<byte>)[0xC0, 0xEF, 0x19, 0xBC, 0x4D, 0x5B, 0xCF, 0x11]))
                (width, height) = (Side(BinaryPrimitives.ReadUInt32LittleEndian(piece[78..])), Side(BinaryPrimitives.ReadUInt32LittleEndian(piece[82..])));
            if (size > data.Length)
                break;
            at += size;
        }
        return video ? new(".wmv", "video/x-ms-wmv", true, width, height, seconds) : new(".wma", "audio/x-ms-wma", false, Seconds: seconds);
    }

    static readonly int[] Rates1 = [0, 32, 40, 48, 56, 64, 80, 96, 112, 128, 160, 192, 224, 256, 320], Rates2 = [0, 8, 16, 24, 32, 40, 48, 56, 64, 80, 96, 112, 128, 144, 160];

    /// <summary>MPEG audio, layer 3 (ISO/IEC 11172-3, 2.4.2.3): by the number of frames the first one tells of, else as long as its rate lasts.</summary>
    static double? Layer3(ReadOnlySpan<byte> data)
    {
        var at = data.StartsWith("ID3"u8) && data.Length > 10 ? 10 + (data[6] << 21 | data[7] << 14 | data[8] << 7 | data[9]) : 0;
        for (var left = 1 << 16; at >= 0 && at + 200 < data.Length && left > 0; at++, left--)
        {
            if (data[at] != 0xFF || (data[at + 1] & 0xE6) != 0xE2)
                continue;
            var version = data[at + 1] >> 3 & 3;
            var (rate, samples) = (data[at + 2] >> 4, data[at + 2] >> 2 & 3);
            if (version == 1 || rate is 0 or 15 || samples == 3)
                continue;
            var first = version == 3;
            var frequency = new[] { 44100, 48000, 32000 }[samples] / (first ? 1 : version == 2 ? 2 : 4);
            var frame = data[at..Math.Min(data.Length, at + 200)];
            var told = frame.IndexOf("Xing"u8) is >= 0 and var x ? x : frame.IndexOf("Info"u8);
            if (told >= 0 && told + 12 <= frame.Length && (frame[told + 7] & 1) != 0)
                return Length(BinaryPrimitives.ReadUInt32BigEndian(frame[(told + 8)..]) * (first ? 1152.0 : 576.0) / frequency);
            return Length((data.Length - at) * 8.0 / ((first ? Rates1 : Rates2)[rate] * 1000));
        }
        return null;
    }
}
