using System.Buffers.Binary;

namespace FreeSlate.Xlsx.Model.Storage;

/// <summary>
/// The checksum behind each file of a model ([MS-XLDM] 2.1.2.2.1.1): a cyclic one with the polynomial 0x04C11DB7, highest bit first, begun
/// with all bits set. The specification does not say that the result is inverted at the end; the files Excel writes are.
/// </summary>
static class Checksum
{
    const uint Polynomial = 0x04C11DB7;

    /// <summary>For each byte what it adds when 0 to 7 other bytes follow it.</summary>
    static readonly uint[][] Tables = Build();

    static uint[][] Build()
    {
        var tables = new uint[8][];
        tables[0] = new uint[256];
        for (var value = 0u; value < 256; value++)
        {
            var rest = value << 24;
            for (var bit = 0; bit < 8; bit++)
                rest = (rest & 0x80000000) != 0 ? rest << 1 ^ Polynomial : rest << 1;
            tables[0][value] = rest;
        }
        for (var behind = 1; behind < 8; behind++)
        {
            tables[behind] = new uint[256];
            for (var value = 0; value < 256; value++)
                tables[behind][value] = tables[behind - 1][value] << 8 ^ tables[0][tables[behind - 1][value] >> 24];
        }
        return tables;
    }

    public static uint Of(ReadOnlySpan<byte> bytes)
    {
        var rest = uint.MaxValue;
        var tables = Tables;
        while (bytes.Length >= 8)
        {
            var first = rest ^ BinaryPrimitives.ReadUInt32BigEndian(bytes);
            rest = tables[7][first >> 24] ^ tables[6][first >> 16 & 0xFF] ^ tables[5][first >> 8 & 0xFF] ^ tables[4][first & 0xFF]
                   ^ tables[3][bytes[4]] ^ tables[2][bytes[5]] ^ tables[1][bytes[6]] ^ tables[0][bytes[7]];
            bytes = bytes[8..];
        }
        foreach (var value in bytes)
            rest = rest << 8 ^ tables[0][rest >> 24 ^ value];
        return ~rest;
    }
}
