namespace FreeSlate.Xlsx.Model.Storage;

/// <summary>
/// The packing of a dictionary's texts ([MS-XLDM] 2.7.4): Huffman's codes for bytes, of 2 to 15 bits. The file has only how long each byte's
/// code is; the codes follow from it, the shorter ones first and of equally long ones that of the smaller byte.
/// </summary>
sealed class Huffman
{
    /// <summary>The lengths of the codes of all 256 bytes, two in a byte.</summary>
    public const int AlphabetSize = 128;

    const int Longest = 15;

    // For each length of a code the first one of it, where its bytes begin among those sorted by their codes, and how many there are.
    readonly int[] first = new int[Longest + 1], start = new int[Longest + 1], count = new int[Longest + 1];
    readonly byte[] symbols;

    public Huffman(ReadOnlySpan<byte> alphabet)
    {
        var lengths = new byte[256];
        for (var i = 0; i < alphabet.Length; i++)
            (lengths[2 * i], lengths[2 * i + 1]) = ((byte)(alphabet[i] & 15), (byte)(alphabet[i] >> 4));
        foreach (var length in lengths)
            count[length]++;
        count[0] = 0;
        symbols = new byte[256];
        int code = 0, place = 0;
        for (var length = 1; length <= Longest; length++)
        {
            code <<= 1;
            (first[length], start[length]) = (code, place);
            code += count[length];
            if (code > 1 << length)
                throw Dictionaries.Damaged();
            for (var symbol = 0; symbol < 256; symbol++)
            {
                if (lengths[symbol] == length)
                    symbols[place++] = (byte)symbol;
            }
        }
    }

    /// <summary>
    /// The text between two places of a stream of bits, which run from the highest to the lowest through numbers of 16 bits (whose lower byte
    /// stands first). Of characters that share their upper byte only the lower ones are in it.
    /// </summary>
    public string Read(ReadOnlySpan<byte> stream, uint from, uint to, int upper)
    {
        var bytes = new List<byte>();
        for (var at = from; at < to;)
        {
            int code = 0, length = 0;
            while (true)
            {
                if (at >= to || ++length > Longest)
                    throw Dictionaries.Damaged();
                code = code << 1 | stream[(int)(at >> 3) ^ 1] >> (int)(7 - (at & 7)) & 1;
                at++;
                if (code - first[length] < count[length])
                    break;
            }
            bytes.Add(symbols[start[length] + code - first[length]]);
        }
        return upper < 0 ? System.Text.Encoding.Unicode.GetString([.. bytes]) : string.Create(bytes.Count, (bytes, upper), static (to, from) =>
        {
            for (var i = 0; i < to.Length; i++)
                to[i] = (char)(from.upper << 8 | from.bytes[i]);
        });
    }
}
