using System.Buffers.Binary;
using System.Runtime.InteropServices;
using System.Text;

namespace FreeSlate.Xlsx.Model.Storage;

static partial class Dictionaries
{
    /// <summary>How many characters a page of texts holds at most, the zeros behind them counted.</summary>
    const int PageSize = 1 << 19;

    /// <summary>What a dictionary says of its texts (DictionaryFlags): that they are hashed and kept on pages; that they are bytes in Base64.</summary>
    const int Pages = 3, Binaries = 0x100;

    /// <summary>
    /// Writes the dictionary of a column: its values in the order of their numbers, from 3 on. A column without a value has a dictionary without a file.
    /// </summary>
    public static (byte[]? File, StorageObject Description) Write(string name, ModelType type, ReadOnlySpan<ModelValue> values, bool hasBlanks)
    {
        var kind = type switch { ModelType.Text or ModelType.Binary => Texts, ModelType.DecimalNumber or ModelType.Date => Real, _ => Whole };
        var small = kind == Whole;
        foreach (var value in values)
            small &= value.Whole == (int)value.Whole;

        var description = new StorageObject($"XMHashDataDictionary<{kind switch { Texts => "XM_String", Real => "XM_Real", _ => "XM_Long" }}>", values.IsEmpty ? "" : name)
            .Int("DataVersion", 0).Int("LastId", ColumnNumbers.Blank + values.Length).Put("Nullable", hasBlanks).Put("Unique", false);
        if (kind == Texts)
            description.Long("DictionaryFlags", type == ModelType.Binary ? Pages | Binaries : Pages);
        else if (kind == Whole)
            description.Put("OperatingOn32", small);
        if (values.IsEmpty)
            return (null, description);

        using var file = new MemoryStream();
        using var writer = new BinaryWriter(file, Encoding.Unicode);
        writer.Write(kind);
        // The index over the values is made when the file is read; here it says how: which function, the size of an entry and of the 64 bytes of
        // a bin, how many entries these hold, and that there are none.
        writer.Write(kind != Texts ? -1 : type == ModelType.Binary ? 2 : 0);
        var size = kind == Texts || small ? 4 : 8;
        writer.Write(kind == Texts || small ? 8 : 16);
        writer.Write(64);
        writer.Write(kind == Texts || small ? 6 : 3);
        writer.Write(-1L);
        if (kind == Texts)
        {
            var texts = new string[values.Length];
            for (var i = 0; i < texts.Length; i++)
                texts[i] = type == ModelType.Binary ? Lines(values[i].Bytes) : values[i].Text;
            WriteTexts(writer, texts);
        }
        else
        {
            writer.Write((long)values.Length);
            writer.Write(size);
            foreach (var value in values)
            {
                if (kind == Real)
                    writer.Write(value.Number);
                else if (small)
                    writer.Write((int)value.Whole);
                else
                    writer.Write(value.Whole);
            }
        }
        writer.Flush();
        return (file.ToArray(), description);
    }

    /// <summary>Bytes as the engine keeps them: Base64 in lines of 76 characters, each with a blank and a line feed behind it.</summary>
    static string Lines(ReadOnlySpan<byte> bytes)
    {
        const int width = 76;
        var text = Convert.ToBase64String(bytes);
        var result = new StringBuilder(text.Length + text.Length / width * 2 + 2);
        for (var at = 0; at < text.Length; at += width)
            result.Append(text, at, Math.Min(width, text.Length - at)).Append(" \n");
        return result.ToString();
    }

    static void WriteTexts(BinaryWriter to, string[] texts)
    {
        // Which texts stand on which page: a text longer than a page has one of its own.
        var pages = new List<(int First, int Count, long Characters)>();
        var longest = 0;
        for (var i = 0; i < texts.Length; i++)
        {
            longest = Math.Max(longest, texts[i].Length);
            if (pages.Count > 0 && pages[^1] is var (first, count, characters) && characters + texts[i].Length + 1 <= PageSize)
                pages[^1] = (first, count + 1, characters + texts[i].Length + 1);
            else
                pages.Add((i, 1, texts[i].Length + 1));
        }

        to.Write((long)texts.Length);
        to.Write((byte)1); // that pages may be packed; these are not, as the file as a whole is
        to.Write((long)longest);
        to.Write((long)pages.Count);
        foreach (var (first, count, characters) in pages)
        {
            to.Write(0L);
            var texts1 = texts.AsSpan(first, count);
            to.Write((byte)(texts1.Contains("") ? 1 : 0));
            to.Write((long)first);
            to.Write((long)count);
            to.Write((byte)0);
            to.Write(PageBegins);
            to.Write(0L); // no room is left
            to.Write(characters);
            to.Write(characters * 2);
            foreach (var text in texts1)
            {
                if (BitConverter.IsLittleEndian)
                    to.Write(MemoryMarshal.AsBytes(text.AsSpan()));
                else
                    to.Write(Encoding.Unicode.GetBytes(text));
                to.Write((short)0);
            }
            to.Write(PageEnds);
        }
        // Where each text stands: the place of its first character, and its page.
        to.Write((long)texts.Length);
        to.Write(8);
        for (var page = 0; page < pages.Count; page++)
        {
            var at = 0;
            foreach (var text in texts.AsSpan(pages[page].First, pages[page].Count))
            {
                to.Write(at);
                to.Write(page);
                at += text.Length + 1;
            }
        }
    }
}
