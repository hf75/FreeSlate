using System.Buffers.Binary;
using System.Runtime.InteropServices;

namespace FreeSlate.Text;

/// <summary>
/// Fonts cut down to the glyphs a document draws, by HarfBuzz's subsetter in the native library HarfBuzzSharp loads
/// (which HarfBuzzSharp itself does not wrap): every glyph keeps its id, those not drawn are left empty, the characters
/// given keep their mappings to the glyphs, and hinting and the font's names stay. A face of a collection (.ttc) comes
/// out as a font of its own, and so does an instance of a variable font.
/// </summary>
public static class FontSubset
{
    const string Library = "libHarfBuzzSharp";

    /// <summary>HB_SUBSET_FLAGS_RETAIN_GIDS and HB_SUBSET_FLAGS_NOTDEF_OUTLINE.</summary>
    const uint RetainGids = 0x2, NotdefOutline = 0x40;

    [DllImport(Library, CallingConvention = CallingConvention.Cdecl)]
    static extern IntPtr hb_subset_input_create_or_fail();

    [DllImport(Library, CallingConvention = CallingConvention.Cdecl)]
    static extern void hb_subset_input_destroy(IntPtr input);

    [DllImport(Library, CallingConvention = CallingConvention.Cdecl)]
    static extern IntPtr hb_subset_input_glyph_set(IntPtr input);

    [DllImport(Library, CallingConvention = CallingConvention.Cdecl)]
    static extern IntPtr hb_subset_input_unicode_set(IntPtr input);

    [DllImport(Library, CallingConvention = CallingConvention.Cdecl)]
    static extern void hb_subset_input_set_flags(IntPtr input, uint flags);

    [DllImport(Library, CallingConvention = CallingConvention.Cdecl)]
    static extern void hb_subset_input_keep_everything(IntPtr input);

    [DllImport(Library, CallingConvention = CallingConvention.Cdecl)]
    static extern int hb_subset_input_pin_all_axes_to_default(IntPtr input, IntPtr face);

    [DllImport(Library, CallingConvention = CallingConvention.Cdecl)]
    static extern int hb_subset_input_pin_axis_location(IntPtr input, IntPtr face, uint axis, float value);

    [DllImport(Library, CallingConvention = CallingConvention.Cdecl)]
    static extern IntPtr hb_subset_or_fail(IntPtr face, IntPtr input);

    [DllImport(Library, CallingConvention = CallingConvention.Cdecl)]
    static extern void hb_set_add(IntPtr set, uint codepoint);

    [DllImport(Library, CallingConvention = CallingConvention.Cdecl)]
    static extern IntPtr hb_face_reference_blob(IntPtr face);

    [DllImport(Library, CallingConvention = CallingConvention.Cdecl)]
    static extern void hb_face_destroy(IntPtr face);

    [DllImport(Library, CallingConvention = CallingConvention.Cdecl)]
    static extern IntPtr hb_blob_get_data(IntPtr blob, out uint length);

    [DllImport(Library, CallingConvention = CallingConvention.Cdecl)]
    static extern void hb_blob_destroy(IntPtr blob);

    /// <summary>
    /// The font of <paramref name="data"/> (face <paramref name="index"/> of a collection) with only
    /// <paramref name="glyphs"/> (and .notdef), the <paramref name="characters"/> mapped to theirs; of a variable font its
    /// default instance, which varies no more. Null where HarfBuzz cannot cut it down (a format it does not subset).
    /// </summary>
    /// <param name="signs">For a font of signs, which has codes of its own from U+F020 on, the characters that some of these are besides.</param>
    /// <param name="axes">The values of a variable font's axes at which its glyphs are drawn, the others at their default.</param>
    public static byte[]? Subset(byte[] data, int index, IEnumerable<uint> glyphs, IEnumerable<uint> characters, IReadOnlyDictionary<char, char>? signs = null,
        IEnumerable<(string Axis, float Value)>? axes = null) => Cut(Mapped(data, index, signs), index, (input, face) =>
    {
        var glyphSet = hb_subset_input_glyph_set(input);
        hb_set_add(glyphSet, 0);
        foreach (var glyph in glyphs)
            hb_set_add(glyphSet, glyph);
        var characterSet = hb_subset_input_unicode_set(input);
        foreach (var character in characters)
            hb_set_add(characterSet, character);
        hb_subset_input_set_flags(input, RetainGids | NotdefOutline);
        Settle(input, face, axes ?? []);
    });

    /// <summary>
    /// A font whose only mapping is one of signs (platform 3, encoding 0: Symbol, Wingdings), which HarfBuzz leaves out of a subset, with one of
    /// characters in its place: its codes, U+F020 to U+F0FF, and what some of them are besides. Other fonts as they are.
    /// </summary>
    static byte[] Mapped(byte[] data, int index, IReadOnlyDictionary<char, char>? signs)
    {
        var entry = Signs(data, index);
        if (entry < 0)
            return data;
        var pairs = new SortedDictionary<uint, uint>();
        using (var face = Face(data, index))
        using (var font = new HarfBuzzSharp.Font(face))
        {
            for (var code = '\uF020'; code <= '\uF0FF'; code++)
            {
                if (!font.TryGetGlyph(code, out var glyph) || glyph == 0)
                    continue;
                pairs[code] = glyph;
                if (signs != null && signs.TryGetValue(code, out var character))
                    pairs.TryAdd(character, glyph);
            }
        }
        if (pairs.Count == 0)
            return data;
        // One mapping, of platform 3 and encoding 10 in format 12: each character with its glyph. It stands behind the rest of the file.
        var start = (data.Length + 3) & ~3;
        var mapped = new byte[start + 28 + 12 * pairs.Count];
        data.CopyTo(mapped, 0);
        var map = mapped.AsSpan(start);
        BinaryPrimitives.WriteUInt16BigEndian(map[2..], 1);
        BinaryPrimitives.WriteUInt16BigEndian(map[4..], 3);
        BinaryPrimitives.WriteUInt16BigEndian(map[6..], 10);
        BinaryPrimitives.WriteUInt32BigEndian(map[8..], 12);
        BinaryPrimitives.WriteUInt16BigEndian(map[12..], 12);
        BinaryPrimitives.WriteUInt32BigEndian(map[16..], (uint)(16 + 12 * pairs.Count));
        BinaryPrimitives.WriteUInt32BigEndian(map[24..], (uint)pairs.Count);
        var group = map[28..];
        foreach (var (character, glyph) in pairs)
        {
            BinaryPrimitives.WriteUInt32BigEndian(group, character);
            BinaryPrimitives.WriteUInt32BigEndian(group[4..], character);
            BinaryPrimitives.WriteUInt32BigEndian(group[8..], glyph);
            group = group[12..];
        }
        BinaryPrimitives.WriteUInt32BigEndian(mapped.AsSpan(entry + 8), (uint)start);
        BinaryPrimitives.WriteUInt32BigEndian(mapped.AsSpan(entry + 12), (uint)(mapped.Length - start));
        return mapped;
    }

    /// <summary>Where the directory of a font names its mapping (cmap) that has nothing but signs; -1 for other fonts.</summary>
    static int Signs(ReadOnlySpan<byte> data, int index)
    {
        var start = data.StartsWith("ttcf"u8) && index >= 0 ? Number(data, 12 + 4L * index, 4) : 0;
        for (var table = 0; table < Number(data, start + 4, 2); table++)
        {
            var entry = start + 12 + 16L * table;
            if (Number(data, entry, 4) != 0x636D6170) // cmap
                continue;
            var (map, signs) = (Number(data, entry + 8, 4), false);
            for (var k = 0; k < Number(data, map + 2, 2); k++)
            {
                switch (Number(data, map + 4 + 8L * k, 2), Number(data, map + 6 + 8L * k, 2))
                {
                    case (3, 0):
                        signs = true;
                        break;
                    case (0, _) or (3, _):
                        return -1;
                }
            }
            return signs && entry + 16 <= data.Length ? (int)entry : -1;
        }
        return -1;
    }

    /// <summary>A number of so many bytes in a font, 0 beyond its end.</summary>
    static long Number(ReadOnlySpan<byte> data, long at, int size) => at < 0 || at + size > data.Length ? 0
        : size == 2 ? BinaryPrimitives.ReadUInt16BigEndian(data[(int)at..]) : BinaryPrimitives.ReadUInt32BigEndian(data[(int)at..]);

    /// <summary>
    /// An instance of the variable font of <paramref name="data"/> as a font of its own that varies no more: every glyph at its
    /// id with the shape it has where the axes stand at <paramref name="axes"/>, those not named at their defaults; null where
    /// HarfBuzz cannot make it.
    /// </summary>
    public static byte[]? Instance(byte[] data, int index, IEnumerable<(string Axis, float Value)> axes) => Cut(data, index, (input, face) =>
    {
        hb_subset_input_keep_everything(input);
        Settle(input, face, axes);
    });

    /// <summary>The font becomes one instance and varies no more.</summary>
    static void Settle(IntPtr input, IntPtr face, IEnumerable<(string Axis, float Value)> axes)
    {
        _ = hb_subset_input_pin_all_axes_to_default(input, face);
        foreach (var (axis, value) in axes)
        {
            if (axis.Length == 4)
                _ = hb_subset_input_pin_axis_location(input, face, (uint)(axis[0] << 24 | axis[1] << 16 | axis[2] << 8 | axis[3]), value);
        }
    }

    /// <summary>A font as HarfBuzz reads it, in native memory of its own, which goes with it (see FontData.NativeBlob).</summary>
    static HarfBuzzSharp.Face Face(byte[] data, int index)
    {
        var memory = Marshal.AllocHGlobal(Math.Max(1, data.Length));
        Marshal.Copy(data, 0, memory, data.Length);
        using var blob = new HarfBuzzSharp.Blob(memory, data.Length, HarfBuzzSharp.MemoryMode.ReadOnly, () => Marshal.FreeHGlobal(memory));
        return new HarfBuzzSharp.Face(blob, index);
    }

    /// <summary>What HarfBuzz's subsetter makes of a font as it is told, null where it makes nothing.</summary>
    static byte[]? Cut(byte[] data, int index, Action<IntPtr, IntPtr> tell)
    {
        using var face = Face(data, index);
        var input = hb_subset_input_create_or_fail();
        if (input == IntPtr.Zero)
            return null;
        try
        {
            tell(input, face.Handle);
            var subset = hb_subset_or_fail(face.Handle, input);
            if (subset == IntPtr.Zero)
                return null;
            try
            {
                var result = hb_face_reference_blob(subset);
                try
                {
                    var bytes = hb_blob_get_data(result, out var length);
                    if (bytes == IntPtr.Zero || length == 0)
                        return null;
                    var font = new byte[length];
                    Marshal.Copy(bytes, font, 0, (int)length);
                    return font;
                }
                finally
                {
                    hb_blob_destroy(result);
                }
            }
            finally
            {
                hb_face_destroy(subset);
            }
        }
        finally
        {
            hb_subset_input_destroy(input);
        }
    }
}
