using System.Buffers.Binary;
using System.Text;
using Microsoft.Win32.SafeHandles;

namespace FreeSlate.Fonts;

/// <summary>A font file with the family and style it declares; <see cref="Index"/> is the face's place in a collection (.ttc).</summary>
public sealed record FontFace(string Family, bool Bold, bool Italic, string Path, bool System, int Index = 0)
{
    /// <summary>The family's names in other languages (theme fonts are often given as 游ゴシック, 맑은 고딕 …).</summary>
    public IReadOnlyList<string> Aliases { get; init; } = [];

    /// <summary>The face's full and PostScript names (name IDs 4 and 6), by which browsers find it as a local font.</summary>
    public IReadOnlyList<string> FullNames { get; init; } = [];

    /// <summary>Whether the font names a typographic family of its own (name ID 16), which browsers group it by.</summary>
    public bool Typographic { get; init; }

    /// <summary>
    /// The font of a face that exists in memory only (a font embedded in the presentation, catalog: text.embeddedFonts),
    /// decoded when first needed; null for font files and for embedded fonts that are damaged.
    /// </summary>
    public Lazy<byte[]?>? Embedded { get; init; }

    /// <summary>
    /// The axis values of a named instance of a variable font, which Windows lists as a face of its own (see
    /// OpenTypeInfo.Instances); null for the face a font file declares.
    /// </summary>
    public IReadOnlyList<(string Axis, float Value)>? Variations { get; init; }

    /// <summary>The family the browser finds a named instance's font file by (see OpenTypeInfo.Instances); null for other faces.</summary>
    public string? Base { get; init; }

    public bool Matches(string family) =>
        Family.Equals(family, StringComparison.OrdinalIgnoreCase) || Aliases.Any(a => a.Equals(family, StringComparison.OrdinalIgnoreCase));
}

/// <summary>
/// Finds font files: installed fonts (the browser finds those by name) and Office cloud fonts such as Aptos,
/// which Office downloads to its own cache and which therefore have to be embedded (catalog: engine.fonts); with
/// <see cref="With"/> also the fonts a presentation embeds.
/// </summary>
public sealed class FontLocator
{
    public static FontLocator Default { get; } = new(SystemDirectories(), CloudDirectories()) { Computer = true };

    /// <summary>
    /// Whether the fonts are the computer's, its system's and those of Office's cache (<see cref="Default"/>, also with a
    /// document's embedded ones), rather than folders a program names.
    /// </summary>
    internal bool Computer { get; private init; }

    readonly Lazy<List<FontFace>> faces;
    readonly bool embeddedFirst;

    public FontLocator(IEnumerable<string> systemDirectories, IEnumerable<string> cloudDirectories)
    {
        var system = systemDirectories.ToList();
        var cloud = cloudDirectories.ToList();
        faces = new Lazy<List<FontFace>>(() => Scan(system, true).Concat(Scan(cloud, false)).ToList());
    }

    FontLocator(Lazy<List<FontFace>> faces, bool embeddedFirst)
    {
        this.faces = faces;
        this.embeddedFirst = embeddedFirst;
    }

    /// <summary>
    /// These fonts and a presentation's embedded ones (faces with <see cref="FontFace.Embedded"/>), which come after
    /// the installed fonts, as in PowerPoint, or before them with <paramref name="embeddedFirst"/> (as on a computer
    /// without those fonts).
    /// </summary>
    public FontLocator With(IReadOnlyCollection<FontFace> embedded, bool embeddedFirst = false) =>
        embedded.Count == 0 && !embeddedFirst ? this
            : new(new Lazy<List<FontFace>>(() => faces.Value.Concat(embedded).ToList()), embeddedFirst) { Computer = Computer };

    public bool IsInstalled(string family) => faces.Value.Any(f => f.System && f.Matches(family));

    /// <summary>
    /// The families systems draw text in whose font they lack, their own sans serif: Windows', Apple's, Android's and those
    /// of Linux's distributions, the free ones last (see SystemDefault).
    /// </summary>
    static readonly string[] SystemFamilies =
        ["Segoe UI", "Helvetica Neue", "Helvetica", "Roboto", "Noto Sans", "DejaVu Sans", "Liberation Sans", "Ubuntu", "Cantarell", "FreeSans", "Arial"];

    /// <summary>
    /// The family that stands in for a font the machine lacks where none of those a document asks for instead is there
    /// either (see Text.FontResolver): the system's own of the installed ones (see SystemFamilies), else the first
    /// installed family by name that has a regular face; null where none is installed (a browser whose host brought no
    /// fonts). No font comes with the engine for it (decision 5: first a system's own).
    /// </summary>
    public string? SystemDefault => systemDefault ??= SystemFamilies.FirstOrDefault(IsInstalled)
        ?? faces.Value.Where(f => f.System && !f.Bold && !f.Italic && f.Embedded == null).Select(f => f.Family).Order(StringComparer.OrdinalIgnoreCase).FirstOrDefault();

    string? systemDefault;

    // A PDF BaseFont may identify a single face by its PostScript name.
    // Keep family matching separate, including the caller's memory-first policy.
    internal IEnumerable<FontFace> NamedFaces(string name) =>
        faces.Value.Where(f => f.FullNames.Contains(name, StringComparer.Ordinal))
            .OrderBy(f => f.Embedded != null ? embeddedFirst ? -1 : 1 : f.System ? 0 : 2);

    /// <summary>All known faces of a family: installed ones first, then embedded ones, then cloud fonts.</summary>
    public IEnumerable<FontFace> Faces(string family) =>
        faces.Value.Where(f => f.Matches(family)).OrderBy(f => f.Embedded != null ? embeddedFirst ? -1 : 1 : f.System ? 0 : 2);

    /// <summary>
    /// Installed faces of a family that browsers do not find by its name, which the HTML names by their own (catalog:
    /// engine.fonts): fonts without a typographic family whose family name holds a weight or width, which Windows
    /// groups by the rest of the name (measured with Chrome: "Franklin Gothic Medium" drawn in Franklin Gothic Demi,
    /// "Franklin Gothic Demi", "Eras Medium ITC", "OCR A Extended", "Arial Rounded MT Bold" in Times New Roman,
    /// "Gill Sans MT Condensed" italic in Gill Sans MT Italic; each its own face by local()).
    /// </summary>
    public IEnumerable<FontFace> Pinned(string family) =>
        StyleWord.IsMatch(family) && faces.Value.Where(f => f.System && f.Matches(family)).ToList() is { Count: > 0 } found
            && found.All(f => !f.Typographic && f.FullNames.Count > 0) ? found : [];

    static readonly System.Text.RegularExpressions.Regex StyleWord = new(
        @"\b(Thin|Hairline|(Extra|Ultra|Semi|Demi)?Light|Book|Medium|Demi|(Demi|Semi|Extra|Ultra)?Bold|Black|Heavy|Cond|Condensed|Narrow|Extended|Expanded|Compressed)\b",
        System.Text.RegularExpressions.RegexOptions.IgnoreCase);

    /// <summary>
    /// Faces of a family the HTML has to carry: the presentation's embedded fonts, else fonts that are not installed but
    /// available as files.
    /// </summary>
    public IEnumerable<FontFace> Embeddable(string family)
    {
        var embedded = faces.Value.Where(f => f.Embedded != null && f.Matches(family)).ToList();
        if (embedded.Count > 0)
            return embedded;
        return IsInstalled(family) ? [] : faces.Value.Where(f => !f.System && f.Matches(family));
    }

    static IEnumerable<string> SystemDirectories()
    {
        if (OperatingSystem.IsWindows())
        {
            yield return Environment.GetFolderPath(Environment.SpecialFolder.Fonts);
            yield return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Microsoft", "Windows", "Fonts");
        }
        else if (OperatingSystem.IsMacOS() || OperatingSystem.IsMacCatalyst())
        {
            yield return "/Library/Fonts";
            yield return "/System/Library/Fonts";
            yield return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "Library", "Fonts");
        }
        else if (OperatingSystem.IsIOS() || OperatingSystem.IsTvOS())
            yield return "/System/Library/Fonts";
        else if (OperatingSystem.IsAndroid())
        {
            yield return "/system/fonts";
            yield return "/product/fonts";
        }
        else
        {
            // Linux, and a browser's virtual file system where its host writes the fonts it brings.
            yield return "/usr/share/fonts";
            yield return "/usr/local/share/fonts";
            yield return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), ".fonts");
            yield return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), ".local", "share", "fonts");
        }
    }

    static IEnumerable<string> CloudDirectories()
    {
        if (OperatingSystem.IsWindows())
            yield return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Microsoft", "FontCache", "4", "CloudFonts");
    }

    static IEnumerable<FontFace> Scan(List<string> directories, bool system)
    {
        foreach (var directory in directories.Where(Directory.Exists))
        {
            foreach (var file in Directory.EnumerateFiles(directory, "*.*", SearchOption.AllDirectories))
            {
                var extension = Path.GetExtension(file).ToLowerInvariant();
                if (extension is not (".ttf" or ".otf" or ".ttc"))
                    continue;
                List<FontFace> found = [];
                try { found = OpenTypeInfo.ReadAll(file, system); }
                catch (Exception e) when (e is IOException or UnauthorizedAccessException or ArgumentException) { }
                foreach (var face in found)
                    yield return face;
            }
        }
    }
}

/// <summary>
/// Reads family name and style from the name and OS/2 tables of a TrueType/OpenType file: only its directory and those
/// tables (with fvar and STAT), as every start looks at every font of the machine, hundreds of megabytes of them.
/// </summary>
static class OpenTypeInfo
{
    /// <summary>
    /// Every face of a font file: one, or each font of a collection (Cambria Math is the second of cambria.ttc), each with
    /// the named instances of a variable font after it (see Instances).
    /// </summary>
    public static List<FontFace> ReadAll(string path, bool system)
    {
        using var file = File.OpenHandle(path);
        var head = Bytes(file, 0, 12);
        if (head.Length == 12 && Encoding.ASCII.GetString(head, 0, 4) == "ttcf")
        {
            var offsets = Bytes(file, 12, BinaryPrimitives.ReadUInt32BigEndian(head.AsSpan(8)) * 4L);
            var faces = new List<FontFace>();
            for (var i = 0; (i + 1) * 4 <= offsets.Length; i++)
                faces.AddRange(Read(file, path, system, BinaryPrimitives.ReadUInt32BigEndian(offsets.AsSpan(i * 4)), i));
            return faces;
        }
        return [.. Read(file, path, system, 0, 0)];
    }

    static IEnumerable<FontFace> Read(SafeFileHandle file, string path, bool system, long offset, int index)
    {
        var directory = Bytes(file, offset + 12, BinaryPrimitives.ReadUInt16BigEndian(Bytes(file, offset + 4, 2)) * 16L);
        var tables = new Dictionary<string, (long Offset, long Length)>();
        for (var record = 0; record + 16 <= directory.Length; record += 16)
            tables[Encoding.ASCII.GetString(directory, record, 4)] = (BinaryPrimitives.ReadUInt32BigEndian(directory.AsSpan(record + 8)), BinaryPrimitives.ReadUInt32BigEndian(directory.AsSpan(record + 12)));
        byte[]? Table(string tag) => tables.TryGetValue(tag, out var table) ? Bytes(file, table.Offset, table.Length) : null;
        if (Table("name") is not { } name)
            return [];

        var family = NameString(name, 1);
        if (string.IsNullOrEmpty(family))
            return [];

        bool bold = false, italic = false;
        if (Table("OS/2") is { Length: >= 64 } os2)
        {
            var selection = BinaryPrimitives.ReadUInt16BigEndian(os2.AsSpan(62));
            italic = (selection & 0x01) != 0;
            bold = (selection & 0x20) != 0;
        }
        var aliases = NameStrings(name, 1).Where(n => n.Length > 0 && !n.Equals(family, StringComparison.OrdinalIgnoreCase)).Distinct().ToList();
        var full = new[] { NameString(name, 4), NameString(name, 6) }.OfType<string>().Where(n => n.Length > 0).Distinct().ToList();
        var face = new FontFace(family, bold, italic, path, system, index)
        {
            Aliases = aliases, FullNames = full, Typographic = !string.IsNullOrEmpty(NameString(name, 16)),
        };
        return [face, .. Table("fvar") is { } fvar ? Instances(fvar, name, Table("STAT"), face) : []];
    }

    /// <summary>The bytes of the file from a place on, so many or as many as it has there.</summary>
    static byte[] Bytes(SafeFileHandle file, long at, long count)
    {
        var bytes = new byte[Math.Max(0, Math.Min(RandomAccess.GetLength(file) - at, count))];
        for (int read = 0, more; read < bytes.Length && (more = RandomAccess.Read(file, bytes.AsSpan(read), at + read)) > 0; read += more) { }
        return bytes;
    }

    /// <summary>
    /// The named instances of a variable font (fvar) as Windows lists them, each a family of its own (catalog:
    /// engine.fonts; Word's font list, Application.FontNames): the typographic family with the names the STAT table gives
    /// the instance's values, axis by axis in its order, the names it marks elidable left out and Bold and Italic taken
    /// as the style; without a STAT table the words of the instance's own name ("Bahnschrift Light", "Bahnschrift
    /// SemiBold Condensed", "Bahnschrift Condensed" bold, "Segoe UI Variable Small Light", "Segoe UI Variable Text" for
    /// its regular instance, "Sitka Small"). Names are cut to 31 characters as GDI's face names are ("Bahnschrift
    /// SemiLight SemiConde"). The instances of a family's italic file are its italic faces ("Sitka Small" italic and
    /// bold italic from SitkaVF-Italic.ttf). Instances that name the file's own family are its face already (its regular,
    /// and its bold as the weight axis at 700). The browser finds an instance's file by the typographic family with the
    /// names of its values on the axes other than weight, width and slant ("Bahnschrift", "Segoe UI Variable Small").
    /// </summary>
    static IEnumerable<FontFace> Instances(byte[] fvar, byte[] name, byte[]? statTable, FontFace face)
    {
        if (fvar.Length < 16)
            yield break;
        int U16(int at) => at + 2 <= fvar.Length ? BinaryPrimitives.ReadUInt16BigEndian(fvar.AsSpan(at)) : 0;
        float Fixed(int at) => at + 4 <= fvar.Length ? BinaryPrimitives.ReadInt32BigEndian(fvar.AsSpan(at)) / 65536f : 0;
        var (axesOffset, axisCount, axisSize, instanceCount, instanceSize) = (U16(4), U16(8), U16(10), U16(12), U16(14));
        if (axisSize < 20 || instanceSize < 4 + 4 * axisCount || axesOffset + axisCount * axisSize > fvar.Length)
            yield break;
        var tags = new string[axisCount];
        for (var a = 0; a < axisCount; a++)
            tags[a] = Encoding.ASCII.GetString(fvar, axesOffset + a * axisSize, 4);
        var stat = statTable != null ? Stat(statTable, name) : null;
        var typographic = NameString(name, 16) is { Length: > 0 } t ? t : face.Family;
        var seen = new HashSet<(string, bool, bool)>();
        for (var i = 0; i < instanceCount; i++)
        {
            var record = axesOffset + axisCount * axisSize + i * instanceSize;
            if (record + 4 + 4 * axisCount > fvar.Length)
                yield break;
            var coordinates = new (string Axis, float Value)[axisCount];
            for (var a = 0; a < axisCount; a++)
                coordinates[a] = (tags[a], Fixed(record + 4 + 4 * a));
            var values = stat != null
                ? stat.SelectMany(axis => coordinates.Where(c => c.Axis == axis.Tag).Take(1).Select(c => (axis.Tag, Name: axis.Name(c.Value)))).Where(v => v.Name != null).ToList()
                : (NameString(name, U16(record)) ?? "").Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(w => (Tag: "", Name: (string?)w)).ToList();
            var bold = values.Any(v => v.Name == "Bold");
            // An italic file's instances are italic: its fvar has no axis for that, so no value of theirs says it (Sitka's italic file).
            var italic = face.Italic || values.Any(v => v.Name is "Italic" or "Oblique");
            var named = values.Where(v => v.Name is not ("Regular" or "Bold" or "Italic" or "Oblique")).ToList();
            var whole = string.Join(' ', [typographic, .. named.Select(v => v.Name)]);
            var family = whole.Length > 31 ? whole[..31] : whole;
            if (family.Equals(face.Family, StringComparison.OrdinalIgnoreCase) || !seen.Add((family.ToUpperInvariant(), bold, italic)))
                continue;
            var css = string.Join(' ', [typographic, .. named.Where(v => v.Tag is not ("" or "wght" or "wdth" or "slnt" or "ital")).Select(v => v.Name)]);
            yield return new FontFace(family, bold, italic, face.Path, face.System, face.Index)
            {
                Aliases = whole != family ? [whole] : [], Typographic = true, Variations = coordinates, Base = css,
            };
        }
    }

    /// <summary>
    /// A design axis of the STAT table and the names of its values: exact values, then the range that holds the value, then
    /// one it is just outside of (Sitka's Banner, 27.5, starts where Display ends, at 27.49998); null for an elidable one.
    /// </summary>
    sealed record StatAxis(string Tag, int Ordering, List<(float Min, float Max, bool Range, string? Name)> Values)
    {
        public string? Name(float value) =>
            Values.Where(v => !v.Range).Concat(Values.Where(v => v.Range && v.Min <= value && value <= v.Max)).Concat(Values.Where(v => v.Range))
                .FirstOrDefault(v => v.Min - 0.001f <= value && value <= v.Max + 0.001f).Name;
    }

    /// <summary>The STAT table's design axes in their order with their values (formats 1 to 3; format 4 combinations are left out).</summary>
    static List<StatAxis>? Stat(byte[] stat, byte[] name)
    {
        int U16(int at) => at + 2 <= stat.Length ? BinaryPrimitives.ReadUInt16BigEndian(stat.AsSpan(at)) : 0;
        int U32(int at) => at + 4 <= stat.Length ? (int)BinaryPrimitives.ReadUInt32BigEndian(stat.AsSpan(at)) : 0;
        float Fixed(int at) => at + 4 <= stat.Length ? BinaryPrimitives.ReadInt32BigEndian(stat.AsSpan(at)) / 65536f : 0;
        var (axisSize, axisCount, axesOffset, valueCount, valuesOffset) = (U16(4), U16(6), U32(8), U16(12), U32(14));
        if (axisSize < 8 || axesOffset + axisCount * axisSize > stat.Length)
            return null;
        var axes = new List<StatAxis>();
        for (var a = 0; a < axisCount; a++)
        {
            var record = axesOffset + a * axisSize;
            axes.Add(new StatAxis(Encoding.ASCII.GetString(stat, record, 4), U16(record + 6), []));
        }
        for (var v = 0; v < valueCount; v++)
        {
            var value = valuesOffset + U16(valuesOffset + 2 * v);
            var (format, axis, flags, nameId) = (U16(value), U16(value + 2), U16(value + 4), U16(value + 6));
            if (format is < 1 or > 3 || axis >= axes.Count)
                continue;
            // Flag 2: the name may be left out (ELIDABLE_AXIS_VALUE_NAME), as the regular weight's.
            var text = (flags & 2) != 0 ? null : NameString(name, nameId);
            axes[axis].Values.Add(format == 2 ? (Fixed(value + 12), Fixed(value + 16), true, text) : (Fixed(value + 8), Fixed(value + 8), false, text));
        }
        return [.. axes.OrderBy(a => a.Ordering)];
    }

    /// <summary>All values of a name record, in every language.</summary>
    static IEnumerable<string> NameStrings(byte[] name, int nameId)
    {
        var count = BinaryPrimitives.ReadUInt16BigEndian(name.AsSpan(2));
        var storage = BinaryPrimitives.ReadUInt16BigEndian(name.AsSpan(4));
        for (var i = 0; i < count; i++)
        {
            var r = 6 + i * 12;
            var platform = BinaryPrimitives.ReadUInt16BigEndian(name.AsSpan(r));
            var id = BinaryPrimitives.ReadUInt16BigEndian(name.AsSpan(r + 6));
            var length = BinaryPrimitives.ReadUInt16BigEndian(name.AsSpan(r + 8));
            var start = storage + BinaryPrimitives.ReadUInt16BigEndian(name.AsSpan(r + 10));
            if (id != nameId || start + length > name.Length || platform is not (0 or 3))
                continue;
            yield return Encoding.BigEndianUnicode.GetString(name, start, length);
        }
    }

    /// <summary>A name record, preferring Windows/Unicode/English (US).</summary>
    static string? NameString(byte[] name, int nameId)
    {
        var count = BinaryPrimitives.ReadUInt16BigEndian(name.AsSpan(2));
        var storage = BinaryPrimitives.ReadUInt16BigEndian(name.AsSpan(4));
        string? fallback = null;
        for (var i = 0; i < count; i++)
        {
            var r = 6 + i * 12;
            var platform = BinaryPrimitives.ReadUInt16BigEndian(name.AsSpan(r));
            var language = BinaryPrimitives.ReadUInt16BigEndian(name.AsSpan(r + 4));
            var id = BinaryPrimitives.ReadUInt16BigEndian(name.AsSpan(r + 6));
            var length = BinaryPrimitives.ReadUInt16BigEndian(name.AsSpan(r + 8));
            var start = storage + BinaryPrimitives.ReadUInt16BigEndian(name.AsSpan(r + 10));
            if (id != nameId || start + length > name.Length)
                continue;
            var value = platform is 0 or 3 ? Encoding.BigEndianUnicode.GetString(name, start, length) : Encoding.Latin1.GetString(name, start, length);
            if (platform == 3 && language == 0x409)
                return value;
            fallback ??= value;
        }
        return fallback;
    }
}
