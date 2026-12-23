using System.Diagnostics.CodeAnalysis;

namespace FreeSlate.Vba;

/// <summary>What a file system says of a file or a folder.</summary>
/// <param name="Name">Its name without the path: "Data.txt".</param>
/// <param name="IsFolder">Whether it is a folder.</param>
/// <param name="Length">The bytes of a file.</param>
/// <param name="Modified">When it was last written, in local time.</param>
/// <param name="Created">When it was made, in local time.</param>
/// <param name="Attributes">Read-only, hidden, system, archive.</param>
public sealed record VbaFileInfo(string Name, bool IsFolder, long Length, DateTime Modified, DateTime Created, FileAttributes Attributes = FileAttributes.Normal);

/// <summary>
/// The files macros see: for Open, Dir, Kill and Scripting.FileSystemObject alike. A program derives its own, or takes
/// <see cref="VbaMemoryFiles"/> or <see cref="VbaFolderFiles"/>.
/// <para>
/// Paths come whole and in order, as Windows writes them: "C:\Data\List.txt", without "..", without a "\" at the end but for a drive
/// itself; what the macro wrote was made so by the machine, which also keeps the current folder. What does not work is told by the
/// exceptions of .NET, which become the errors a macro knows: <see cref="FileNotFoundException"/> is 53, <see cref="DirectoryNotFoundException"/> 76,
/// <see cref="UnauthorizedAccessException"/> 70, any other <see cref="IOException"/> 75.
/// </para>
/// </summary>
public abstract class VbaFiles
{
    /// <summary>What is at a path; null where there is nothing.</summary>
    public abstract VbaFileInfo? Find(string path);

    /// <summary>What is in a folder, folders and files.</summary>
    public abstract IReadOnlyList<VbaFileInfo> List(string folder);

    /// <summary>Opens a file; the stream can be read and written as asked for, and its position be set.</summary>
    public abstract Stream Open(string path, FileMode mode, FileAccess access);

    /// <summary>Makes a folder in one that is there.</summary>
    public abstract void CreateFolder(string path);

    /// <summary>Deletes a file or an empty folder.</summary>
    public abstract void Delete(string path);

    /// <summary>Moves a file or a folder, or gives it another name.</summary>
    public abstract void Move(string from, string to);

    /// <summary>Copies a file over whatever file is there.</summary>
    public virtual void Copy(string from, string to)
    {
        using var source = Open(from, FileMode.Open, FileAccess.Read);
        using var target = Open(to, FileMode.Create, FileAccess.Write);
        source.CopyTo(target);
    }

    public virtual void SetAttributes(string path, FileAttributes attributes) => throw new UnauthorizedAccessException();

    /// <summary>The drives there are: "C:".</summary>
    public virtual IReadOnlyList<string> Drives => ["C:"];

    /// <summary>The folder that is the current one when a program starts.</summary>
    public virtual string Start => @"C:\";

    /// <summary>The path of the folder something is in; "" for a drive.</summary>
    protected static string FolderOf(string path)
    {
        ArgumentNullException.ThrowIfNull(path);
        var last = path.LastIndexOf('\\');
        return last < 0 || last == path.Length - 1 ? "" : last == 2 && path[1] == ':' ? path[..3] : path[..last];
    }

    protected static string NameOf(string path)
    {
        ArgumentNullException.ThrowIfNull(path);
        return path[(path.LastIndexOf('\\') + 1)..];
    }
}

/// <summary>
/// Files in memory: a program puts in what macros shall find, and takes out what they made. So macros with files work in a browser, and
/// in tests.
/// </summary>
public sealed class VbaMemoryFiles : VbaFiles
{
    sealed class Entry
    {
        public required string Path;
        public bool IsFolder;
        public byte[] Data = [];
        public int Length;
        public DateTime Modified = DateTime.Now, Created = DateTime.Now;
        public FileAttributes Attributes = FileAttributes.Archive;

        public VbaFileInfo Info => new(NameOf(Path), IsFolder, IsFolder ? 0 : Length, Modified, Created, Attributes);
    }

    readonly Dictionary<string, Entry> entries = new(StringComparer.OrdinalIgnoreCase);

    public VbaMemoryFiles() => Folder(@"C:\");

    /// <summary>The paths of all files, in order.</summary>
    public IReadOnlyList<string> Paths => [.. entries.Values.Where(e => !e.IsFolder).Select(e => e.Path).Order(StringComparer.OrdinalIgnoreCase)];

    /// <summary>Puts a file at a path ("C:\Data\List.txt"), with the folders it needs.</summary>
    public void Add(string path, byte[] bytes)
    {
        ArgumentNullException.ThrowIfNull(bytes);
        path = Checked(path);
        Folders(FolderOf(path));
        entries[path] = new Entry { Path = path, Data = (byte[])bytes.Clone(), Length = bytes.Length };
    }

    /// <summary>The bytes of a file.</summary>
    /// <exception cref="FileNotFoundException">There is none at the path.</exception>
    public byte[] Read(string path) => entries.GetValueOrDefault(Checked(path)) is { IsFolder: false } entry ? entry.Data[..entry.Length] : throw new FileNotFoundException(null, path);

    static string Checked(string path) => FilePaths.Whole(path, null) ?? throw new ArgumentException($"\"{path}\" is no whole path.", nameof(path));

    void Folders(string path)
    {
        if (path.Length == 0 || entries.ContainsKey(path))
            return;
        Folders(FolderOf(path));
        Folder(path);
    }

    void Folder(string path) => entries[path] = new Entry { Path = path, IsFolder = true, Attributes = FileAttributes.Directory };

    public override IReadOnlyList<string> Drives => [.. entries.Keys.Where(p => p.Length == 3 && p[1] == ':').Select(p => p[..2].ToUpperInvariant()).Order(StringComparer.Ordinal)];

    public override VbaFileInfo? Find(string path) => entries.GetValueOrDefault(path)?.Info;

    public override IReadOnlyList<VbaFileInfo> List(string folder)
    {
        if (entries.GetValueOrDefault(folder) is not { IsFolder: true })
            throw new DirectoryNotFoundException();
        return [.. entries.Values.Where(e => e.Path.Length > folder.Length && FolderOf(e.Path).Equals(folder, StringComparison.OrdinalIgnoreCase)).Select(e => e.Info).OrderBy(i => i.Name, StringComparer.OrdinalIgnoreCase)];
    }

    public override Stream Open(string path, FileMode mode, FileAccess access)
    {
        var there = entries.GetValueOrDefault(path);
        if (there is { IsFolder: true })
            throw new UnauthorizedAccessException();
        if (there == null)
        {
            if (mode is FileMode.Open or FileMode.Truncate)
                throw new FileNotFoundException(null, path);
            if (entries.GetValueOrDefault(FolderOf(path)) is not { IsFolder: true })
                throw new DirectoryNotFoundException();
            entries[path] = there = new Entry { Path = path };
        }
        else if (mode == FileMode.CreateNew)
            throw new IOException();
        else if ((access & FileAccess.Write) != 0 && (there.Attributes & FileAttributes.ReadOnly) != 0)
            throw new UnauthorizedAccessException();
        else if (mode is FileMode.Create or FileMode.Truncate)
            (there.Length, there.Modified) = (0, DateTime.Now);
        return new EntryStream(there, access) { Position = mode == FileMode.Append ? there.Length : 0 };
    }

    public override void CreateFolder(string path)
    {
        if (entries.ContainsKey(path))
            throw new IOException();
        if (entries.GetValueOrDefault(FolderOf(path)) is not { IsFolder: true })
            throw new DirectoryNotFoundException();
        Folder(path);
    }

    public override void Delete(string path)
    {
        var there = entries.GetValueOrDefault(path) ?? throw new FileNotFoundException(null, path);
        if (there.IsFolder && (path.Length == 3 || List(path).Count > 0) || (there.Attributes & FileAttributes.ReadOnly) != 0)
            throw there.IsFolder ? new IOException() : new UnauthorizedAccessException();
        entries.Remove(path);
    }

    public override void Move(string from, string to)
    {
        ArgumentNullException.ThrowIfNull(to);
        var there = entries.GetValueOrDefault(from) ?? throw new FileNotFoundException(null, from);
        if (entries.TryGetValue(to, out var other) && other != there)
            throw new IOException();
        if (entries.GetValueOrDefault(FolderOf(to)) is not { IsFolder: true } || there.IsFolder && to.StartsWith(from + "\\", StringComparison.OrdinalIgnoreCase))
            throw new DirectoryNotFoundException();
        foreach (var entry in entries.Values.Where(e => e == there || e.Path.StartsWith(from + "\\", StringComparison.OrdinalIgnoreCase)).ToList())
        {
            entries.Remove(entry.Path);
            entry.Path = to + entry.Path[from.Length..];
            entries[entry.Path] = entry;
        }
    }

    public override void SetAttributes(string path, FileAttributes attributes)
    {
        var there = entries.GetValueOrDefault(path) ?? throw new FileNotFoundException(null, path);
        there.Attributes = there.IsFolder ? attributes & ~FileAttributes.Normal | FileAttributes.Directory : attributes;
    }

    /// <summary>A file that is open: several streams may read and write the same one.</summary>
    [SuppressMessage("Design", "CA1844", Justification = "Nothing here waits.")]
    sealed class EntryStream(Entry entry, FileAccess access) : Stream
    {
        public override bool CanRead => (access & FileAccess.Read) != 0;
        public override bool CanSeek => true;
        public override bool CanWrite => (access & FileAccess.Write) != 0;
        public override long Length => entry.Length;
        public override long Position { get; set; }

        public override void Flush()
        {
        }

        public override int Read(byte[] buffer, int offset, int count) => Read(buffer.AsSpan(offset, count));

        public override int Read(Span<byte> buffer)
        {
            var count = (int)Math.Clamp(entry.Length - Position, 0, buffer.Length);
            entry.Data.AsSpan((int)Math.Min(Position, entry.Length), count).CopyTo(buffer);
            Position += count;
            return count;
        }

        public override long Seek(long offset, SeekOrigin origin) => Position = Math.Max(0, origin switch { SeekOrigin.Begin => offset, SeekOrigin.Current => Position + offset, _ => entry.Length + offset });

        public override void SetLength(long value)
        {
            Room(value);
            if (value > entry.Length)
                entry.Data.AsSpan(entry.Length, (int)value - entry.Length).Clear();
            entry.Length = (int)value;
        }

        public override void Write(byte[] buffer, int offset, int count) => Write(buffer.AsSpan(offset, count));

        public override void Write(ReadOnlySpan<byte> buffer)
        {
            var end = Position + buffer.Length;
            Room(end);
            // What is passed over is 0, not what stood there before the file was shortened.
            if (Position > entry.Length)
                entry.Data.AsSpan(entry.Length, (int)Position - entry.Length).Clear();
            buffer.CopyTo(entry.Data.AsSpan((int)Position));
            Position = end;
            entry.Length = Math.Max(entry.Length, (int)end);
            entry.Modified = DateTime.Now;
        }

        void Room(long length)
        {
            if (length > 1 << 30)
                throw new IOException("The file is too large.");
            if (length > entry.Data.Length)
                System.Array.Resize(ref entry.Data, (int)Math.Min(1 << 30, Math.Max(length, Math.Max(256, entry.Data.Length * 2L))));
        }
    }
}

/// <summary>
/// One folder of the disk with all that is in it, and nothing else: macros see it as a folder of a drive and can neither read nor write
/// anything outside of it; links to other places are not followed.
/// </summary>
public sealed class VbaFolderFiles : VbaFiles
{
    readonly string root, seen;
    readonly bool isReadOnly;

    /// <summary>Opens a folder to macros.</summary>
    /// <param name="folder">The folder of the disk; it is there.</param>
    /// <param name="seenAs">The path macros see it at, "C:\Data"; its own where none is given and the system is Windows, else "C:\".</param>
    /// <param name="isReadOnly">Whether macros may read only.</param>
    public VbaFolderFiles(string folder, string? seenAs = null, bool isReadOnly = false)
    {
        ArgumentException.ThrowIfNullOrEmpty(folder);
        root = Path.TrimEndingDirectorySeparator(Path.GetFullPath(folder));
        if (!Directory.Exists(root))
            throw new DirectoryNotFoundException($"There is no folder \"{folder}\".");
        seen = FilePaths.Whole(seenAs ?? (OperatingSystem.IsWindows() ? root : @"C:\"), null) ?? throw new ArgumentException($"\"{seenAs}\" is no whole path.", nameof(seenAs));
        this.isReadOnly = isReadOnly;
    }

    public override string Start => seen;

    public override IReadOnlyList<string> Drives => seen[1] == ':' ? [seen[..2].ToUpperInvariant()] : [];

    /// <summary>The path on the disk; null for what is not in the folder, and for what a link leads to.</summary>
    string? OnDisk(string path)
    {
        if (path.Equals(seen, StringComparison.OrdinalIgnoreCase))
            return root;
        var before = seen.EndsWith('\\') ? seen : seen + "\\";
        if (!path.StartsWith(before, StringComparison.OrdinalIgnoreCase))
            return null;
        var disk = root;
        foreach (var name in path[before.Length..].Split('\\'))
        {
            if (!FilePaths.IsName(name))
                return null;
            disk = Path.Combine(disk, name);
            if (IsLink(disk))
                return null;
        }
        return disk;
    }

    static bool IsLink(string disk)
    {
        try
        {
            return (File.GetAttributes(disk) & FileAttributes.ReparsePoint) != 0;
        }
        catch (IOException)
        {
            return false;
        }
    }

    string Need(string path) => OnDisk(path) ?? throw new FileNotFoundException(null, path);

    string Write(string path)
    {
        if (isReadOnly)
            throw new UnauthorizedAccessException();
        return OnDisk(path) ?? throw new DirectoryNotFoundException();
    }

    static VbaFileInfo Info(FileSystemInfo info) =>
        new(info.Name, info is DirectoryInfo, info is FileInfo file ? file.Length : 0, info.LastWriteTime, info.CreationTime, info.Attributes);

    public override VbaFileInfo? Find(string path)
    {
        if (OnDisk(path) is not { } disk)
        {
            // The folders above are there, for a program that goes down from the drive; they show the way only.
            return seen.StartsWith(path.EndsWith('\\') ? path : path + "\\", StringComparison.OrdinalIgnoreCase) ? new VbaFileInfo(NameOf(path), true, 0, default, default, FileAttributes.Directory) : null;
        }
        var folder = new DirectoryInfo(disk);
        if (folder.Exists)
            return Info(folder);
        var file = new FileInfo(disk);
        return file.Exists ? Info(file) : null;
    }

    public override IReadOnlyList<VbaFileInfo> List(string folder)
    {
        if (OnDisk(folder) is { } disk && Directory.Exists(disk))
            return [.. new DirectoryInfo(disk).EnumerateFileSystemInfos().Where(i => (i.Attributes & FileAttributes.ReparsePoint) == 0).Select(Info).OrderBy(i => i.Name, StringComparer.OrdinalIgnoreCase)];
        var before = folder.EndsWith('\\') ? folder : folder + "\\";
        if (!seen.StartsWith(before, StringComparison.OrdinalIgnoreCase) || seen.Length == before.Length)
            throw new DirectoryNotFoundException();
        var next = seen.IndexOf('\\', before.Length);
        return [Find(next < 0 ? seen : seen[..next])!];
    }

    public override Stream Open(string path, FileMode mode, FileAccess access)
    {
        var disk = access == FileAccess.Read && mode == FileMode.Open ? Need(path) : Write(path);
        if (Directory.Exists(disk))
            throw new UnauthorizedAccessException();
        return new FileStream(disk, mode, access, FileShare.ReadWrite);
    }

    public override void CreateFolder(string path)
    {
        var disk = Write(path);
        if (Directory.Exists(disk) || File.Exists(disk))
            throw new IOException();
        if (!Directory.Exists(Path.GetDirectoryName(disk)))
            throw new DirectoryNotFoundException();
        Directory.CreateDirectory(disk);
    }

    public override void Delete(string path)
    {
        var disk = Write(path);
        if (disk == root)
            throw new UnauthorizedAccessException();
        if (Directory.Exists(disk))
            Directory.Delete(disk, recursive: false);
        else if (File.Exists(disk))
            File.Delete(disk);
        else
            throw new FileNotFoundException(null, path);
    }

    public override void Move(string from, string to)
    {
        var (source, target) = (Write(from), Write(to));
        if (source == root)
            throw new UnauthorizedAccessException();
        if (Directory.Exists(source))
            Directory.Move(source, target);
        else
            File.Move(source, target, overwrite: false);
    }

    public override void Copy(string from, string to) => File.Copy(Need(from), Write(to), overwrite: true);

    public override void SetAttributes(string path, FileAttributes attributes) => File.SetAttributes(Write(path), attributes & (FileAttributes.ReadOnly | FileAttributes.Hidden | FileAttributes.System | FileAttributes.Archive | FileAttributes.Normal));
}

/// <summary>Paths as macros write them, made whole.</summary>
static class FilePaths
{
    /// <summary>
    /// A path in the form file systems get it: from its drive on, "/" as "\", without "." and "..", without a "\" at the end; null for what is no path.
    /// </summary>
    /// <param name="path">What the macro wrote.</param>
    /// <param name="current">Gives the current folder of a drive ('C'), or of the current one ('\0'); null where only whole paths will do.</param>
    public static string? Whole(string path, Func<char, string>? current)
    {
        ArgumentNullException.ThrowIfNull(path);
        if (path.Length is 0 or > 32000)
            return null;
        path = path.Replace('/', '\\');
        string start;
        if (path.StartsWith(@"\\", StringComparison.Ordinal))
        {
            // \\server\share is a drive of its own.
            var server = path.IndexOf('\\', 2);
            if (server < 3 || server == path.Length - 1)
                return null;
            var share = path.IndexOf('\\', server + 1);
            start = share < 0 ? path : path[..share];
            path = share < 0 ? "" : path[(share + 1)..];
        }
        else if (path.Length > 1 && path[1] == ':')
        {
            if (!char.IsAsciiLetter(path[0]))
                return null;
            var drive = char.ToUpperInvariant(path[0]);
            if (path.Length > 2 && path[2] == '\\')
                (start, path) = (drive + ":", path[3..]);
            else if (current == null)
                return null;
            else
                (start, path) = (current(drive).TrimEnd('\\'), path[2..]);
        }
        else if (current == null)
            return null;
        else if (path[0] == '\\')
            (start, path) = (Root(current('\0')), path[1..]);
        else
            start = current('\0').TrimEnd('\\');
        var root = Root(start);
        var names = new List<string>();
        if (start.Length > root.Length)
            names.AddRange(start[(root.Length + 1)..].Split('\\'));
        var pieces = path.Split('\\');
        for (var i = 0; i < pieces.Length; i++)
        {
            // Windows leaves out blanks and points at the end of the last name ("C:\a. " is "C:\a"), and a single point at the end of one before it ("C:\a.\b" is "C:\a\b").
            var name = pieces[i];
            if (name is not ("." or ".."))
                name = i == pieces.Length - 1 ? name.TrimEnd(' ', '.') : name.EndsWith('.') && !name.EndsWith("..", StringComparison.Ordinal) ? name[..^1] : name;
            if (name == "..")
            {
                if (names.Count > 0)
                    names.RemoveAt(names.Count - 1);
            }
            else if (name.Length > 0 && name != ".")
                names.Add(name);
        }
        return names.Count == 0 ? root[1] == ':' ? root + "\\" : root : root + "\\" + string.Join('\\', names);
    }

    static string Root(string path)
    {
        if (path.Length > 1 && path[1] == ':')
            return path[..2];
        var server = path.IndexOf('\\', 2);
        var share = path.IndexOf('\\', server + 1);
        return share < 0 ? path : path[..share];
    }

    static readonly string[] Devices = ["CON", "PRN", "AUX", "NUL", "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9", "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9", "CONIN$", "CONOUT$"];

    /// <summary>Whether a name may be that of a file on a disk: no signs with a meaning of their own, no device.</summary>
    public static bool IsName(string name)
    {
        if (name.Length is 0 or > 255 || name[^1] is ' ' or '.')
            return false;
        foreach (var c in name)
        {
            if (c < ' ' || c is '<' or '>' or ':' or '"' or '/' or '\\' or '|' or '?' or '*')
                return false;
        }
        var stem = name.Split('.')[0].TrimEnd(' ');
        return !System.Array.Exists(Devices, d => d.Equals(stem, StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>
    /// Whether a name fits a pattern of Dir and Kill, as Windows sees it: "*" stands for any signs; "?" for one, but not for a point, and for none before a point and at the end ("a?.txt"
    /// finds "a.txt"); a point before one of them for none at the end ("a.*" finds "a"); "*." finds names without a point. The signs Windows itself uses for these, "&lt;", "&gt;" and the
    /// quotation mark, work as well.
    /// </summary>
    public static bool Fits(string name, string pattern)
    {
        ArgumentNullException.ThrowIfNull(name);
        var signs = Signs(pattern);
        var last = name.LastIndexOf('.');
        // Whether what is left of the pattern fits what is left of the name, from the end of both on.
        var next = new bool[name.Length + 1];
        var now = new bool[name.Length + 1];
        next[name.Length] = true;
        for (var p = signs.Length - 1; p >= 0; p--)
        {
            for (var n = name.Length; n >= 0; n--)
            {
                var c = n < name.Length ? name[n] : '\0';
                now[n] = signs[p] switch
                {
                    '*' => next[n] || n < name.Length && now[n + 1],
                    '<' => next[n] || n < name.Length && (n == last ? next : now)[n + 1],
                    '>' => n == name.Length || c == '.' ? next[n] : next[n + 1],
                    '"' => n == name.Length ? next[n] : c == '.' && next[n + 1],
                    var sign => n < name.Length && char.ToUpperInvariant(sign) == char.ToUpperInvariant(c) && next[n + 1],
                };
            }
            (now, next) = (next, now);
        }
        return next[0];
    }

    /// <summary>
    /// The name by which a pattern finds a file: its own, or the short one drives of Windows keep beside it, with eight characters and three behind the point; so "*.xls" finds "List.xlsx"
    /// too, which is "LIST~1.XLS" there. Null where neither fits.
    /// </summary>
    public static string? Found(string name, string pattern) => Fits(name, pattern) ? name : Short(name) is { } other && Fits(other, pattern) ? other : null;

    /// <summary>
    /// The short name of a file, null where its own is one. How many begin alike is not looked at: the number is always 1. A name of one or two characters gets four more, a sum of
    /// the long one; here they are zeros.
    /// </summary>
    static string? Short(string name)
    {
        var last = name.LastIndexOf('.');
        var (stem, extension) = last < 0 ? (name, "") : (name[..last], name[(last + 1)..]);
        if (stem.Length is > 0 and <= 8 && extension.Length <= 3 && Plain(stem) == stem && Plain(extension) == extension)
            return null;
        if (stem.Length == 0)
            (stem, extension) = (extension, "");
        (stem, extension) = (Plain(stem), Plain(extension));
        if (stem.Length <= 2)
            stem += "0000";
        return stem[..Math.Min(6, stem.Length)] + "~1" + (extension.Length == 0 ? "" : "." + extension[..Math.Min(3, extension.Length)]);

        static string Plain(string text) => text.Replace(" ", "", StringComparison.Ordinal).Replace(".", "", StringComparison.Ordinal);
    }

    /// <summary>A pattern with the signs Windows makes of it.</summary>
    static string Signs(string pattern)
    {
        var plain = pattern.TrimEnd(' ', '.');
        if (plain.Length == 0 || plain == "*.*" && pattern == plain)
            return "*";
        var signs = plain.ToCharArray();
        for (var i = 0; i < signs.Length; i++)
        {
            var c = signs[i];
            signs[i] = c switch
            {
                '?' => '>',
                '.' when i + 1 < signs.Length && plain[i + 1] is '?' or '*' => '"',
                '*' when i + 1 < signs.Length && plain[i + 1] == '.' || i + 1 == signs.Length && pattern.Length > plain.Length && pattern[^1] == '.' => '<',
                _ => c,
            };
        }
        return new string(signs);
    }
}
