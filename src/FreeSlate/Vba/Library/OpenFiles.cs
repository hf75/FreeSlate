using FreeSlate.Vba.Syntax;

namespace FreeSlate.Vba.Library;

/// <summary>What a program does with files: those it has open by their numbers, and the folder it is in on every drive.</summary>
sealed class OpenFiles(VbaMachine machine)
{
    public VbaMachine Machine => machine;

    /// <summary>The numbers a file may have: 1 to 512, though FreeFile gives none above 511.</summary>
    const int Most = 512;

    readonly Dictionary<int, OpenFile> files = [];
    readonly Dictionary<char, string> folders = [];
    char drive;
    (IEnumerator<string> Names, bool HasMore)? found;

    /// <summary>What Debug.Print writes: lines that stand open keep their column.</summary>
    public PrintLine Immediate { get; } = new();

    /// <summary>The file system, or error 70 where the host has none for macros.</summary>
    public VbaFiles System => machine.Host.Files ?? throw new VbaException(VbaErrors.PermissionDenied, "Permission denied: macros may not use files here.");

    // ---- Paths

    /// <summary>The current folder of a drive, of the current one for '\0'.</summary>
    public string Folder(char of = '\0')
    {
        if (drive == '\0')
        {
            var start = System.Start;
            drive = start.Length > 1 && start[1] == ':' ? char.ToUpperInvariant(start[0]) : 'C';
            folders[drive] = start;
        }
        return folders.GetValueOrDefault(of == '\0' ? drive : of) ?? of + @":\";
    }

    /// <summary>A path as file systems get it; null for what is none. A character 0 ends it.</summary>
    public string? Known(string path)
    {
        if (path.IndexOf('\0') is var end and >= 0)
            path = path[..end];
        var whole = FilePaths.Whole(path, Folder);
        return whole != null && whole.AsSpan().IndexOfAny("*?\"<>|") < 0 && whole.IndexOf(':', Math.Min(2, whole.Length)) < 0 ? whole : null;
    }

    /// <summary>A path as file systems get it.</summary>
    /// <param name="path">What the program wrote.</param>
    /// <param name="error">The error where it is no path: every statement has its own (measured).</param>
    public string Whole(string path, int error = VbaErrors.BadFileName) => Known(path) ?? throw VbaErrors.Raise(error);

    /// <summary>Whether what a path leads through is there.</summary>
    public bool HasFolder(string whole) => whole.LastIndexOf('\\') is var last && last < 3 ? HasDrive(whole) : System.Find(whole[..last]) is { IsFolder: true };

    bool HasDrive(string whole) => whole[1] != ':' || System.Drives.Any(d => char.ToUpperInvariant(d[0]) == whole[0]);

    public void ChangeFolder(string path)
    {
        var whole = Whole(path, VbaErrors.PathNotFound);
        if (System.Find(whole) is not { IsFolder: true })
            throw VbaErrors.Raise(VbaErrors.PathNotFound);
        Folder();
        folders[whole[1] == ':' ? whole[0] : drive] = whole;
    }

    /// <summary>The letter a program names a drive by: the first character; error 5 for what is no letter.</summary>
    public static char Letter(string drive) => char.IsAsciiLetter(drive[0]) ? char.ToUpperInvariant(drive[0]) : throw VbaErrors.Invalid();

    public void ChangeDrive(string path)
    {
        if (path.Length == 0)
            return;
        Folder();
        var letter = Letter(path);
        if (!System.Drives.Any(d => char.ToUpperInvariant(d[0]) == letter))
            throw VbaErrors.Raise(VbaErrors.DeviceUnavailable);
        drive = letter;
    }

    // ---- Dir

    /// <summary>Dir with a path: the first name that fits it, "" for none.</summary>
    public string Search(string path, int attributes)
    {
        found = null;
        if ((attributes & ~63) != 0)
            throw VbaErrors.Invalid();
        // The label of the drive alone: there is none.
        if ((attributes & 8) != 0)
            return "";
        if (path.Length == 0)
            path = Folder() + (Folder().EndsWith('\\') ? "" : "\\");
        if (path.AsSpan().Trim(' ').Length == 0)
            throw VbaErrors.Raise(VbaErrors.FileNotFound);
        var last = path.AsSpan().LastIndexOfAny("\\/");
        if (last < 0 && path.Length > 1 && path[1] == ':')
            last = 1;
        var (folder, pattern) = (path[..(last + 1)], path[(last + 1)..]);
        var place = FilePaths.Whole(folder.Length == 0 ? "." : folder, Folder);
        // A file is no folder to look into; one that is not there has nothing in it.
        if (place == null || place.AsSpan().IndexOfAny("*?") >= 0 || pattern.AsSpan().IndexOfAny("|:") >= 0 || System.Find(place) is { IsFolder: false })
            throw VbaErrors.Raise(VbaErrors.BadFileName);
        if (System.Find(place) == null)
            return "";
        if (pattern.Length == 0)
            pattern = "*";
        // Folders and hidden files come only where they are asked for; "." and ".." among the folders, with every pattern that lets a name of no characters pass.
        var wanted = Fitting(place, pattern).Where(i => (!i.IsFolder || (attributes & 16) != 0)
            && ((i.Attributes & FileAttributes.Hidden) == 0 || (attributes & 2) != 0) && ((i.Attributes & FileAttributes.System) == 0 || (attributes & 4) != 0)).Select(i => i.Name);
        if ((attributes & 16) != 0 && place.Length > 3 && FilePaths.Fits("", pattern))
            wanted = new[] { ".", ".." }.Concat(wanted);
        var names = wanted.ToList().GetEnumerator();
        found = (names, true);
        return Next();
    }

    /// <summary>What a pattern finds in a folder, in the order of the names it is found by.</summary>
    public IEnumerable<VbaFileInfo> Fitting(string folder, string pattern) =>
        System.List(folder).Select(i => (Info: i, Name: FilePaths.Found(i.Name, pattern))).Where(f => f.Name != null).OrderBy(f => f.Name, StringComparer.OrdinalIgnoreCase).Select(f => f.Info);

    /// <summary>Dir without a path: the next name; error 5 where the last call told there was none.</summary>
    public string Next()
    {
        if (found is not (var names, var hasMore) || !hasMore)
            throw VbaErrors.Invalid();
        if (names.MoveNext())
        {
            found = (names, true);
            return names.Current;
        }
        found = (names, false);
        return "";
    }

    // ---- Open files

    /// <summary>FreeFile: a number nobody uses, from 256 on for any range but 0.</summary>
    public int Free(int range)
    {
        for (var i = range == 0 ? 1 : 256; i <= (range == 0 ? 255 : 511); i++)
        {
            if (!files.ContainsKey(i))
                return i;
        }
        throw VbaErrors.Raise(VbaErrors.TooManyFiles);
    }

    public OpenFile this[int number] => files.GetValueOrDefault(number) ?? throw VbaErrors.Raise(VbaErrors.BadFileName);

    /// <summary>The Open statement.</summary>
    /// <param name="path">What the program wrote.</param>
    /// <param name="number">The file's number.</param>
    /// <param name="mode">Input, Output, Append, Binary or Random.</param>
    /// <param name="access">What the program wants to do; None where it does not say.</param>
    /// <param name="denied">What others may not do as long as it is open.</param>
    /// <param name="length">The length of a record; -1 where none is given.</param>
    public void Open(string path, int number, VbaWord mode, VbaFileAccess access, VbaFileAccess denied, int length)
    {
        if (number is < 1 or > Most)
            throw VbaErrors.Raise(VbaErrors.BadFileName);
        if (files.ContainsKey(number))
            throw VbaErrors.Raise(VbaErrors.FileOpen);
        if (length > short.MaxValue)
            throw VbaErrors.Overflowed();
        if (path.Length == 0)
            throw VbaErrors.Raise(VbaErrors.PathAccess);
        if (path.AsSpan().Trim(' ').Length == 0)
            throw VbaErrors.Raise(VbaErrors.FileNotFound);
        var whole = Whole(path);
        var there = System.Find(whole);
        if (path[^1] is '\\' or '/')
            throw VbaErrors.Raise(there == null ? VbaErrors.FileNotFound : there.IsFolder ? VbaErrors.PathNotFound : VbaErrors.BadFileName);
        if (there is { IsFolder: true })
            throw VbaErrors.Raise(VbaErrors.PathAccess);
        if (whole.Length - whole.LastIndexOf('\\') > 256)
            throw VbaErrors.Raise(VbaErrors.FileNotFound);
        // A file may be open twice for Input, or twice for Binary and Random; everything else is refused.
        var others = files.Values.Where(f => f.Path.Equals(whole, StringComparison.OrdinalIgnoreCase)).ToList();
        if (others.Exists(o => (mode == VbaWord.Input) != (o.Mode == VbaWord.Input) || mode is VbaWord.Output or VbaWord.Append || o.Mode is VbaWord.Output or VbaWord.Append))
            throw VbaErrors.Raise(VbaErrors.FileOpen);
        if (mode == VbaWord.Input && there == null)
            throw VbaErrors.Raise(HasFolder(whole) ? VbaErrors.FileNotFound : VbaErrors.PathNotFound);
        // For Binary and Random without a word on access, what can be had is taken: both, writing, reading.
        VbaFileAccess[] wanted = mode switch
        {
            VbaWord.Input => [VbaFileAccess.Read],
            VbaWord.Output => [VbaFileAccess.Write],
            VbaWord.Append => [VbaFileAccess.ReadWrite],
            _ => access == VbaFileAccess.None ? [VbaFileAccess.ReadWrite, VbaFileAccess.Write, VbaFileAccess.Read] : [access],
        };
        var error = VbaErrors.PermissionDenied;
        foreach (var way in wanted)
        {
            if (others.Exists(o => (o.Denied & way) != 0 || (denied & o.Access) != 0))
                continue;
            try
            {
                var stream = System.Open(whole, mode switch { VbaWord.Output => FileMode.Create, VbaWord.Input => FileMode.Open, _ => way == VbaFileAccess.Read && there != null ? FileMode.Open : FileMode.OpenOrCreate }, way switch
                {
                    VbaFileAccess.Read => FileAccess.Read,
                    VbaFileAccess.Write => FileAccess.Write,
                    _ => FileAccess.ReadWrite,
                });
                files[number] = new OpenFile(whole, stream, mode, way, denied, length <= 0 ? 128 : length);
                return;
            }
            catch (UnauthorizedAccessException)
            {
                error = VbaErrors.PathAccess;
            }
        }
        throw VbaErrors.Raise(error);
    }

    public void Close(int number)
    {
        // A number nobody uses is no error, 0 neither.
        if (number is < 0 or > Most)
            throw VbaErrors.Raise(VbaErrors.BadFileName);
        if (files.Remove(number, out var file))
            file.Dispose();
    }

    public void CloseAll()
    {
        foreach (var file in files.Values)
            file.Dispose();
        files.Clear();
    }

    /// <summary>The one the program has the file open with, if it has.</summary>
    public OpenFile? Find(string whole) => files.Values.FirstOrDefault(f => f.Path.Equals(whole, StringComparison.OrdinalIgnoreCase));

    /// <summary>Whether a program has the file open.</summary>
    public bool IsOpen(string whole) => Find(whole) != null;

    /// <summary>Lock and Unlock: records of a file for Random, bytes of one for Binary, else the whole file.</summary>
    public void Lock(OpenFile file, long first, long last, bool isUnlock)
    {
        var range = file.Mode is VbaWord.Binary or VbaWord.Random ? (first, last) : (0, long.MaxValue);
        if (first < (last == long.MaxValue ? 0 : 1) || last < first)
            throw VbaErrors.Raise(VbaErrors.BadRecordNumber);
        // What is given free was locked in the same words.
        if (isUnlock ? !file.Locks.Remove(range) : IsLocked(null, file, range.Item1, range.Item2))
            throw VbaErrors.Raise(VbaErrors.PermissionDenied);
        if (!isUnlock)
            file.Locks.Add(range);
    }

    /// <summary>Whether another number of the same file (any number, for a new lock) keeps a piece of it for itself.</summary>
    public bool IsLocked(OpenFile? own, OpenFile file, long first, long last) =>
        files.Values.Any(f => f != own && f.Locks.Count > 0 && f.Path.Equals(file.Path, StringComparison.OrdinalIgnoreCase) && f.Locks.Exists(l => l.First <= last && l.Last >= first));
}

/// <summary>
/// A line that is printed piece by piece: its column, and the width at which lines are broken. What a statement prints comes out when it is through: an error in one of its pieces
/// loses those before it too.
/// </summary>
sealed class PrintLine
{
    readonly System.Text.StringBuilder made = new();
    int column;

    /// <summary>The width of lines, 0 for any.</summary>
    public int Width { get; set; }

    /// <summary>Every zone of a comma is so wide.</summary>
    const int Zone = 14;

    /// <summary>A statement is through, or it failed: what it printed.</summary>
    public string End(bool endsLine)
    {
        if (endsLine)
        {
            made.Append("\r\n");
            column = 0;
        }
        var text = made.ToString();
        made.Clear();
        return text;
    }

    /// <summary>A text as it is, whatever the width: Write.</summary>
    public void Put(string text)
    {
        made.Append(text);
        // Signs below the blank take no room; a carriage return begins the line anew.
        foreach (var c in text)
            column = c == '\r' ? 0 : c < ' ' ? column : column + 1;
    }

    /// <summary>A piece of text; it begins a new line where it does not fit.</summary>
    public void Add(string text)
    {
        if (Width > 0 && column > 0 && column + text.Length > Width)
            Break();
        Put(text);
    }

    void Break()
    {
        made.Append("\r\n");
        column = 0;
    }

    void Blank(int count)
    {
        made.Append(' ', count);
        column += count;
    }

    /// <summary>A comma: on to the next zone, in the next line where that zone does not fit whole.</summary>
    public void NextZone()
    {
        var next = (column / Zone + 1) * Zone;
        if (Width > 0 && column > 0 && next + Zone > Width)
            Break();
        else
            Blank(next - column);
    }

    /// <summary>Tab(n): on to a column counted from 1, in the next line where the line is beyond it.</summary>
    public void Tab(int to)
    {
        if (to < 1)
            to = 1;
        if (Width > 0 && to > Width)
            to = to % Width is 0 ? Width : to % Width;
        if (to - 1 < column)
            Break();
        Blank(to - 1 - column);
    }

    /// <summary>Spc(n): so many blanks; those that do not fit stand in the next line, and then none in this one.</summary>
    public void Spaces(int count)
    {
        count = Math.Max(0, count);
        if (Width > 0)
        {
            count %= Width;
            if (column + count > Width && column <= Width)
            {
                count -= Width - column;
                Break();
            }
        }
        Blank(count);
    }
}

/// <summary>A file a program has open.</summary>
sealed class OpenFile(string path, Stream stream, VbaWord mode, VbaFileAccess access, VbaFileAccess denied, int length) : IDisposable
{
    public string Path => path;
    public VbaWord Mode => mode;

    /// <summary>What it is open for, and what others may not do meanwhile.</summary>
    public VbaFileAccess Access => access;
    public VbaFileAccess Denied => denied;

    /// <summary>The records or bytes kept for this number.</summary>
    public List<(long First, long Last)> Locks { get; } = [];

    /// <summary>How long it was when it was opened, which FileLen says as long as it is open.</summary>
    public long FirstLength { get; } = stream.Length;

    /// <summary>Where counting begins: Append counts what is added, until the program itself says where to go on.</summary>
    long start = mode == VbaWord.Append ? stream.Position = stream.Length : 0;

    /// <summary>The length of a record of a file opened for Random.</summary>
    public int RecordLength => length;

    public Stream Stream => stream;

    public PrintLine Line { get; } = new();

    /// <summary>Whether Get found less than it wanted.</summary>
    public bool IsPastEnd { get; set; }

    bool IsPlain => mode is VbaWord.Input or VbaWord.Output or VbaWord.Append;

    /// <summary>EOF: whether nothing is left to read; for Binary and Random whether the last reading came to the end.</summary>
    public bool IsAtEnd => mode is VbaWord.Output or VbaWord.Append || (mode == VbaWord.Input ? Peek() < 0 : IsPastEnd);

    /// <summary>Loc: the number of the last record, the last byte, or for texts of every 128 bytes (of those begun where it is read).</summary>
    public long Location => mode switch
    {
        VbaWord.Random => stream.Position / length,
        VbaWord.Binary => stream.Position,
        VbaWord.Input => Math.Max(1, (stream.Position + 127) / 128),
        _ => (stream.Position - start) / 128,
    };

    /// <summary>Seek: the record or byte that comes next, from 1.</summary>
    public long Next
    {
        get => (mode == VbaWord.Random ? stream.Position / length : stream.Position - start) + 1;
        set
        {
            if (value < 1)
                throw VbaErrors.Raise(VbaErrors.BadRecordNumber);
            stream.Position = mode == VbaWord.Random ? checked((value - 1) * length) : value - 1;
            (start, IsPastEnd) = (0, false);
        }
    }

    // ---- Texts

    byte[]? read;
    int at;

    /// <summary>The bytes of a file for Input, all read at once.</summary>
    byte[] Bytes
    {
        get
        {
            if (read != null)
                return read;
            if (stream.Length > 1 << 30)
                throw VbaErrors.Raise(VbaErrors.OutOfMemory);
            var place = stream.Position;
            read = new byte[stream.Length];
            stream.Position = 0;
            read = read[..stream.ReadAtLeast(read, read.Length, throwOnEndOfStream: false)];
            stream.Position = place;
            return read;
        }
    }

    /// <summary>The next byte of a file read as text, -1 at its end. In a file for Input the sign for the end of a text (26) ends it too, and bytes of 0 are not there at all.</summary>
    public int Peek()
    {
        at = (int)Math.Min(stream.Position, Bytes.Length);
        while (mode == VbaWord.Input && at < Bytes.Length && Bytes[at] == 0)
            at++;
        return at < Bytes.Length && (mode != VbaWord.Input || Bytes[at] != 26) ? Bytes[at] : -1;
    }

    /// <summary>The next byte of a line, -1 where it ends: at a carriage return, at the end of the file, and in a file for Binary at a byte of 0.</summary>
    public int PeekInLine()
    {
        var next = Peek();
        IsPastEnd = next < 0;
        return next is '\r' or 0 ? -1 : next;
    }

    /// <summary>Passes over what ended a line.</summary>
    public void EndLine()
    {
        if (Take() == '\r' && Peek() == '\n')
            Take();
    }

    public int Take()
    {
        var next = Peek();
        if (next >= 0)
            stream.Position = at + 1;
        return next;
    }

    public void NeedReading()
    {
        if (mode is VbaWord.Output or VbaWord.Append or VbaWord.Random || access == VbaFileAccess.Write)
            throw VbaErrors.Raise(VbaErrors.BadFileMode);
    }

    public void NeedPrinting()
    {
        if (mode is not (VbaWord.Output or VbaWord.Append))
            throw VbaErrors.Raise(VbaErrors.BadFileMode);
    }

    public void NeedRecords()
    {
        if (IsPlain)
            throw VbaErrors.Raise(VbaErrors.BadFileMode);
    }

    /// <summary>Error 75: it is not open for this. (No error where nothing is to be read or written.)</summary>
    public void Need(bool writes)
    {
        if ((access & (writes ? VbaFileAccess.Write : VbaFileAccess.Read)) == 0)
            throw VbaErrors.Raise(VbaErrors.PathAccess);
    }

    public void Write(string text) => stream.Write(VbaStandard.AnsiBytes(text));

    /// <summary>Input(n, #1): so many characters or bytes.</summary>
    public byte[] TakeBytes(int count)
    {
        if (mode is VbaWord.Output or VbaWord.Append or VbaWord.Random)
            throw VbaErrors.Raise(VbaErrors.BadFileMode);
        if (count < 0)
            throw VbaErrors.Invalid();
        if (mode == VbaWord.Input)
        {
            var signs = new List<byte>(Math.Min(count, Bytes.Length));
            while (signs.Count < count)
                signs.Add(Take() is var next and >= 0 ? (byte)next : throw VbaErrors.Raise(VbaErrors.PastEnd));
            return [.. signs];
        }
        Need(writes: false);
        var there = Math.Max(0, stream.Length - stream.Position);
        IsPastEnd = count > there;
        var bytes = new byte[Math.Min(count, there)];
        stream.ReadExactly(bytes);
        return bytes;
    }

    /// <summary>What was changed behind the back of the bytes read at once.</summary>
    public void Changed() => read = null;

    public void Dispose()
    {
        try
        {
            stream.Dispose();
        }
        catch (IOException)
        {
        }
    }
}
