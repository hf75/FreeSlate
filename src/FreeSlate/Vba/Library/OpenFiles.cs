using FreeSlate.Vba.Syntax;

namespace FreeSlate.Vba.Library;

/// <summary>What a program does with files: those it has open by their numbers, and the folder it is in on every drive.</summary>
sealed class OpenFiles(VbaMachine machine)
{
    public VbaMachine Machine => machine;

    /// <summary>The numbers a file may have: 1 to 511.</summary>
    const int Most = 511;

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

    /// <summary>A path as file systems get it.</summary>
    /// <exception cref="VbaException">Error 52: it is no path.</exception>
    public string Whole(string path)
    {
        var whole = FilePaths.Whole(path, Folder);
        return whole != null && whole.AsSpan().IndexOfAny("*?\"<>|") < 0 ? whole : throw VbaErrors.Raise(VbaErrors.BadFileName);
    }

    public void ChangeFolder(string path)
    {
        var whole = Whole(path);
        if (System.Find(whole) is not { IsFolder: true })
            throw VbaErrors.Raise(VbaErrors.PathNotFound);
        folders[whole[1] == ':' ? whole[0] : drive] = whole;
    }

    public void ChangeDrive(string path)
    {
        if (path.Length == 0)
            return;
        Folder();
        var letter = char.ToUpperInvariant(path[0]);
        if (!char.IsAsciiLetter(letter) || !System.Drives.Any(d => d.StartsWith(letter.ToString(), StringComparison.OrdinalIgnoreCase)))
            throw VbaErrors.Raise(VbaErrors.DeviceUnavailable);
        drive = letter;
    }

    // ---- Dir

    /// <summary>Dir with a path: the first name that fits it, "" for none.</summary>
    public string Search(string path, int attributes)
    {
        found = null;
        if (path.Length == 0)
            path = Folder() + (Folder().EndsWith('\\') ? "" : "\\");
        var last = path.AsSpan().LastIndexOfAny("\\/:");
        var (folder, pattern) = (path[..(last + 1)], path[(last + 1)..]);
        var place = FilePaths.Whole(folder.Length == 0 ? "." : folder, Folder);
        if (place == null || place.AsSpan().IndexOfAny("*?") >= 0)
            throw VbaErrors.Raise(VbaErrors.BadFileName);
        if (System.Find(place) is not { IsFolder: true })
            return "";
        if (pattern.Length == 0)
            pattern = "*";
        // Folders and hidden files come only where they are asked for; "." and ".." among the folders.
        var wanted = System.List(place).Where(i => FilePaths.Fits(i.Name, pattern) && (!i.IsFolder || (attributes & 16) != 0)
            && ((i.Attributes & FileAttributes.Hidden) == 0 || (attributes & 2) != 0) && ((i.Attributes & FileAttributes.System) == 0 || (attributes & 4) != 0)).Select(i => i.Name);
        if ((attributes & 16) != 0 && pattern is "*" or "*.*" && place.Length > 3)
            wanted = new[] { ".", ".." }.Concat(wanted);
        var names = wanted.ToList().GetEnumerator();
        found = (names, true);
        return Next();
    }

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

    public int Free(int range)
    {
        for (var i = range == 0 ? 1 : 256; i <= (range == 0 ? 255 : Most); i++)
        {
            if (!files.ContainsKey(i))
                return i;
        }
        throw VbaErrors.Raise(VbaErrors.TooManyFiles);
    }

    public OpenFile this[int number] => files.GetValueOrDefault(number) ?? throw VbaErrors.Raise(VbaErrors.BadFileName);

    /// <summary>The Open statement.</summary>
    public void Open(string path, int number, VbaWord mode, VbaFileAccess access, int length)
    {
        if (number is < 1 or > Most)
            throw VbaErrors.Raise(VbaErrors.BadFileName);
        if (files.ContainsKey(number))
            throw VbaErrors.Raise(VbaErrors.FileOpen);
        if (length is < 0 or > 32767)
            throw length < 0 ? VbaErrors.Invalid() : VbaErrors.Raise(VbaErrors.BadRecordLength);
        var whole = Whole(path);
        foreach (var other in files.Values)
        {
            if (other.Path.Equals(whole, StringComparison.OrdinalIgnoreCase) && (mode is VbaWord.Output or VbaWord.Append || other.Mode is VbaWord.Output or VbaWord.Append))
                throw VbaErrors.Raise(VbaErrors.FileOpen);
        }
        var there = System.Find(whole);
        if (there is { IsFolder: true })
            throw VbaErrors.Raise(VbaErrors.PathAccess);
        Stream stream;
        try
        {
            stream = mode switch
            {
                VbaWord.Input => there == null ? throw VbaErrors.Raise(VbaErrors.FileNotFound) : System.Open(whole, FileMode.Open, FileAccess.Read),
                VbaWord.Output => System.Open(whole, FileMode.Create, FileAccess.Write),
                VbaWord.Append => System.Open(whole, FileMode.OpenOrCreate, FileAccess.ReadWrite),
                _ => Any(),
            };
        }
        catch (UnauthorizedAccessException)
        {
            throw VbaErrors.Raise(VbaErrors.PathAccess);
        }
        if (mode == VbaWord.Append)
            stream.Position = stream.Length;
        files[number] = new OpenFile(whole, stream, mode, access, mode == VbaWord.Random && length == 0 ? 128 : length);

        Stream Any()
        {
            // For Binary and Random a file is made where there is none, unless it is to be read only.
            if (access == VbaFileAccess.Read)
                return System.Open(whole, FileMode.Open, FileAccess.Read);
            try
            {
                return System.Open(whole, FileMode.OpenOrCreate, access == VbaFileAccess.Write ? FileAccess.Write : FileAccess.ReadWrite);
            }
            catch (UnauthorizedAccessException) when (access == VbaFileAccess.None && there != null)
            {
                return System.Open(whole, FileMode.Open, FileAccess.Read);
            }
        }
    }

    public void Close(int number)
    {
        if (number is < 1 or > Most)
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

    /// <summary>Whether a program has the file open.</summary>
    public bool IsOpen(string whole) => files.Values.Any(f => f.Path.Equals(whole, StringComparison.OrdinalIgnoreCase));
}

/// <summary>A line that is printed piece by piece: its column, and the width at which lines are broken.</summary>
sealed class PrintLine
{
    /// <summary>How many characters stand in the line.</summary>
    public int Column { get; set; }

    /// <summary>The width of lines, 0 for any.</summary>
    public int Width { get; set; }

    /// <summary>Every zone of a comma is so wide.</summary>
    const int Zone = 14;

    /// <summary>A piece of text; it begins a new line where it does not fit.</summary>
    public string Add(string text)
    {
        var made = Width > 0 && Column > 0 && Column + text.Length > Width ? "\r\n" + text : text;
        var end = made.AsSpan().LastIndexOfAny('\r', '\n');
        Column = end < 0 ? Column + made.Length : made.Length - 1 - end;
        return made;
    }

    /// <summary>What moves on to the next zone.</summary>
    public string NextZone()
    {
        var blanks = Zone - Column % Zone;
        if (Width > 0 && Column + blanks >= Width)
        {
            Column = 0;
            return "\r\n";
        }
        Column += blanks;
        return new string(' ', blanks);
    }

    /// <summary>Tab(n): on to a column counted from 1, in the next line where the line is beyond it.</summary>
    public string Tab(int column)
    {
        if (column < 1)
            column = 1;
        if (Width > 0 && column > Width)
            column = column % Width is 0 ? Width : column % Width;
        column = Math.Min(column, 32767);
        if (column - 1 >= Column)
        {
            var blanks = column - 1 - Column;
            Column = column - 1;
            return new string(' ', blanks);
        }
        Column = column - 1;
        return "\r\n" + new string(' ', Column);
    }

    /// <summary>Spc(n): so many blanks.</summary>
    public string Blanks(int count)
    {
        count = Math.Clamp(count, 0, 32767);
        if (Width > 0)
            count %= Width;
        Column += count;
        return new string(' ', count);
    }

    public string End()
    {
        Column = 0;
        return "\r\n";
    }
}

/// <summary>A file a program has open.</summary>
sealed class OpenFile(string path, Stream stream, VbaWord mode, VbaFileAccess access, int length) : IDisposable
{
    public string Path => path;
    public VbaWord Mode => mode;

    /// <summary>The length of a record of a file opened for Random.</summary>
    public int RecordLength => length;

    public Stream Stream => stream;

    public PrintLine Line { get; } = new();

    /// <summary>Whether Get found less than it wanted.</summary>
    public bool IsPastEnd { get; set; }

    bool IsPlain => mode is VbaWord.Input or VbaWord.Output or VbaWord.Append;

    /// <summary>EOF: whether nothing is left to read; for Get whether the last one found nothing.</summary>
    public bool IsAtEnd => mode is VbaWord.Output or VbaWord.Append || (mode == VbaWord.Input ? Peek() < 0 : IsPastEnd);

    /// <summary>Loc: the number of the last record, the last byte, or for texts of every 128 bytes.</summary>
    public long Location => mode == VbaWord.Random ? stream.Position / length : mode == VbaWord.Binary ? stream.Position : stream.Position / 128;

    /// <summary>Seek: the record or byte that comes next, from 1.</summary>
    public long Next
    {
        get => (mode == VbaWord.Random ? stream.Position / length : stream.Position) + 1;
        set
        {
            if (value < 1)
                throw VbaErrors.Raise(VbaErrors.BadRecordNumber);
            stream.Position = mode == VbaWord.Random ? checked((value - 1) * length) : value - 1;
            IsPastEnd = false;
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
            read = new byte[stream.Length];
            stream.Position = 0;
            read = read[..stream.ReadAtLeast(read, read.Length, throwOnEndOfStream: false)];
            stream.Position = 0;
            return read;
        }
    }

    /// <summary>The next byte of a file read as text, -1 at its end: the sign for the end of a text (26) ends it too.</summary>
    public int Peek()
    {
        at = (int)Math.Min(stream.Position, Bytes.Length);
        return at < Bytes.Length && (mode != VbaWord.Input || Bytes[at] != 26) ? Bytes[at] : -1;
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
        if (mode is VbaWord.Output or VbaWord.Append || access == VbaFileAccess.Write)
            throw VbaErrors.Raise(VbaErrors.BadFileMode);
    }

    public void NeedPrinting()
    {
        if (mode is not (VbaWord.Output or VbaWord.Append))
            throw VbaErrors.Raise(VbaErrors.BadFileMode);
    }

    public void NeedRecords(bool writes)
    {
        if (IsPlain)
            throw VbaErrors.Raise(VbaErrors.BadFileMode);
        if (writes ? !stream.CanWrite : !stream.CanRead)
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
        var there = stream.Length - stream.Position;
        if (count > there)
        {
            if (mode == VbaWord.Input)
                throw VbaErrors.Raise(VbaErrors.PastEnd);
            (count, IsPastEnd) = ((int)Math.Max(0, there), true);
        }
        var bytes = new byte[count];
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
