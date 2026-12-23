using FreeSlate.Vba.Compiling;

namespace FreeSlate.Vba.Library;

/// <summary>Scripting.FileSystemObject: files and folders as objects. All it sees is what the host lets a macro see (<see cref="IVbaHost.Files"/>).</summary>
sealed class FileSystemObject(VbaMachine? machine) : VbaObject
{
    public static readonly VbaType Described = VbaType.Of<FileSystemObject>("FileSystemObject", t =>
    {
        t.Method("BuildPath(Path As String, Name As String) As String", (_, a) => Join(a[0], a[1]), "Puts a name behind a path.");
        t.Method("CopyFile(Source As String, Destination As String, [OverWriteFiles As Boolean = True])", (o, a) => o.Files.CopyFiles(a[0], a[1], a[2]), "Copies a file, or several (\"*.txt\").");
        t.Method("CopyFolder(Source As String, Destination As String, [OverWriteFiles As Boolean = True])", (o, a) => o.Files.CopyFolders(a[0], a[1], a[2]), "Copies a folder with all that is in it.");
        t.Method("CreateFolder(Path As String) As Folder", (o, a) => o.Files.CreateFolder(a[0]), "Makes a folder.");
        t.Method("CreateTextFile(FileName As String, [Overwrite As Boolean = True], [Unicode As Boolean = False]) As TextStream", (o, a) => o.Files.CreateText(a[0], a[1], a[2]), "Makes a file and opens it to write text.");
        t.Method("DeleteFile(FileSpec As String, [Force As Boolean = False])", (o, a) => o.Files.DeleteFiles(a[0], a[1]), "Deletes a file, or several.");
        t.Method("DeleteFolder(FolderSpec As String, [Force As Boolean = False])", (o, a) => o.Files.DeleteFolders(a[0], a[1]), "Deletes a folder with all that is in it.");
        t.Method("DriveExists(DriveSpec As String) As Boolean", (o, a) => o.Files.Drive(a[0]) != null, "Whether there is a drive.");
        t.Get("Drives As Drives", o => new DrivesObject(o.Files), "The drives there are.");
        t.Method("FileExists(FileSpec As String) As Boolean", (o, a) => o.Files.Find(a[0]) is { IsFolder: false }, "Whether there is a file.");
        t.Method("FolderExists(FolderSpec As String) As Boolean", (o, a) => o.Files.Find(a[0]) is { IsFolder: true }, "Whether there is a folder.");
        t.Method("GetAbsolutePathName(Path As String) As String", (o, a) => FilePaths.Whole(a[0].ToText() is { Length: > 0 } path ? path : ".", o.Files.Open.Folder) ?? a[0], "A path from its drive on, without \"..\".");
        t.Method("GetBaseName(Path As String) As String", (_, a) => Split(a[0]).Name is var name && name.LastIndexOf('.') is >= 0 and var point ? name[..point] : name, "The name at the end of a path, without its ending.");
        t.Method("GetDrive(DriveSpec As String) As Drive", (o, a) => new DriveObject(o.Files, o.Files.Drive(a[0]) ?? throw VbaErrors.Raise(a[0].ToText() is { Length: 1 or 2 or 3 } text && char.IsAsciiLetter(text[0]) ? VbaErrors.DeviceUnavailable : VbaErrors.InvalidCall)), "A drive.");
        t.Method("GetDriveName(Path As String) As String", (_, a) => Split(a[0]).Drive, "The drive a path begins with.");
        t.Method("GetExtensionName(Path As String) As String", (_, a) => Split(a[0]).Name is var name && name.LastIndexOf('.') is >= 0 and var point ? name[(point + 1)..] : "", "What stands behind the last point of the name at the end of a path.");
        t.Method("GetFile(FilePath As String) As File", (o, a) => o.Files.File(a[0]), "A file.");
        t.Method("GetFileName(Path As String) As String", (_, a) => Split(a[0]).Name, "The name at the end of a path.");
        t.Method("GetFileVersion(FileName As String) As String", (_, _) => "", "The version a program file names: none here.");
        t.Method("GetFolder(FolderPath As String) As Folder", (o, a) => o.Files.Folder(a[0]), "A folder.");
        t.Method("GetParentFolderName(Path As String) As String", (_, a) => Split(a[0]).Parent, "The path without the name at its end.");
        t.Method("GetSpecialFolder(SpecialFolder As SpecialFolderConst) As Folder", (o, a) => o.Files.Folder(Special(o.Files, (int)a[0].bits)), "The folder of Windows (0), of the system (1) or for temporary files (2).");
        t.Method("GetStandardStream(StandardStreamType As StandardStreamTypes, [Unicode As Boolean = False]) As TextStream", (_, _) => throw VbaErrors.Raise(6), "The streams of a console: there is none.");
        t.Method("GetTempName As String", (o, a) => "rad" + (int.Abs(HashCode.Combine(a.Host.Now.Ticks, o.made++)) & 0xFFFFF).ToString("X5", System.Globalization.CultureInfo.InvariantCulture) + ".tmp", "A name for a temporary file.");
        t.Method("MoveFile(Source As String, Destination As String)", (o, a) => o.Files.MoveFiles(a[0], a[1]), "Moves a file, or several.");
        t.Method("MoveFolder(Source As String, Destination As String)", (o, a) => o.Files.MoveFolders(a[0], a[1]), "Moves a folder.");
        t.Method("OpenTextFile(FileName As String, [IOMode As IOMode = 1], [Create As Boolean = False], [Format As Tristate = 0]) As TextStream",
            (o, a) => o.Files.OpenText(a[0], (int)a[1].bits, a[2], (int)a[3].bits), "Opens a file to read (1), write (2) or append (8) text.");
        t.Create(machine => new FileSystemObject(machine));
    });

    int made;

    ScriptFiles Files { get; } = new(machine?.Files ?? throw VbaErrors.Raise(VbaErrors.PermissionDenied));

    public override VbaType Type => Described;

    /// <summary>The drive of a path, the path of what the last name is in, and that name. Nothing is looked up: "a/b" has the parent "a".</summary>
    internal static (string Drive, string Parent, string Name) Split(string path)
    {
        var start = 0;
        if (path.Length > 1 && IsSeparator(path[0]) && IsSeparator(path[1]))
        {
            // \\server\share stands for a drive; a server alone is nothing.
            var server = Separator(path, 2);
            if (server < 0 || server == path.Length - 1)
                return ("", "", "");
            start = Separator(path, server + 1) is >= 0 and var share ? share : path.Length;
        }
        else if (path.Length > 1 && path[1] == ':')
            start = 2;
        var end = path.Length;
        while (end > start && IsSeparator(path[end - 1]))
            end--;
        var name = end;
        while (name > start && !IsSeparator(path[name - 1]))
            name--;
        if (name == end)
            return (path[..start], "", "");
        var parent = name;
        while (parent > start && IsSeparator(path[parent - 1]))
            parent--;
        return (path[..start], parent == start && name > start ? path[..(start + 1)] : path[..parent], path[name..end]);
    }

    static bool IsSeparator(char c) => c is '\\' or '/';

    static int Separator(string path, int from)
    {
        var at = path.AsSpan(from).IndexOfAny('\\', '/');
        return at < 0 ? -1 : from + at;
    }

    static string Join(string path, string name)
    {
        if (path.Length == 0 || name.Length == 0)
            return path + name;
        if (IsSeparator(path[^1]))
            return path + (IsSeparator(name[0]) ? name[1..] : name);
        return IsSeparator(name[0]) || path[^1] == ':' ? path + name : path + "\\" + name;
    }

    static string Special(ScriptFiles files, int which) => which switch
    {
        0 => files.Open.System.Drives[0] + @"\Windows",
        1 => files.Open.System.Drives[0] + @"\Windows\System32",
        2 => files.Open.Machine.Host.GetEnvironment("TEMP") is { Length: > 0 } folder ? folder : files.Open.System.Start,
        _ => throw VbaErrors.Invalid(),
    };
}

/// <summary>What the objects for files do with the host's file system.</summary>
sealed class ScriptFiles(OpenFiles open)
{
    public OpenFiles Open => open;

    /// <summary>A path as file systems get it; it may hold wildcards, which are for the caller.</summary>
    string Whole(string path, int otherwise = VbaErrors.PathNotFound) => FilePaths.Whole(path, open.Folder) ?? throw VbaErrors.Raise(otherwise);

    static bool IsPattern(string text) => text.AsSpan().IndexOfAny('*', '?') >= 0;

    static bool EndsOpen(string path) => path.Length > 0 && path[^1] is '\\' or '/';

    public static string In(string folder, string name) => folder.EndsWith('\\') ? folder + name : folder + "\\" + name;

    public static string NameOf(string path) => path[(path.LastIndexOf('\\') + 1)..];

    public static string ParentOf(string path) => path.LastIndexOf('\\') is var last && last <= 0 || path.Length == 3 && path[1] == ':' ? "" : last == 2 && path[1] == ':' ? path[..3] : path[..last];

    public VbaFileInfo? Find(string path) => FilePaths.Whole(path, open.Folder) is { } whole && !IsPattern(whole) ? open.System.Find(whole) : null;

    /// <summary>The letter and ":" of a drive there is: for "C", "C:" and "C:\".</summary>
    public string? Drive(string text)
    {
        var name = text is [_] or [_, ':'] or [_, ':', '\\' or '/'] ? char.ToUpperInvariant(text[0]) + ":" : null;
        return name != null && open.System.Drives.Any(d => d.Equals(name, StringComparison.OrdinalIgnoreCase)) ? name : null;
    }

    public FileObject File(string path)
    {
        var whole = Whole(path, VbaErrors.FileNotFound);
        return !IsPattern(whole) && open.System.Find(whole) is { IsFolder: false } there ? new FileObject(this, Written(whole, there)) : throw VbaErrors.Raise(VbaErrors.FileNotFound);
    }

    public FolderObject Folder(string path)
    {
        var whole = Whole(path);
        return !IsPattern(whole) && open.System.Find(whole) is { IsFolder: true } there ? new FolderObject(this, Written(whole, there)) : throw VbaErrors.Raise(VbaErrors.PathNotFound);
    }

    /// <summary>A path whose last name is written as the file system has it.</summary>
    static string Written(string whole, VbaFileInfo there) => there.Name.Length > 0 && NameOf(whole).Length == there.Name.Length ? whole[..^there.Name.Length] + there.Name : whole;

    /// <summary>What a path with wildcards in its last name means: files or folders.</summary>
    List<string> All(string path, bool folders, int otherwise)
    {
        var whole = Whole(path, otherwise);
        var (folder, name) = (ParentOf(whole), NameOf(whole));
        if (!IsPattern(name))
        {
            if (folders && EndsOpen(path) || open.System.Find(whole) is not { } there || there.IsFolder != folders)
                throw VbaErrors.Raise(otherwise);
            return [whole];
        }
        if (IsPattern(folder) || open.System.Find(folder) is not { IsFolder: true })
            throw VbaErrors.Raise(VbaErrors.PathNotFound);
        var all = open.Fitting(folder, name).Where(i => i.IsFolder == folders).Select(i => In(folder, i.Name)).ToList();
        return all.Count > 0 ? all : throw VbaErrors.Raise(otherwise);
    }

    /// <summary>Where something goes: into a folder where the target ends in "\" or several go, else to the target itself.</summary>
    string Target(string source, string target, bool intoFolder)
    {
        var whole = Whole(target);
        if (!intoFolder && !EndsOpen(target))
        {
            if (open.System.Find(ParentOf(whole)) is not { IsFolder: true })
                throw VbaErrors.Raise(VbaErrors.PathNotFound);
            return whole;
        }
        return open.System.Find(whole) is { IsFolder: true } ? In(whole, NameOf(source)) : throw VbaErrors.Raise(VbaErrors.PathNotFound);
    }

    public void CopyFiles(string source, string target, bool overwrite)
    {
        foreach (var file in All(source, false, VbaErrors.FileNotFound))
            CopyFile(file, Target(file, target, IsPattern(source)), overwrite);
    }

    void CopyFile(string from, string to, bool overwrite)
    {
        var there = open.System.Find(to);
        if (there is { IsFolder: true } || from.Equals(to, StringComparison.OrdinalIgnoreCase))
            throw VbaErrors.Raise(VbaErrors.PermissionDenied);
        if (there != null && !overwrite)
            throw VbaErrors.Raise(VbaErrors.FileExists);
        open.System.Copy(from, to);
    }

    public void MoveFiles(string source, string target)
    {
        foreach (var file in All(source, false, VbaErrors.FileNotFound))
            Move(file, Target(file, target, IsPattern(source)));
    }

    public void MoveFolders(string source, string target)
    {
        foreach (var folder in All(source, true, VbaErrors.PathNotFound))
            Move(folder, Target(folder, target, IsPattern(source)));
    }

    public void Move(string from, string to)
    {
        if (open.System.Find(to) != null && !from.Equals(to, StringComparison.OrdinalIgnoreCase))
            throw VbaErrors.Raise(VbaErrors.FileExists);
        open.System.Move(from, to);
    }

    /// <summary>Another name for a file or a folder where it stands; the new path.</summary>
    public string Rename(string path, string name)
    {
        if (!FilePaths.IsName(name))
            throw VbaErrors.Invalid();
        var to = In(ParentOf(path), name);
        // Its own name is taken as well.
        if (to == path)
            throw VbaErrors.Raise(VbaErrors.FileExists);
        Move(path, to);
        return to;
    }

    public void CopyFolders(string source, string target, bool overwrite)
    {
        foreach (var folder in All(source, true, VbaErrors.PathNotFound))
            CopyFolder(folder, Target(folder, target, IsPattern(source)), overwrite, 0);
    }

    /// <summary>How deep folders may stand in each other: more than any path of Windows has names.</summary>
    const int Deepest = 500;

    void CopyFolder(string from, string to, bool overwrite, int depth)
    {
        if (depth > Deepest || (to + "\\").StartsWith(from + "\\", StringComparison.OrdinalIgnoreCase))
            throw VbaErrors.Raise(VbaErrors.PathAccess);
        if (open.System.Find(to) is not { } there)
            open.System.CreateFolder(to);
        else if (!there.IsFolder)
            throw VbaErrors.Raise(VbaErrors.FileExists);
        foreach (var item in open.System.List(from))
        {
            if (item.IsFolder)
                CopyFolder(In(from, item.Name), In(to, item.Name), overwrite, depth + 1);
            else
                CopyFile(In(from, item.Name), In(to, item.Name), overwrite);
        }
    }

    public void DeleteFiles(string source, bool force)
    {
        foreach (var file in All(source, false, VbaErrors.FileNotFound))
            Delete(file, force);
    }

    public void DeleteFolders(string source, bool force)
    {
        foreach (var folder in All(source, true, VbaErrors.PathNotFound))
            DeleteFolder(folder, force, 0);
    }

    public void Delete(string file, bool force)
    {
        var there = open.System.Find(file) ?? throw VbaErrors.Raise(VbaErrors.FileNotFound);
        if ((there.Attributes & FileAttributes.ReadOnly) != 0)
        {
            if (!force)
                throw VbaErrors.Raise(VbaErrors.PermissionDenied);
            open.System.SetAttributes(file, FileAttributes.Normal);
        }
        if (open.IsOpen(file))
            throw VbaErrors.Raise(VbaErrors.PermissionDenied);
        open.System.Delete(file);
    }

    public void DeleteFolder(string folder, bool force, int depth)
    {
        if (depth > Deepest)
            throw VbaErrors.Raise(VbaErrors.PathAccess);
        foreach (var item in open.System.List(folder))
        {
            if (item.IsFolder)
                DeleteFolder(In(folder, item.Name), force, depth + 1);
            else
                Delete(In(folder, item.Name), force);
        }
        open.System.Delete(folder);
    }

    public FolderObject CreateFolder(string path)
    {
        var whole = Whole(path);
        if (IsPattern(whole))
            throw VbaErrors.Raise(VbaErrors.BadFileName);
        if (open.System.Find(whole) != null)
            throw VbaErrors.Raise(VbaErrors.FileExists);
        open.System.CreateFolder(whole);
        return new FolderObject(this, whole);
    }

    // ---- Texts

    public TextStreamObject CreateText(string path, bool overwrite, bool wide)
    {
        var whole = Whole(path);
        if (IsPattern(whole))
            throw VbaErrors.Raise(VbaErrors.BadFileName);
        if (!overwrite && open.System.Find(whole) != null)
            throw VbaErrors.Raise(VbaErrors.FileExists);
        return TextStreamObject.Create(open.System.Open(whole, FileMode.Create, FileAccess.ReadWrite), wide);
    }

    /// <summary>Opens a text: 1 to read, 2 to write anew, 8 to write behind what is there. The format is -1 for UTF-16, 0 for the code page of Windows, -2 for what the file begins with.</summary>
    public TextStreamObject OpenText(string path, int mode, bool create, int format)
    {
        if (mode is not (1 or 2 or 8) || format is < -2 or > 0)
            throw VbaErrors.Invalid();
        var whole = Whole(path, VbaErrors.FileNotFound);
        if (IsPattern(whole))
            throw VbaErrors.Raise(VbaErrors.BadFileName);
        if (open.System.Find(whole) is not { IsFolder: false } && !create)
            throw VbaErrors.Raise(VbaErrors.FileNotFound);
        if (mode == 1)
            return TextStreamObject.Read(open.System.Open(whole, create ? FileMode.OpenOrCreate : FileMode.Open, create ? FileAccess.ReadWrite : FileAccess.Read), format);
        var stream = open.System.Open(whole, mode == 2 ? FileMode.Create : FileMode.OpenOrCreate, FileAccess.ReadWrite);
        return mode == 2 ? TextStreamObject.Create(stream, format == -1) : TextStreamObject.Append(stream, format);
    }
}

/// <summary>Drives: what FileSystemObject.Drives gives.</summary>
sealed class DrivesObject(ScriptFiles files) : VbaObject
{
    public static readonly VbaType Described = VbaType.Of<DrivesObject>("Drives", t =>
    {
        t.Get("Item(Key) As Drive", (o, a) => new DriveObject(o.Files, o.Files.Drive(a.Region.ToText(a[0])) ?? throw VbaErrors.Raise(VbaErrors.DeviceUnavailable)), "A drive by its letter.");
        t.Get("Count As Long", o => o.Files.Open.System.Drives.Count, "How many drives there are.");
        t.Each(o => o.Files.Open.System.Drives.Select(d => new DriveObject(o.Files, d)));
        t.Default("Item");
    });

    ScriptFiles Files => files;

    public override VbaType Type => Described;
}

/// <summary>A drive. Of its size and its room the host tells nothing: they are 0.</summary>
sealed class DriveObject(ScriptFiles files, string drive) : VbaObject
{
    public static readonly VbaType Described = VbaType.Of<DriveObject>("Drive", t =>
    {
        t.Get("Path As String", o => o.Drive, "Its letter and a colon.");
        t.Get("DriveLetter As String", o => o.Drive[..1], "Its letter.");
        t.Get("ShareName As String", _ => "", "The name of a drive of the net.");
        t.Get("DriveType As DriveTypeConst", _ => 2, "What it is: 2 for a disk that stays.");
        t.Get("RootFolder As Folder", o => new FolderObject(o.Files, o.Drive + "\\"), "The folder all others are in.");
        t.Get("AvailableSpace As Variant", _ => 0.0, "The bytes that are free.");
        t.Get("FreeSpace As Variant", _ => 0.0, "The bytes that are free.");
        t.Get("TotalSize As Variant", _ => 0.0, "The bytes it has.");
        t.Property("VolumeName As String", _ => "", (_, _) => throw VbaErrors.Raise(VbaErrors.PermissionDenied), "Its name.");
        t.Get("FileSystem As String", _ => "NTFS", "How it keeps files.");
        t.Get("SerialNumber As Long", _ => 0, "Its number.");
        t.Get("IsReady As Boolean", _ => true, "Whether it can be read.");
        t.Default("Path");
    });

    ScriptFiles Files => files;
    string Drive => drive;

    public override VbaType Type => Described;

    public override object Identity => drive;
}

/// <summary>What files and folders have in common.</summary>
abstract class FileItemObject(ScriptFiles files, string path) : VbaObject
{
    protected ScriptFiles Files => files;

    public string Path { get; protected set; } = path;

    protected VbaFileInfo Info => files.Open.System.Find(Path) ?? throw VbaErrors.Raise(this is FileObject ? VbaErrors.FileNotFound : VbaErrors.PathNotFound);

    protected string Name => isGone ? throw VbaErrors.Invalid() : ScriptFiles.NameOf(Path);

    /// <summary>Whether it was deleted by itself: then it has no name any more.</summary>
    protected bool isGone;

    protected static void Describe<T>(VbaTypeBuilder<T> t, string what) where T : FileItemObject
    {
        t.Get("Path As String", o => o.Path, $"The path of the {what}.");
        t.Property("Name As String", o => o.Name, (o, value) => o.Path = o.Files.Rename(o.Path, value), $"The name of the {what}, without the path.");
        t.Get("ShortPath As String", o => o.Path, "The path as old programs need it: here the same.");
        t.Get("ShortName As String", o => o.Name, "The name as old programs need it: here the same.");
        t.Get("Drive As Drive", o => new DriveObject(o.Files, o.Path[..2]), "The drive it is on.");
        t.Get("ParentFolder As Folder", o => ScriptFiles.ParentOf(o.Path) is { Length: > 0 } parent ? new FolderObject(o.Files, parent) : VbaValue.Nothing, "The folder it is in.");
        t.Property("Attributes As FileAttribute", o => (int)o.Info.Attributes & 0x837 | (o.Info.IsFolder ? 16 : 0), (o, value) => o.Mark((int)value.bits), "Whether it is read-only (1), hidden (2), of the system (4), a folder (16), to be saved (32).");
        t.Get("DateCreated As Date", o => o.Info.Created, "When it was made.");
        t.Get("DateLastModified As Date", o => o.Info.Modified, "When it was last changed.");
        t.Get("DateLastAccessed As Date", o => o.Info.Modified, "When it was last changed: when it was read nobody notes.");
    }

    void Mark(int attributes)
    {
        // What else is asked for (16, 64, 128 …) is passed over.
        var info = Info;
        files.Open.System.SetAttributes(Path, (attributes & 0x27) == 0 ? FileAttributes.Normal : (FileAttributes)(attributes & 0x27) | (info.IsFolder ? FileAttributes.Directory : 0));
    }

    /// <summary>A size is a Long as long as one holds it.</summary>
    protected static VbaValue Sized(long size) => size <= int.MaxValue ? VbaValue.Long((int)size) : (double)size;

    public override object Identity => Path;
}

/// <summary>A file.</summary>
sealed class FileObject(ScriptFiles files, string path) : FileItemObject(files, path)
{
    public static readonly VbaType Described = VbaType.Of<FileObject>("File", t =>
    {
        Describe(t, "file");
        t.Get("Size As Variant", o => Sized(o.Info.Length), "How many bytes it has.");
        t.Get("Type As String", (o, a) => o.Name.LastIndexOf('.') is >= 0 and var point && point < o.Name.Length - 1 ? o.Name[(point + 1)..].ToUpperInvariant() + (a.Region.IsGerman ? "-Datei" : " File") : a.Region.IsGerman ? "Datei" : "File", "What kind of file its ending says it is.");
        t.Method("Delete([Force As Boolean = False])", (o, a) => o.Delete(a[0]), "Deletes the file.");
        t.Method("Copy(Destination As String, [OverWriteFiles As Boolean = True])", (o, a) => o.Files.CopyFiles(o.Path, a[0], a[1]), "Copies the file.");
        t.Method("Move(Destination As String)", (o, a) => o.Move(a[0]), "Moves the file.");
        t.Method("OpenAsTextStream([IOMode As IOMode = 1], [Format As Tristate = 0]) As TextStream", (o, a) => o.Files.OpenText(o.Path, (int)a[0].bits, false, (int)a[1].bits), "Opens the file to read, write or append text.");
        t.Default("Path");
    });

    public override VbaType Type => Described;

    void Delete(bool force)
    {
        Files.Delete(Path, force);
        isGone = true;
    }

    void Move(string target)
    {
        var name = Name;
        Files.MoveFiles(Path, target);
        Path = target.Length > 0 && target[^1] is '\\' or '/' ? Files.File(target + name).Path : Files.File(target).Path;
    }
}

/// <summary>A folder.</summary>
sealed class FolderObject(ScriptFiles files, string path) : FileItemObject(files, path)
{
    public static readonly VbaType Described = VbaType.Of<FolderObject>("Folder", t =>
    {
        Describe(t, "folder");
        t.Get("Size As Variant", o => Sized(o.Sum(o.Path, 0)), "How many bytes all files in it have.");
        t.Get("Type As String", (_, a) => a.Region.IsGerman ? "Dateiordner" : "File folder", "What it is.");
        t.Get("IsRootFolder As Boolean", o => o.Path.EndsWith('\\'), "Whether it is in no other.");
        t.Get("SubFolders As Folders", o => new FolderListObject(o.Files, o.Path), "The folders in it.");
        t.Get("Files As Files", o => new FileListObject(o.Files, o.Path), "The files in it.");
        t.Method("Delete([Force As Boolean = False])", (o, a) => o.Files.DeleteFolders(o.Path, a[0]), "Deletes the folder with all that is in it.");
        t.Method("Copy(Destination As String, [OverWriteFiles As Boolean = True])", (o, a) => o.Files.CopyFolders(o.Path, a[0], a[1]), "Copies the folder with all that is in it.");
        t.Method("Move(Destination As String)", (o, a) => o.Move(a[0]), "Moves the folder.");
        t.Method("CreateTextFile(FileName As String, [Overwrite As Boolean = True], [Unicode As Boolean = False]) As TextStream", (o, a) => o.Files.CreateText(ScriptFiles.In(o.Path, a[0]), a[1], a[2]), "Makes a file in it and opens it to write text.");
        t.Default("Path");
    });

    public override VbaType Type => Described;

    long Sum(string folder, int depth)
    {
        if (depth > 500)
            throw VbaErrors.Raise(VbaErrors.PathAccess);
        long sum = 0;
        foreach (var item in Files.Open.System.List(folder))
            sum += item.IsFolder ? Sum(ScriptFiles.In(folder, item.Name), depth + 1) : item.Length;
        return sum;
    }

    void Move(string target)
    {
        var name = Name;
        Files.MoveFolders(Path, target);
        Path = target.Length > 0 && target[^1] is '\\' or '/' ? Files.Folder(target + name).Path : Files.Folder(target).Path;
    }
}

/// <summary>The files in a folder: they are looked up when they are asked for.</summary>
sealed class FileListObject(ScriptFiles files, string folder) : VbaObject
{
    public static readonly VbaType Described = VbaType.Of<FileListObject>("Files", t =>
    {
        t.Get("Item(Key) As File", (o, a) => o.Files.File(ScriptFiles.In(o.Folder, a[0].kind == VbaKind.String ? a[0].ToText() : throw VbaErrors.Invalid())), "A file by its name.");
        t.Get("Count As Long", o => o.All.Count(), "How many files there are.");
        t.Each(o => o.All.Select(i => new FileObject(o.Files, ScriptFiles.In(o.Folder, i.Name))));
        t.Default("Item");
    });

    ScriptFiles Files => files;
    string Folder => folder;
    IEnumerable<VbaFileInfo> All => files.Open.System.List(folder).Where(i => !i.IsFolder);

    public override VbaType Type => Described;
}

/// <summary>The folders in a folder.</summary>
sealed class FolderListObject(ScriptFiles files, string folder) : VbaObject
{
    public static readonly VbaType Described = VbaType.Of<FolderListObject>("Folders", t =>
    {
        t.Method("Add(Name As String) As Folder", (o, a) => o.Files.CreateFolder(ScriptFiles.In(o.Folder, a[0])), "Makes a folder.");
        t.Get("Item(Key) As Folder", (o, a) => o.Files.Folder(ScriptFiles.In(o.Folder, a[0].kind == VbaKind.String ? a[0].ToText() : throw VbaErrors.Invalid())), "A folder by its name.");
        t.Get("Count As Long", o => o.All.Count(), "How many folders there are.");
        t.Each(o => o.All.Select(i => new FolderObject(o.Files, ScriptFiles.In(o.Folder, i.Name))));
        t.Default("Item");
    });

    ScriptFiles Files => files;
    string Folder => folder;
    IEnumerable<VbaFileInfo> All => files.Open.System.List(folder).Where(i => i.IsFolder);

    public override VbaType Type => Described;
}
