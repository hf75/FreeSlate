namespace FreeSlate.Vba.Library;

/// <summary>The functions for files. All they see is what the host lets them: <see cref="IVbaHost.Files"/>.</summary>
static partial class VbaStandard
{
    static void DescribeFileSystem(VbaModuleBuilder m)
    {
        m.Sub("ChDir(Path As String)", a => a.Machine.Files.ChangeFolder(Text(a, 0)), "Makes a folder the current one of its drive.");
        m.Sub("ChDrive(Drive As String)", a => a.Machine.Files.ChangeDrive(Text(a, 0)), "Makes a drive the current one.");
        Same(m, "CurDir", "[Drive]", a =>
        {
            if (!a.Has(0) || Text(a, 0) is not { Length: > 0 } drive)
                return a.Machine.Files.Folder();
            var letter = OpenFiles.Letter(drive);
            return a.Machine.Files.System.Drives.Any(d => char.ToUpperInvariant(d[0]) == letter) ? a.Machine.Files.Folder(letter) : throw VbaErrors.Raise(VbaErrors.DeviceUnavailable);
        }, "The current folder of a drive.");
        m.Function("Dir([PathName], [Attributes As VbFileAttribute = vbNormal]) As String", a => a.Has(0) ? a.Machine.Files.Search(Text(a, 0), Long(a, 1)) : a.Machine.Files.Next(), "The first file that fits a pattern; without one, the next.");
        m.Function("EOF(FileNumber As Integer) As Boolean", a => File(a).IsAtEnd, "Whether a file that is read is at its end.");
        m.Function("FileAttr(FileNumber As Integer, [ReturnType As Integer = 1]) As Long", a => (File(a).Mode, (int)a[1].bits) switch
        {
            (Syntax.VbaWord.Input, 1) => 1,
            (Syntax.VbaWord.Output, 1) => 2,
            (Syntax.VbaWord.Random, 1) => 4,
            (Syntax.VbaWord.Append, 1) => 8,
            (Syntax.VbaWord.Binary, 1) => 32,
            _ => throw VbaErrors.Invalid(),
        }, "How a file is open: 1 for Input, 2 Output, 4 Random, 8 Append, 32 Binary.");
        m.Sub("FileCopy(Source As String, Destination As String)", a =>
        {
            var files = a.Machine.Files;
            var (source, target) = (Text(a, 0), Text(a, 1));
            if (source.Length == 0 || target.Length == 0)
                throw VbaErrors.Raise(VbaErrors.PathAccess);
            if (source.AsSpan().Trim(' ').Length == 0)
                throw VbaErrors.Raise(VbaErrors.FileNotFound);
            var (from, to) = (files.Whole(source), files.Whole(target));
            var there = files.System.Find(from) ?? throw VbaErrors.Raise(files.HasFolder(from) ? VbaErrors.FileNotFound : VbaErrors.PathNotFound);
            if (from.Equals(to, StringComparison.OrdinalIgnoreCase))
                throw VbaErrors.Raise(VbaErrors.PermissionDenied);
            // A file that is read may be copied.
            if (files.Find(from) is { Mode: not Syntax.VbaWord.Input } || files.IsOpen(to))
                throw VbaErrors.Raise(VbaErrors.FileOpen);
            if (target[^1] is '\\' or '/' || !files.HasFolder(to))
                throw VbaErrors.Raise(VbaErrors.PathNotFound);
            if (there.IsFolder || files.System.Find(to) is { } other && (other.IsFolder || (other.Attributes & FileAttributes.ReadOnly) != 0))
                throw VbaErrors.Raise(VbaErrors.PathAccess);
            files.System.Copy(from, to);
        }, "Copies a file.");
        m.Function("FileDateTime(PathName As String)", a => VbaValue.Date(There(a, VbaErrors.InvalidCall, out _).Modified), "When a file was last changed.");
        m.Function("FileLen(PathName As String) As Long", a => unchecked((int)(There(a, VbaErrors.InvalidCall, out var whole).Length is var length && a.Machine.Files.Find(whole) is { } open ? open.FirstLength : length)), "The bytes of a file; of one that is open, those it had before.");
        m.Function("FreeFile([RangeNumber]) As Integer", a => VbaValue.Integer((short)a.Machine.Files.Free(Long(a, 0))), "A number no file is open with.");
        m.Function("GetAttr(PathName As String) As VbFileAttribute", a =>
        {
            var there = There(a, VbaErrors.PathNotFound, out _);
            return (int)there.Attributes & 0x37 | (there.IsFolder ? 16 : 0);
        }, "Whether a file is read-only, hidden, a folder …");
        m.Sub("Kill(PathName)", a =>
        {
            var files = a.Machine.Files;
            var path = Text(a, 0);
            var last = path.AsSpan().LastIndexOfAny("\\/:");
            if (path.AsSpan(last + 1).IndexOfAny("*?") < 0)
            {
                Delete(path.Length == 0 || path[^1] is '\\' or '/' ? "" : files.Known(path) ?? "");
                return;
            }
            var folder = files.Known(last < 0 ? "." : path[..(last + 1)]);
            if (folder == null || files.System.Find(folder) is not { IsFolder: true })
                throw VbaErrors.Raise(VbaErrors.FileNotFound);
            var names = files.Fitting(folder, path[(last + 1)..]).Where(i => !i.IsFolder).ToList();
            if (names.Count == 0)
                throw VbaErrors.Raise(VbaErrors.FileNotFound);
            foreach (var file in names)
                Delete(folder + (folder.EndsWith('\\') ? "" : "\\") + file.Name);

            void Delete(string whole)
            {
                if (whole.Length == 0 || files.System.Find(whole) is not { IsFolder: false } there)
                    throw VbaErrors.Raise(VbaErrors.FileNotFound);
                if (files.IsOpen(whole))
                    throw VbaErrors.Raise(VbaErrors.FileOpen);
                if ((there.Attributes & FileAttributes.ReadOnly) != 0)
                    throw VbaErrors.Raise(VbaErrors.PathAccess);
                files.System.Delete(whole);
            }
        }, "Deletes files.");
        m.Function("Loc(FileNumber As Integer) As Long", a => unchecked((int)File(a).Location), "How far a file was read or written.");
        m.Function("LOF(FileNumber As Integer) As Long", a => unchecked((int)File(a).Stream.Length), "The bytes of an open file.");
        m.Sub("MkDir(Path As String)", a =>
        {
            var files = a.Machine.Files;
            var whole = Folder(a);
            if (files.System.Find(whole) != null)
                throw VbaErrors.Raise(VbaErrors.PathAccess);
            if (!files.HasFolder(whole))
                throw VbaErrors.Raise(VbaErrors.PathNotFound);
            files.System.CreateFolder(whole);
        }, "Makes a folder.");
        m.Sub("Reset", a => a.Machine.Files.CloseAll(), "Closes all files.");
        m.Sub("RmDir(Path As String)", a =>
        {
            var files = a.Machine.Files;
            var whole = Folder(a);
            if (files.System.Find(whole) is not { IsFolder: true })
                throw VbaErrors.Raise(VbaErrors.PathNotFound);
            // Neither one with something in it, nor a drive, nor the current one of a program.
            if (whole.Length <= 3 || files.System.List(whole).Count > 0 || files.Folder(whole[1] == ':' ? whole[0] : '\0').Equals(whole, StringComparison.OrdinalIgnoreCase))
                throw VbaErrors.Raise(VbaErrors.PathAccess);
            files.System.Delete(whole);
        }, "Removes an empty folder.");
        m.Function("Seek(FileNumber As Integer) As Long", a => unchecked((int)File(a).Next), "The place in a file where the next statement reads or writes.");
        m.Sub("SetAttr(PathName As String, Attributes As VbFileAttribute)", a =>
        {
            var attributes = Long(a, 1);
            if ((attributes & ~0x27) != 0)
                throw VbaErrors.Invalid();
            NoSigns(Text(a, 0));
            var whole = a.Machine.Files.Known(Text(a, 0)) ?? "";
            if (whole.Length == 0 || a.Machine.Files.System.Find(whole) is not { } there || !there.IsFolder && Text(a, 0)[^1] is '\\' or '/')
                throw VbaErrors.Raise(VbaErrors.FileNotFound);
            a.Machine.Files.System.SetAttributes(whole, attributes == 0 ? FileAttributes.Normal : (FileAttributes)attributes);
        }, "Makes a file read-only, hidden …");
    }

    static OpenFile File(in VbaArguments a, int index = 0) => a.Machine.Files[(int)a[index].bits];

    /// <summary>Error 52 for a path with signs that stand for others, 53 for none at all.</summary>
    internal static void NoSigns(string path)
    {
        if (path.AsSpan().IndexOfAny("*?") >= 0)
            throw VbaErrors.Raise(VbaErrors.BadFileName);
        if (path.AsSpan().Trim(' ').Length == 0)
            throw VbaErrors.Raise(VbaErrors.FileNotFound);
    }

    /// <summary>The file a path names; error 53 where there is none, 76 where its folder is missing, 5 for what is no path.</summary>
    /// <param name="a">The arguments; the path is the first.</param>
    /// <param name="inFile">The error where the path leads through a file; GetAttr, which has 76 there, knows folders too.</param>
    /// <param name="whole">The whole path.</param>
    static VbaFileInfo There(in VbaArguments a, int inFile, out string whole)
    {
        var (files, path) = (a.Machine.Files, Text(a, 0));
        NoSigns(path);
        var isFolder = path[^1] is '\\' or '/';
        if (isFolder && inFile == VbaErrors.InvalidCall)
            throw VbaErrors.Raise(VbaErrors.FileNotFound);
        whole = files.Known(path) ?? throw VbaErrors.Invalid();
        var there = files.System.Find(whole) ?? throw VbaErrors.Raise(files.HasFolder(whole) ? VbaErrors.FileNotFound : files.System.Find(whole[..whole.LastIndexOf('\\')]) != null ? inFile : VbaErrors.PathNotFound);
        return isFolder && !there.IsFolder ? throw VbaErrors.Invalid() : there;
    }

    /// <summary>The folder a statement names: error 76 for what is no path.</summary>
    static string Folder(in VbaArguments a) => Text(a, 0) is var path && path.AsSpan().Trim(' ').Length == 0 ? throw VbaErrors.Raise(VbaErrors.PathNotFound) : a.Machine.Files.Whole(path, VbaErrors.PathNotFound);

    /// <summary>What Office's object browser hides: Array, Input, and the addresses of variables, which there are none of here.</summary>
    static void DescribeHidden(VbaModuleBuilder m)
    {
        m.Function("Array(ParamArray ArgList() As Any)", a => VbaArray.Of(System.Array.ConvertAll(a.From(0), v => VbaRecord.CopyOf(v))), "An array with the values given.");
        m.Function("LBound(ArrayName As Any, [Dimension As Long = 1]) As Long", a => Dimension(a).Lower(Long(a, 1) - 1), "The lower bound of a dimension of an array.");
        m.Function("UBound(ArrayName As Any, [Dimension As Long = 1]) As Long", a => Dimension(a).Upper(Long(a, 1) - 1), "The upper bound of a dimension of an array.");
        Same(m, "Input", "Number As Long, FileNumber As Integer", a => AnsiText(File(a, 1).TakeBytes(Long(a, 0))), "So many characters of a file.");
        Same(m, "InputB", "Number As Long, FileNumber As Integer", a => VbaValue.RawText(OddText.From(File(a, 1).TakeBytes(Long(a, 0)))), "So many bytes of a file.");
        m.Sub("Width(FileNumber As Integer, Width As Integer)", a => SetWidth(a, (int)a[1].bits), "The width of a file's lines.");
        // The addresses exist to give them to procedures of the system. A program can tell them apart and find them not to be 0.
        m.Function("VarPtr(Ptr As Any) As LongPtr", _ => VbaValue.LongLong(0), "The address of a variable: there is none.");
        m.Function("StrPtr(Ptr As String) As LongPtr", a => VbaValue.LongLong(a[0].o == null ? 0 : 1), "The address of a text: 0 for vbNullString.");
        m.Function("ObjPtr(Ptr As Object) As LongPtr", a => VbaValue.LongLong(a[0].AsObject is { } o ? 0x10000L + (uint)System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(o.Identity) * 8L : 0), "A number for an object: the same one for the same object.");
        m.Hide("VarPtr, StrPtr, ObjPtr");
    }

    /// <summary>The array whose bounds are asked for: error 13 for what is none, error 9 for a dimension it does not have.</summary>
    static VbaArray Dimension(in VbaArguments a)
    {
        var array = a[0].AsArray ?? throw VbaErrors.Mismatch();
        return Long(a, 1) is var dimension && dimension >= 1 && dimension <= array.Rank ? array : throw VbaErrors.Raise(VbaErrors.Subscript);
    }

    internal static void SetWidth(in VbaArguments a, int width)
    {
        if (width is < 0 or > 255)
            throw VbaErrors.Invalid();
        File(a).Line.Width = width;
    }
}
