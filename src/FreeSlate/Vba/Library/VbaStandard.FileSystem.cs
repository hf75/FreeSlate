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
            var letter = char.ToUpperInvariant(drive[0]);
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
            var (from, to) = (files.Whole(Text(a, 0)), files.Whole(Text(a, 1)));
            if (files.System.Find(from) is not { IsFolder: false })
                throw VbaErrors.Raise(VbaErrors.FileNotFound);
            if (files.IsOpen(from) || files.IsOpen(to))
                throw VbaErrors.Raise(VbaErrors.PermissionDenied);
            files.System.Copy(from, to);
        }, "Copies a file.");
        m.Function("FileDateTime(PathName As String)", a => VbaValue.Date(There(a).Modified), "When a file was last changed.");
        m.Function("FileLen(PathName As String) As Long", a => unchecked((int)There(a).Length), "The bytes of a file.");
        m.Function("FreeFile([RangeNumber]) As Integer", a => VbaValue.Integer((short)a.Machine.Files.Free(Long(a, 0) is var range and (0 or 1) ? range : throw VbaErrors.Invalid())), "A number no file is open with.");
        m.Function("GetAttr(PathName As String) As VbFileAttribute", a => (int)There(a).Attributes & 0x37 | (There(a).IsFolder ? 16 : 0), "Whether a file is read-only, hidden, a folder …");
        m.Sub("Kill(PathName)", a =>
        {
            var files = a.Machine.Files;
            var path = Text(a, 0);
            var last = path.AsSpan().LastIndexOfAny("\\/:");
            if (path.AsSpan(last + 1).IndexOfAny("*?") < 0)
            {
                Delete(files.Whole(path));
                return;
            }
            var folder = files.Whole(last < 0 ? "." : path[..(last + 1)]);
            var names = files.System.List(folder).Where(i => !i.IsFolder && FilePaths.Fits(i.Name, path[(last + 1)..])).ToList();
            if (names.Count == 0)
                throw VbaErrors.Raise(VbaErrors.FileNotFound);
            foreach (var file in names)
                Delete(folder + (folder.EndsWith('\\') ? "" : "\\") + file.Name);

            void Delete(string whole)
            {
                if (files.System.Find(whole) is not { IsFolder: false })
                    throw VbaErrors.Raise(VbaErrors.FileNotFound);
                if (files.IsOpen(whole))
                    throw VbaErrors.Raise(VbaErrors.PermissionDenied);
                files.System.Delete(whole);
            }
        }, "Deletes files.");
        m.Function("Loc(FileNumber As Integer) As Long", a => unchecked((int)File(a).Location), "How far a file was read or written.");
        m.Function("LOF(FileNumber As Integer) As Long", a => unchecked((int)File(a).Stream.Length), "The bytes of an open file.");
        m.Sub("MkDir(Path As String)", a =>
        {
            var files = a.Machine.Files;
            var whole = files.Whole(Text(a, 0));
            if (files.System.Find(whole) != null)
                throw VbaErrors.Raise(VbaErrors.PathAccess);
            files.System.CreateFolder(whole);
        }, "Makes a folder.");
        m.Sub("Reset", a => a.Machine.Files.CloseAll(), "Closes all files.");
        m.Sub("RmDir(Path As String)", a =>
        {
            var files = a.Machine.Files;
            var whole = files.Whole(Text(a, 0));
            if (files.System.Find(whole) is not { IsFolder: true })
                throw VbaErrors.Raise(VbaErrors.PathNotFound);
            if (files.System.List(whole).Count > 0)
                throw VbaErrors.Raise(VbaErrors.PathAccess);
            files.System.Delete(whole);
        }, "Removes an empty folder.");
        m.Function("Seek(FileNumber As Integer) As Long", a => unchecked((int)File(a).Next), "The place in a file where the next statement reads or writes.");
        m.Sub("SetAttr(PathName As String, Attributes As VbFileAttribute)", a =>
        {
            var attributes = Long(a, 1);
            if ((attributes & ~0x27) != 0)
                throw VbaErrors.Invalid();
            There(a);
            a.Machine.Files.System.SetAttributes(a.Machine.Files.Whole(Text(a, 0)), attributes == 0 ? FileAttributes.Normal : (FileAttributes)attributes);
        }, "Makes a file read-only, hidden …");
    }

    static OpenFile File(in VbaArguments a, int index = 0) => a.Machine.Files[(int)a[index].bits];

    static VbaFileInfo There(in VbaArguments a) => a.Machine.Files.System.Find(a.Machine.Files.Whole(Text(a, 0))) ?? throw VbaErrors.Raise(VbaErrors.FileNotFound);

    /// <summary>What Office's object browser hides: Array, Input, and the addresses of variables, which there are none of here.</summary>
    static void DescribeHidden(VbaModuleBuilder m)
    {
        DescribeForms(m);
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
