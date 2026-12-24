namespace FreeSlate.Mashup;

/// <summary>Files and folders, which the host gives, as Excel's answers show them (questions/m/sources-files.txt).</summary>
static class FileSource
{
    const string Options = "optional options as nullable [optional PreserveLastAccessTimes = nullable logical]";

    static readonly MKeys Attributes = MKeys.Of("Content Type", "Kind", "Size", "ReadOnly", "Hidden", "System", "Directory", "Archive", "Device", "Normal", "Temporary", "SparseFile",
        "ReparsePoint", "Compressed", "Offline", "NotContentIndexed", "Encrypted", "ChangeTime", "SymbolicLink", "MountPoint");

    const string Told = "Name = text, Extension = text, #\"Date accessed\" = nullable datetime, #\"Date modified\" = nullable datetime, #\"Date created\" = nullable datetime, Attributes = nullable record, #\"Folder Path\" = text]";
    const string OfFiles = $"table [Content = binary, {Told} key #\"Folder Path\"+Name", OfFolder = $"table [Content = any, {Told} key Name";

    static readonly MTableType Files = (MTableType)LibraryBuilder.Type(OfFiles), Contents = (MTableType)LibraryBuilder.Type(OfFolder);

    static readonly MFunctionType Address = LibraryBuilder.Signature("() as any");

    public static void Add(LibraryBuilder to)
    {
        to.Function("File.Contents", $"(path as text, {Options}) as binary", c =>
        {
            Check(c);
            return File(c, Whole(c.Text(0)));
        });
        to.Function("Folder.Files", $"(path as text, {Options}) as {OfFiles}", c =>
        {
            Check(c);
            var path = Whole(c.Text(0));
            var layout = Layout(Files, path);
            return MTable.Stream(layout, () => Within(c, path).Where(f => !f.IsFolder).Select(f => Row(c, f, layout)));
        });
        to.Function("Folder.Contents", $"(path as text, {Options}) as {OfFolder}", c =>
        {
            Check(c);
            return FolderOf(c, Whole(c.Text(0)));
        });
    }

    static void Check(Call call)
    {
        if (call[1] is MRecord options && options.Names.FirstOrDefault(n => n != "PreserveLastAccessTimes") is { } name)
            throw new MException("DataSource.Error", $"There is no option \"{name}\" here.", options.Option(name));
    }

    /// <summary>
    /// A path as the host gets it: a whole one, from the drive, the other computer or "/" on, with one sort of separator and
    /// no steps back, so that a host can see by its beginning whether it gives it. White space around it does not count, and
    /// an address of a file is its path (measured).
    /// </summary>
    static string Whole(string given)
    {
        const string scheme = "file:///";
        var path = given.Trim();
        if (path.StartsWith(scheme, StringComparison.OrdinalIgnoreCase))
            path = Uri.UnescapeDataString(path[scheme.Length..]);
        if (path.Length == 0 || path.AsSpan().ContainsAny("?*\"|<>") || path.AsSpan().ContainsAnyInRange('\0', '\x1F'))
            throw MException.Expression("There can be no file or folder of such a name.", MText.Of(given));
        var isRooted = path is ['/', not '/', ..] or ['/'];
        if (!isRooted)
            path = path.Replace('/', '\\');
        // What stays whatever steps back follow it: "", "C:", or the two names after "\\".
        var parts = path.Split(isRooted ? '/' : '\\');
        var root = isRooted ? 1 : path is [(>= 'A' and <= 'Z') or (>= 'a' and <= 'z'), ':', '\\', ..] ? 1 : path.StartsWith(@"\\", StringComparison.Ordinal) && parts.Length >= 4 && parts[2].Length > 0 && parts[3].Length > 0 ? 4 : 0;
        if (root == 0)
            throw MException.Format("The path is a whole one, from the drive on.", MText.Of(given));
        var kept = new List<string>(parts[..root]);
        for (var i = root; i < parts.Length; i++)
        {
            if (parts[i] == ".." && kept.Count > root)
                kept.RemoveAt(kept.Count - 1);
            else if (parts[i] is not ("" or "." or ".."))
                kept.Add(parts[i]);
        }
        if (parts[^1] is "" or "." or ".." || kept.Count == root)
            kept.Add("");
        return string.Join(isRooted ? '/' : '\\', kept);
    }

    static (string Folder, string Name) Cut(string path)
    {
        path = path.TrimEnd('\\', '/');
        var cut = path.LastIndexOfAny(['\\', '/']) + 1;
        return (path[..cut], path[cut..]);
    }

    static MBinary File(Call call, string path)
    {
        // The same bytes whatever metadata they are given; its kind is not told of a file that is not there.
        var read = new Once<byte[]>(() => call.Ask(MText.Of(path), "file " + path, (h, cancel) => h.ReadFile(path, cancel), length: b => b.Length));
        var name = Cut(path).Name;
        return (MBinary)new MBinary(() => read.Value).WithMetadata(new MRecord(
            ("Content.Type", MDelayed.Of(() => read.Value == null ? MNull.Value : MText.Of(ContentType(name)))), ("Content.Uri", MFunction.Of(Address, _ => MText.Of(path))),
            ("Content.Name", MText.Of(name)), ("Headers", MRecord.Empty), ("Request.Options", MNull.Value), ("Response.Status", MNull.Value)));
    }

    /// <summary>What a table of files or folders says of itself besides its columns.</summary>
    static MTableType Layout(MTableType layout, string path)
    {
        var isDeep = layout == Files;
        var separator = path[0] == '/' ? "/" : "\\";
        return (MTableType)layout.WithMetadata(new MRecord(
        [
            ("Table.Folder", MLogical.True), ("Table.NavigationColumn", MText.Of("Content")), ("NavigationTable.NameColumn", MText.Of("Name")), ("NavigationTable.DataColumn", MText.Of("Content")),
            .. isDeep ? new (string, MReference)[] { ("NavigationTable.IsLeaf", MLogical.True) } : [],
            ("FileSystemTable.RootPath", MText.Of(path.EndsWith(separator, StringComparison.Ordinal) ? path : path + separator)), ("FileSystemTable.PathSeparator", MText.Of(separator)),
            ("FileSystemTable.HierarchicalNavigation", MLogical.Of(!isDeep)), ("FileSystemTable.NameColumn", MText.Of("Name")), ("FileSystemTable.ContentColumn", MText.Of("Content")),
            ("FileSystemTable.FolderPathColumn", MText.Of("Folder Path")),
        ]));
    }

    static MTable FolderOf(Call call, string path)
    {
        var layout = Layout(Contents, path);
        return MTable.Stream(layout, () => call.Ask(MText.Of(path), "folder " + path, (h, cancel) => h.ReadFolder(path, cancel)).Select(f => Row(call, f, layout)));
    }

    /// <summary>What a folder holds and all in it: its files first, then what lies in its folders.</summary>
    static IEnumerable<MashupFile> Within(Call call, string path)
    {
        // Links can make a folder part of itself: as deep no folder of a disk goes.
        var open = new Stack<(string Path, int Depth)>([(path, 0)]);
        while (open.TryPop(out var folder))
        {
            var found = call.Ask(MText.Of(folder.Path), "folder " + folder.Path, (h, cancel) => h.ReadFolder(folder.Path, cancel));
            foreach (var file in found)
            {
                if (!file.IsFolder)
                    yield return file;
            }
            if (folder.Depth > 256)
                continue;
            for (var i = found.Count - 1; i >= 0; i--)
            {
                if (found[i].IsFolder)
                    open.Push((found[i].Path, folder.Depth + 1));
            }
        }
    }

    static MRecord Row(Call call, MashupFile file, MTableType layout)
    {
        var (folder, name) = Cut(file.Path);
        var dot = name.LastIndexOf('.');
        return new MRecord(layout.Columns, MDelayed.Of(() => file.IsFolder ? FolderOf(call, file.Path) : File(call, file.Path)), MText.Of(name), MText.Of(file.IsFolder || dot < 0 ? "" : name[dot..]),
            Moment(file.Accessed), Moment(file.Modified), Moment(file.Created), Of(file, name), MText.Of(folder));
    }

    static MReference Moment(DateTime? moment) => moment is { } some ? new MDateTime(DateTime.SpecifyKind(some, DateTimeKind.Unspecified)) : MNull.Value;

    /// <summary>What the file system says of a file. Its kind is what Windows calls it, which only the program that registered it knows: the commonest are named here as measured.</summary>
    static MRecord Of(MashupFile file, string name)
    {
        var extension = name.LastIndexOf('.') is >= 0 and var dot ? name[(dot + 1)..].ToUpperInvariant() : "";
        var kind = file.IsFolder ? "Folder" : extension switch { "" => "File", "TXT" => "Text File", _ => extension + " File" };
        return new MRecord(Attributes, MText.Of(file.IsFolder ? "" : ContentType(name)), MText.Of(kind), file.IsFolder ? MNull.Value : MNumber.Of(file.Size), Is(FileAttributes.ReadOnly), Is(FileAttributes.Hidden),
            Is(FileAttributes.System), Is(FileAttributes.Directory), Is(FileAttributes.Archive), Is(FileAttributes.Device), Is(FileAttributes.Normal), Is(FileAttributes.Temporary),
            Is(FileAttributes.SparseFile), Is(FileAttributes.ReparsePoint), Is(FileAttributes.Compressed), Is(FileAttributes.Offline), Is(FileAttributes.NotContentIndexed),
            Is(FileAttributes.Encrypted), Moment(file.Modified), MLogical.False, MLogical.False);

        MReference Is(FileAttributes attribute) => MLogical.Of((file.Attributes & attribute) != 0);
    }

    /// <summary>The kind of a content by the ending of its name; an empty text for one that is not known.</summary>
    public static string ContentType(string name) => (name.LastIndexOf('.') is >= 0 and var dot ? name[(dot + 1)..].ToLowerInvariant() : "") switch
    {
        "txt" or "log" => "text/plain",
        "csv" => "text/csv",
        "json" => "application/json",
        "xml" => "text/xml",
        "htm" or "html" => "text/html",
        "css" => "text/css",
        "js" => "text/javascript",
        "pdf" => "application/pdf",
        "zip" => "application/x-zip-compressed",
        "gz" => "application/x-gzip",
        "xls" => "application/vnd.ms-excel",
        "xlsx" => "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "xlsm" => "application/vnd.ms-excel.sheet.macroEnabled.12",
        "xlsb" => "application/vnd.ms-excel.sheet.binary.macroEnabled.12",
        "xltx" => "application/vnd.openxmlformats-officedocument.spreadsheetml.template",
        "doc" => "application/msword",
        "docx" => "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        "ppt" => "application/vnd.ms-powerpoint",
        "pptx" => "application/vnd.openxmlformats-officedocument.presentationml.presentation",
        "png" => "image/png",
        "jpg" or "jpeg" => "image/jpeg",
        "gif" => "image/gif",
        "bmp" => "image/bmp",
        "svg" => "image/svg+xml",
        "tif" or "tiff" => "image/tiff",
        _ => "",
    };
}
