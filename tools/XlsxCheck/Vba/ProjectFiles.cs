using System.Diagnostics;
using System.IO.Compression;
using System.Text;
using FreeSlate.Opc;
using FreeSlate.Vba;
using FreeSlate.Vba.Forms;
using FreeSlate.Vba.Storage;

namespace XlsxCheck.Vba;

/// <summary>
/// The projects of all files of the machine's collections (workbooks of every kind, documents, decks) as the engine reads and
/// writes them: one nobody changes byte for byte the same; its texts put together again from what the engine tells of them; a
/// changed one read again as what it was with the change; its dialogs the same way; and damaged ones, cut short or with bytes changed,
/// refused or read, never more. Excel runs none of them. The controls that stand on sheets, pages and slides go the same way.
/// </summary>
public sealed class VbaFilesCommand : ICheckCommand
{
    public string Name => "vba-files";

    public string Help => "vba-files [name]… [--damage n]    the projects of macros of all files read, written unchanged and changed, read again, and n times damaged";

    public int Run(List<string> words, List<string> options)
    {
        var damage = options.Contains("--damage") && words.Count > 0 && int.TryParse(words[^1], out var times) ? times : 0;
        var filters = damage > 0 ? words[..^1] : words;
        var (projects, whole, modules, packed, dialogs, controls, damaged, refused) = (0, 0, 0, 0, 0, 0, 0, 0);
        var (alone, broken, declined) = (0, 0, 0);
        var said = new List<string>();
        var lines = new object();
        Parallel.ForEach(Files(filters), new ParallelOptions { MaxDegreeOfParallelism = 4 }, file =>
        {
            foreach (var (name, bytes, compound) in Projects(file))
            {
                var found = new List<string>();
                var (count, same, forms, inside) = (0, 0, 0, 0);
                var read = false;
                try
                {
                    var project = VbaProject.Read(bytes);
                    read = true;
                    (count, same) = Check(project, bytes, compound, found);
                    (forms, inside) = Dialogs(bytes, found);
                }
                catch (InvalidDataException e)
                {
                    found.Add("not read: " + e.Message);
                }
                catch (Exception e)
                {
                    found.Add("FAILED: " + e);
                }
                var (tries, no) = read && damage > 0 ? Damage(bytes, damage, found) : (0, 0);
                lock (lines)
                {
                    projects++;
                    if (found.Count == 0)
                        whole++;
                    (modules, packed, damaged, refused) = (modules + count, packed + same, damaged + tries, refused + no);
                    (dialogs, controls) = (dialogs + forms, controls + inside);
                    said.AddRange(found.Select(w => $"{name}: {w}"));
                }
            }
            var wrong = new List<string>();
            var (some, tried, left) = PartControls.Check(file, damage, wrong);
            lock (lines)
            {
                (alone, broken, declined) = (alone + some, broken + tried, declined + left);
                said.AddRange(wrong.Select(w => $"{NameOf(file)}: {w}"));
            }
        });
        said.Sort(StringComparer.Ordinal);
        foreach (var line in said)
            Console.WriteLine(line);
        Console.WriteLine($"{projects} projects, {whole} of them the same in every respect; {packed} of {modules} modules packed as Office packs them; {dialogs} dialogs with {controls} controls"
                          + (damage > 0 ? $"; {damaged} damaged ones, {refused} refused, the others read" : ""));
        Console.WriteLine($"{alone} controls on sheets, pages and slides" + (damage > 0 ? $"; {broken} damaged ones, {declined} refused, the others read" : ""));
        return said.Exists(s => s.Contains("FAILED", StringComparison.Ordinal)) ? 1 : 0;
    }

    /// <summary>The files of all collections, those whose path has one of some words.</summary>
    internal static List<string> Files(List<string> filters)
    {
        var downloads = Path.Combine(Repo.Data, "spec", "downloads");
        return new[] { Repo.Corpus, Repo.External, Repo.ExternalXls, Repo.ExternalXlsb, Path.Combine(downloads, "testdecks"), Path.Combine(downloads, "testdocs") }.Where(Directory.Exists)
            .SelectMany(f => Directory.EnumerateFiles(f, "*", SearchOption.AllDirectories)).Where(f => filters.Count == 0 || filters.Exists(w => f.Contains(w, StringComparison.OrdinalIgnoreCase)))
            .Order(StringComparer.Ordinal).ToList();
    }

    static string NameOf(string file) => Path.GetRelativePath(Path.Combine(Repo.Data, "spec", "downloads"), file).Replace('\\', '/');

    /// <summary>The projects in a file: a part of a package, a storage of a compound file, which then is given whole.</summary>
    internal static IEnumerable<(string Name, byte[] Bytes, bool Compound)> Projects(string file)
    {
        var name = NameOf(file);
        var head = new byte[512];
        using (var stream = File.OpenRead(file))
        {
            if (stream.ReadAtLeast(head, head.Length, throwOnEndOfStream: false) < head.Length)
                yield break;
        }
        if (CompoundFile.IsCompoundFile(head))
        {
            var bytes = File.ReadAllBytes(file);
            var found = false;
            try
            {
                found = VbaProject.Find(CompoundStorage.Read(bytes)) != null;
            }
            catch (InvalidDataException)
            {
            }
            if (found)
                yield return (name, bytes, true);
            yield break;
        }
        if (head[0] != 'P' || head[1] != 'K')
            yield break;
        var parts = new List<byte[]>();
        try
        {
            using var zip = ZipFile.OpenRead(file);
            foreach (var entry in zip.Entries.Where(e => e.FullName.EndsWith("vbaProject.bin", StringComparison.OrdinalIgnoreCase) && e.Length < 1 << 28))
            {
                using var stream = entry.Open();
                var copy = new MemoryStream();
                stream.CopyTo(copy);
                parts.Add(copy.ToArray());
            }
        }
        catch (InvalidDataException)
        {
        }
        foreach (var part in parts)
            yield return (name, part, false);
    }

    static (int Modules, int Packed) Check(VbaProject project, byte[] bytes, bool compound, List<string> said)
    {
        if (project.IsChanged)
            said.Add("changed as read");
        if (!compound && !project.ToArray().AsSpan().SequenceEqual(bytes))
            said.Add("written unchanged, but other bytes");
        var storage = project.ToStorage();
        if (!CompoundStorage.Read(storage.ToArray()).Same(storage))
            said.Add("the storage written anew reads otherwise");

        var code = storage.Storage("VBA")!;
        var records = VbaCompression.Expand(code.Stream("dir")!, 0, 1 << 27);
        var directory = VbaDirectory.Read(records);
        if (!Uncounted(directory.Write()).AsSpan().SequenceEqual(Uncounted(records)))
            said.Add("the directory written anew is another");
        var same = 0;
        foreach (var entry in directory.Modules)
        {
            var packed = code.Stream(entry.Stream)![(int)entry.Offset..];
            var text = VbaCompression.Expand(packed, 0, 1 << 27);
            var again = VbaCompression.Compress(text);
            if (again.AsSpan().SequenceEqual(packed))
                same++;
            if (!VbaCompression.Expand(again, 0, 1 << 27).AsSpan().SequenceEqual(text))
                said.Add($"the text of {entry.Name} packed and unpacked is another");
            // The lines of files from a Macintosh end otherwise, and some old ones say less about their classes.
            var (had, source) = (directory.Encoding.GetString(text), project[entry.Name]!.Source());
            if (source != had && source != had.Replace("\r\n", "\r").Replace('\n', '\r').Replace("\r", "\r\n") && had.Contains("VB_GlobalNameSpace", StringComparison.Ordinal) == entry.Procedures == false)
                said.Add($"the text of {entry.Name} put together again is another");
        }

        // A module more, one less: the rest reads as it was.
        var before = Describe(project);
        var added = project.Add(VbaModuleKind.Standard, "AddedModule", "Sub A()\r\nEnd Sub");
        added.Member("A").Description = "what it does";
        var changed = VbaProject.Read(project.ToArray());
        if (changed["AddedModule"] is not { Kind: VbaModuleKind.Standard, Code: "Sub A()\r\nEnd Sub\r\n" } found || found.Member("A").Description != "what it does")
            said.Add("the module added is another");
        else
            changed.Remove(found);
        if (Describe(changed) != before)
            said.Add("changed, the rest reads otherwise");
        project.Remove(added);
        if (project.IsChanged)
            said.Add("still changed after the change was taken back");
        return (directory.Modules.Count, same);
    }

    /// <summary>The dialogs of a project: stored again byte for byte, every structure of theirs put together again as long as it was, and changed ones read as what they are.</summary>
    static (int Dialogs, int Controls) Dialogs(byte[] bytes, List<string> said)
    {
        var project = VbaProject.Read(bytes);
        var (dialogs, controls) = (0, 0);
        foreach (var module in project.Modules.Where(m => m.Kind == VbaModuleKind.Form))
        {
            if (module.Form is not { } form)
            {
                said.Add($"the dialog of {module.Name} is missing");
                continue;
            }
            dialogs++;
            controls += form.All.Count();
            if (!form.Write(module.Designer!.Name).Same(module.Designer))
                said.Add($"the dialog of {module.Name} written unchanged is another");
            foreach (var record in form.All.Prepend(form).SelectMany(Records))
            {
                if (record.Build().Length != record.ToArray().Length)
                    said.Add($"a structure of the dialog of {module.Name} is not understood");
            }
        }
        if (dialogs == 0)
            return (0, 0);
        if (project.IsChanged)
            said.Add("changed by looking at its dialogs");

        // A control more in each dialog, and every text of the others another one.
        var wanted = new Dictionary<string, string>();
        foreach (var form in project.Modules.Select(m => m.Form).OfType<VbaForm>())
        {
            foreach (var control in form.All.Where(c => c.HasProperty("Caption")).ToList())
                control.Caption = "Changed & " + control.Caption;
            form.Add(VbaControlKind.Frame, "AddedFrame").Add(VbaControlKind.TextBox, "AddedText").Value = "added";
            wanted[form.Name] = Describe(form);
        }
        var again = VbaProject.Read(project.ToArray());
        foreach (var (name, text) in wanted)
        {
            if (Describe(again[name]!.Form!) != text)
                said.Add($"the changed dialog of {name} reads otherwise");
        }
        return (dialogs, controls);

    }

    /// <summary>The structures of a control.</summary>
    internal static IEnumerable<FormRecord> Records(VbaControl control) =>
        new[] { control.Site, control.Kind == VbaControlKind.Other ? null : control.Data, control.Look, control.Holder, control.StripSite, control.PagesRecord, control.FirstPage, control.Transition, control.Design }
            .OfType<FormRecord>().Concat(control.Columns);

    /// <summary>Everything the engine tells of a dialog, as text.</summary>
    public static string Describe(VbaControl control)
    {
        var text = new StringBuilder($"{control.Kind}");
        foreach (var name in control.PropertyNames)
        {
            text.Append(System.Globalization.CultureInfo.InvariantCulture, $"|{name}=").Append(control[name] switch
            {
                byte[] picture => Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(picture))[..16],
                IFormattable number => number.ToString(null, System.Globalization.CultureInfo.InvariantCulture),
                var other => other?.ToString() ?? "-",
            });
        }
        foreach (var tab in control.Tabs)
            text.Append($"|tab {tab.Name} {tab.Caption} {tab.ControlTipText} {tab.Tag} {tab.Accelerator} {tab.Visible} {tab.Enabled}");
        text.Append('\n');
        foreach (var inner in control.Controls)
            text.Append(Describe(inner));
        return text.ToString();
    }

    /// <summary>
    /// The directory without the numbers by which Office tells its versions apart (cookies), which are random, and without the names of modules
    /// in Unicode, which files of Office 97 and of a Macintosh lack.
    /// </summary>
    static byte[] Uncounted(byte[] records)
    {
        var copy = new List<byte>(records.Length);
        for (var at = 0; at + 6 <= records.Length;)
        {
            var (id, size) = (BitConverter.ToUInt16(records, at), BitConverter.ToUInt32(records, at + 2));
            var length = 6 + (id == 0x0009 ? 6 : (int)Math.Min(size, records.Length - at - 6));
            if (id is not (0x0013 or 0x002C or 0x0047))
                copy.AddRange(records.AsSpan(at, length));
            at += length;
        }
        return [.. copy];
    }

    /// <summary>Everything the engine tells of a project, as text.</summary>
    public static string Describe(VbaProject project)
    {
        var text = new StringBuilder($"{project.Name}|{project.Description}|{project.Constants}|{project.HelpFile}|{project.HelpContextId}|{project.CodePage}|{project.IsLocked}|{project.HasPassword}\n");
        foreach (var reference in project.References)
            text.Append($"{reference.Kind} {reference.Name} {reference.Id} {reference.Library} {reference.Version} {reference.Path} {reference.Title}\n");
        foreach (var module in project.Modules)
        {
            text.Append($"{module.Kind} {module.Name} {module.IsExposed} {module.HasDefaultInstance} {module.Description} {module.HelpContextId}\n{module.Code.ReplaceLineEndings("\n")}\n");
            foreach (var member in module.Members)
                text.Append($"  {member.Name}: {member.Description}|{member.ShortcutKey}|{member.Category}|{member.DispatchId}|{member.HelpContextId}\n");
            if (module.Designer is { } designer)
                text.Append(string.Join("\n", Streams(designer, "  ")) + "\n");
        }
        return text.ToString();

        static IEnumerable<string> Streams(CompoundStorage storage, string path) =>
            storage.Entries.SelectMany(e => e.Storage is { } inner ? Streams(inner, path + "/" + e.Name) : [$"{path}/{e.Name} {Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(e.Data!))[..16]}"]);
    }

    /// <summary>Damages a project again and again, always in the same ways: it is refused as damaged or read, and that soon.</summary>
    static (int Tries, int Refused) Damage(byte[] bytes, int times, List<string> said)
    {
        var random = new Random(bytes.Length);
        var refused = 0;
        var clock = new Stopwatch();
        for (var i = 0; i < times; i++)
        {
            var copy = (byte[])bytes.Clone();
            string how;
            switch (i % 4)
            {
                case 0:
                    copy = copy[..random.Next(copy.Length)];
                    how = $"cut to {copy.Length}";
                    break;
                case 1:
                    // A number of the tables, the directory or a record says something else.
                    var place = random.Next(copy.Length / 4) * 4;
                    var value = random.Next(4) switch { 0 => 0, 1 => -1, 2 => random.Next(1 << 12), _ => random.Next() };
                    BitConverter.TryWriteBytes(copy.AsSpan(place), value);
                    how = $"{value} at {place}";
                    break;
                case 2:
                    for (var n = 0; n < 8; n++)
                        copy[random.Next(copy.Length)] = (byte)random.Next(256);
                    how = "8 bytes";
                    break;
                default:
                    // The head of the file and its tables.
                    place = random.Next(Math.Min(copy.Length, 2048));
                    copy[place] = (byte)random.Next(256);
                    how = $"a byte at {place}";
                    break;
            }
            clock.Restart();
            try
            {
                var project = VbaProject.Read(copy);
                _ = Describe(project);
                foreach (var module in project.Modules)
                {
                    try
                    {
                        if (module.Form is { } form)
                        {
                            _ = Describe(form);
                            form.Add(VbaControlKind.MultiPage);
                        }
                    }
                    catch (InvalidDataException)
                    {
                        // The dialog alone is damaged: the project goes on with it as it is.
                    }
                }
                project.Add(VbaModuleKind.Standard, "AddedModule", "");
                _ = project.ToArray();
            }
            catch (InvalidDataException)
            {
                refused++;
            }
            catch (InvalidOperationException e) when (e.Message.Contains("AddedModule", StringComparison.Ordinal))
            {
            }
            catch (Exception e)
            {
                said.Add($"FAILED damaged ({how}): {e}");
            }
            if (clock.Elapsed.TotalSeconds > 5)
                said.Add($"FAILED damaged ({how}): took {clock.Elapsed.TotalSeconds:0} s");
        }
        return (times, refused);
    }
}
