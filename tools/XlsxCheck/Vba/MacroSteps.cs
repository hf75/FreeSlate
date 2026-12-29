using System.Diagnostics;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using FreeSlate;
using FreeSlate.Opc;
using FreeSlate.Vba;
using FreeSlate.Xlsx;

namespace XlsxCheck.Vba;

/// <summary>
/// Projects of macros in workbooks without Excel: begun, changed, saved by the kind of file, following the sheets, undone; their
/// names, protection, texts in other scripts, exported and imported modules, damaged files. What Excel does was measured.
/// </summary>
public sealed class MacroSteps : SmallSteps
{
    public override string Name => "macros";

    public override void Run(string folder)
    {
        foreach (var steps in new[] { () => Begun(folder), Named, Followed, Undone, Told, Locked, Scripts, () => Exported(folder), Damaged, () => Signed(folder) })
        {
            try
            {
                steps();
            }
            catch (Exception e)
            {
                Is("the steps go through", "", e.ToString());
            }
        }
    }

    static Workbook Saved(Workbook book) => Workbook.Open(book.ToArray());

    static string Names(Workbook book) => string.Join(" ", book.Macros?.Modules.Select(m => m.Name) ?? ["none"]);

    static string CodeNames(Workbook book) => book.CodeName + ": " + string.Join(" ", book.Sheets.Select(s => s.CodeName ?? "-"));

    void Begun(string folder)
    {
        using var book = Workbook.Create();
        Is("a new workbook has no macros", true, book.Macros == null);
        book.AddSheet("Two");
        var project = book.AddMacros();
        Is("the modules of a new project", "ThisWorkbook Sheet1 Sheet2", Names(book));
        Is("the code names", "ThisWorkbook: Sheet1 Sheet2", CodeNames(book));
        Is("the same project", true, ReferenceEquals(project, book.AddMacros()));
        Is("its libraries", "stdole Office", string.Join(" ", project.References.Select(r => r.Name)));
        book.Sheets[0].Module!.Code = "Private Sub Worksheet_Change(ByVal Target As Range)\nEnd Sub";
        project.Add(VbaModuleKind.Standard, "Module1", "Sub Act()\r\nEnd Sub\r\n");
        project.Add(VbaModuleKind.Class, "Bag").Code = "Public Count As Long";

        var path = Path.Combine(folder, "macros.xlsm");
        book.Save(path);
        using (var again = Workbook.Open(path))
        {
            Is("saved and opened", "ThisWorkbook Sheet1 Sheet2 Module1 Bag", Names(again));
            Is("the code behind a sheet", "Private Sub Worksheet_Change(ByVal Target As Range)\r\nEnd Sub\r\n", again.Sheets[0].Module!.Code);
            Is("the class is one of classes alone", (false, false), (again.Macros!["Bag"]!.IsExposed, again.Macros["Bag"]!.HasDefaultInstance));
            Is("a document has an object", (true, true), (again.Module!.IsExposed, again.Module.HasDefaultInstance));
            Is("nothing changed", false, again.Macros!.IsChanged);
            Is("the same bytes", true, again.ReadPart("/xl/vbaProject.bin")!.AsSpan().SequenceEqual(Workbook.Open(again.ToArray()).ReadPart("/xl/vbaProject.bin")));
        }
        Is("a file that may hold macros", "application/vnd.ms-excel.sheet.macroEnabled.main+xml", MainType(book.ToArray()));

        path = Path.Combine(folder, "macros.xlsx");
        book.Save(path);
        using (var plain = Workbook.Open(path))
        {
            Is("a file without macros", true, plain.Macros == null && !plain.PartNames.Any(p => p.Contains("vba", StringComparison.OrdinalIgnoreCase)));
            Is("its code names stay", "ThisWorkbook: Sheet1 Sheet2", CodeNames(plain));
            Is("its kind", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml", MainType(File.ReadAllBytes(path)));
            plain.AddMacros();
            Is("a new project takes the names there are", "ThisWorkbook Sheet1 Sheet2", Names(plain));
        }
        Is("the workbook keeps them", "ThisWorkbook Sheet1 Sheet2 Module1 Bag", Names(book));

        // A sheet that is added has no module until somebody asks for it.
        var added = book.AddSheet("Three");
        Is("an added sheet", (null, null), (added.CodeName, added.Module));
        book.AddMacros();
        Is("gets its module", "Sheet3", added.Module?.Name);
        book.RemoveMacros();
        using (var gone = Saved(book))
            Is("taken out", (true, "ThisWorkbook: Sheet1 Sheet2 Sheet3"), (gone.Macros == null, CodeNames(gone)));

        using var german = Workbook.Create("Tabelle1");
        german.Culture = Culture.Get("de-DE");
        german.AddMacros();
        Is("named in German", "DieseArbeitsmappe Tabelle1", Names(german));
    }

    static string MainType(byte[] file)
    {
        using var zip = new ZipArchive(new MemoryStream(file));
        using var reader = new StreamReader(zip.GetEntry("[Content_Types].xml")!.Open());
        var text = reader.ReadToEnd();
        var at = text.IndexOf("ContentType=\"", text.IndexOf("/xl/workbook.xml", StringComparison.Ordinal), StringComparison.Ordinal) + 13;
        return text[at..text.IndexOf('"', at)];
    }

    void Named()
    {
        using var book = Workbook.Create();
        book.AddSheet("Two");
        var project = book.AddMacros();
        project.Name = "MyProject";
        project.Add(VbaModuleKind.Standard, "Module1");
        var sheet = book.Sheets[1];
        foreach (var name in new[] { "Good_1", "\u00C4rger", "VBAProject", "Application", "Beep", new string('x', 31), "Range", "Property", "Step", "Text", "vb", "Object", "Name", "Line", "Error", "a\u00B2", "\u20AC", "x1_" })
        {
            sheet.CodeName = name;
            Is($"the name {name}", (name, name), (sheet.CodeName, sheet.Module!.Name));
        }
        foreach (var name in new[] { "1abc", "_abc", "a b", "a-b", "Sheet1", "SHEET1", "Module1", "MyProject", "ThisWorkbook", "Sub", "Next", "String", "Excel", "Me", new string('x', 32), "", "Good.1", "x$", "Get", "Attribute", "Date", "Len", "Abs", "VBA", "stdole",
                     "\u65E5\u672C", "Input", "Rem", "True", "Debug", "Print", "Any", "\u0416" })
            Refused<InvalidOperationException>($"the name '{name}'", () => sheet.CodeName = name);
        sheet.Module!.Name = "Other";
        Is("the sheet follows its module", "Other", sheet.CodeName);
        book.CodeName = "Book";
        Is("the workbook and its module", ("Book", "Book"), (book.CodeName, book.Module!.Name));
        project.Name = "Elsewhere";
        Refused<InvalidOperationException>("a project named as a module", () => project.Name = "Module1");
        Refused<InvalidOperationException>("a module named as one there is", () => project.Add(VbaModuleKind.Class, "module1"));
        Refused<InvalidOperationException>("removing the module of a sheet", () => project.Remove(sheet.Module!));
        using var again = Saved(book);
        Is("saved with their names", ("Book: Sheet1 Other", "Book Sheet1 Other Module1"), (CodeNames(again), Names(again)));

        // Without a project a sheet can have a name too.
        using var plain = Workbook.Create();
        plain.Sheets[0].CodeName = "Data";
        plain.CodeName = "Whole";
        plain.AddSheet("Two");
        Refused<InvalidOperationException>("a name another sheet has", () => plain.Sheets[1].CodeName = "data");
        Is("names without macros", "Whole: Data -", CodeNames(Saved(plain)));
    }

    void Followed()
    {
        using var book = Workbook.Create();
        foreach (var name in new[] { "S2", "S3", "S4", "S5", "S6", "S7" })
            book.AddSheet(name);
        var project = book.AddMacros();
        var names = new[] { "Data", "Data9", "Data10", "x_", "MySheet007", "A1B", new string('y', 31) };
        for (var i = 0; i < names.Length; i++)
            book.Sheets[i].CodeName = names[i];
        project.Add(VbaModuleKind.Standard, "Data11");
        book.Sheets[0].Module!.Code = "Public Sub Click()\r\nEnd Sub\r\n";
        book.Sheets[0].Module!.Member("Click").Description = "clicked";
        string Copies(int at)
        {
            var copy = book.CopySheet(book.Sheets[at]);
            return copy.CodeName + " " + book.CopySheet(copy).CodeName;
        }
        // Measured with Excel, one after the other.
        Is("copies of Data", "Data1 Data2", Copies(0));
        Is("copies of Data9", "Data12 Data13", Copies(1));
        Is("copies of Data10", "Data14 Data15", Copies(2));
        Is("copies of x_", "x_1 x_2", Copies(3));
        Is("copies of MySheet007", "MySheet008 MySheet009", Copies(4));
        Is("copies of A1B", "A1B1 A1B2", Copies(5));
        Refused<InvalidOperationException>("a copy whose name would be too long", () => book.CopySheet(book.Sheets[6]));
        var copied = book.Sheets.First(s => s.CodeName == "Data1").Module!;
        Is("the code goes along", ("Public Sub Click()\r\nEnd Sub\r\n", "clicked"), (copied.Code, copied.Member("Click").Description));

        book.DeleteSheet(book.Sheets[1]);
        Is("a sheet takes its module along", true, project["Data9"] == null);
        var plain = book.AddSheet("Plain");
        Is("the copy of a sheet without a module", null, book.CopySheet(plain).CodeName);
        using var again = Saved(book);
        Is("all of it saved", CodeNames(book), CodeNames(again));
        Is("with its modules", Names(book), Names(again));
        Is("no two sheets have a name", true, again.Sheets.Where(s => s.CodeName != null).GroupBy(s => s.CodeName, StringComparer.OrdinalIgnoreCase).All(g => g.Count() == 1));

        // A sheet with a name and no macros: the copy has none.
        using var nameless = Workbook.Create();
        nameless.Sheets[0].CodeName = "Data";
        Is("a copy without macros", null, nameless.CopySheet(nameless.Sheets[0]).CodeName);
    }

    void Undone()
    {
        using var book = Workbook.Create();
        book.History.Begin("macros");
        var project = book.AddMacros();
        var module = project.Add(VbaModuleKind.Standard, "Module1", "Sub A()\r\nEnd Sub\r\n");
        book.History.Begin("code");
        module.Code = "Sub B()\r\nEnd Sub\r\n";
        book.History.Begin("name");
        book.Sheets[0].CodeName = "Data";
        book.History.Begin("copy");
        book.CopySheet(book.Sheets[0]);
        Is("before undoing", "ThisWorkbook Data Module1 Data1", Names(book));
        book.History.Undo();
        Is("the copy undone", ("ThisWorkbook Data Module1", "ThisWorkbook: Data"), (Names(book), CodeNames(book)));
        book.History.Undo();
        Is("the name undone", ("ThisWorkbook Sheet1 Module1", "ThisWorkbook: Sheet1"), (Names(book), CodeNames(book)));
        book.History.Undo();
        Is("the code undone", "Sub A()\r\nEnd Sub\r\n", module.Code);
        book.History.Undo();
        Is("the macros undone", (true, ": -"), (book.Macros == null, CodeNames(book)));
        Is("nothing more", false, book.History.CanUndo);
        for (var i = 0; i < 4; i++)
            Is("done again", true, book.History.Redo());
        Is("all done again", ("ThisWorkbook Data Module1 Data1", "Sub B()\r\nEnd Sub\r\n"), (Names(book), book.Macros!["Module1"]!.Code));

        // A project of a file: looking at it is no step, and undoing gives its bytes back.
        using var file = Saved(book);
        var bytes = file.ReadPart("/xl/vbaProject.bin")!;
        file.History.Begin("look");
        _ = file.Macros!.Modules[0].Code;
        Is("looking is no step", false, file.History.CanUndo);
        file.History.Begin("change");
        file.Macros["Module1"]!.Member("B").ShortcutKey = 'k';
        Is("a key is a step", true, file.History.CanUndo);
        file.History.Undo();
        Is("undone to the file's bytes", (false, true), (file.Macros.IsChanged, Workbook.Open(file.ToArray()).ReadPart("/xl/vbaProject.bin")!.AsSpan().SequenceEqual(bytes)));
        file.History.Begin("remove");
        file.RemoveMacros();
        Is("removed", null, file.Macros);
        file.History.Undo();
        Is("back again", "ThisWorkbook Data Module1 Data1", Names(file));
    }

    void Told()
    {
        using var book = Workbook.Create();
        var project = book.AddMacros();
        (project.Name, project.Description, project.HelpFile, project.HelpContextId, project.Constants) = ("Tools", "what \"it\" does", "help.chm", 9, "Trial = 1 : Level = -2");
        var module = project.Add(VbaModuleKind.Standard, "Module1", "Option Explicit\r\nPublic Const Most = 3, Least = 1\r\nFunction Twice(x)\r\n    Twice = 2 * x\r\nEnd Function\r\nSub Act()\r\nEnd Sub\r\nPublic Sub Long _\r\n    (a)\r\nEnd Sub\r\n");
        module.Description = "a module";
        module.Member("Twice").Description = "two\r\nlines, C:\\temp and \"quotes\"";
        module.Member("Twice").Category = 1;
        module.Member("act").ShortcutKey = 'K';
        module.Member("Most").Description = "a constant";
        module.Member("Long").HelpContextId = 7;
        module.Member("Gone").Description = "nothing declares it";
        Refused<InvalidOperationException>("a key that is no letter", () => module.Member("Act").ShortcutKey = '5');
        var bag = project.Add(VbaModuleKind.Class, "Bag", "Public Property Get Value()\r\nEnd Property\r\nPublic Property Let Value(x)\r\nEnd Property\r\nPublic Function NewEnum() As IUnknown\r\nEnd Function\r\n");
        bag.Member("Value").IsDefault = true;
        bag.Member("NewEnum").IsEnumerator = true;
        project.AddReference(VbaReference.To("Scripting", new Guid("420B2830-E718-11CF-893D-00A0C9054228"), 1, 0, "Microsoft Scripting Runtime"));
        project.AddReference(VbaReference.ToProject("Library", @"C:\tools.xlam"));
        Refused<InvalidOperationException>("a library twice", () => project.AddReference(VbaReference.To("Again", new Guid("420B2830-E718-11CF-893D-00A0C9054228"), 1, 0)));
        Refused<InvalidOperationException>("a library named as a module", () => project.AddReference(VbaReference.To("Bag", Guid.NewGuid(), 1, 0)));

        using var again = Saved(book);
        var read = again.Macros!;
        Is("the project", ("Tools", "what \"it\" does", "help.chm", 9, "Trial = 1 : Level = -2"), (read.Name, read.Description, read.HelpFile, read.HelpContextId, read.Constants));
        var had = read["Module1"]!;
        Is("a module's description", "a module", had.Description);
        Is("a function's", ("two\r\nlines, C:\\temp and \"quotes\"", 1, null), (had.Member("Twice").Description, had.Member("Twice").Category, had.Member("Twice").ShortcutKey));
        Is("a macro's key", ('K', 14), (had.Member("Act").ShortcutKey ?? ' ', had.Member("Act").Category));
        Is("a constant's description", "a constant", had.Member("Most").Description);
        Is("the topic of help", 7, had.Member("Long").HelpContextId);
        Is("what nothing declares is forgotten", false, had.Members.Any(m => m.Name == "Gone"));
        Is("the code without the lines", module.Code, had.Code);
        Is("the member an object stands for", (true, true), (read["Bag"]!.Member("Value").IsDefault, read["Bag"]!.Member("NewEnum").IsEnumerator));
        Is("a reference", (VbaReferenceKind.Library, (1, 0), "Microsoft Scripting Runtime"), (read.References[2].Kind, read.References[2].Version, read.References[2].Title));
        Is("a reference to a project", (VbaReferenceKind.Project, @"C:\tools.xlam", "Library"), (read.References[3].Kind, read.References[3].Path, read.References[3].Name));
        Is("a reference taken out", (true, 3), (read.RemoveReference(read.References[3]), read.References.Count));
    }

    void Locked()
    {
        using var book = Workbook.Create();
        var project = book.AddMacros();
        Is("without a password", (false, false, true), (project.HasPassword, project.IsLocked, project.CheckPassword("")));
        project.Protect("Geheim\u00E4");
        using var again = Saved(book);
        var read = again.Macros!;
        Is("protected", (true, true), (read.HasPassword, read.IsLocked));
        Is("the code can be read", "", read.Modules[0].Code);
        Is("its password", (true, false, false), (read.CheckPassword("Geheim\u00E4"), read.CheckPassword("geheim\u00E4"), read.CheckPassword("")));
        Refused<PasswordException>("taken off with another", () => read.Unprotect("x"));
        Refused<InvalidOperationException>("protected twice", () => read.Protect("y"));
        read.Add(VbaModuleKind.Standard, "Module1");
        using (var changed = Saved(again))
            Is("changed, it stays protected", (true, true, true), (changed.Macros!.HasPassword, changed.Macros.IsLocked, changed.Macros.CheckPassword("Geheim\u00E4")));
        read.Unprotect("Geheim\u00E4");
        Is("taken off", (false, false), (Saved(again).Macros!.HasPassword, Saved(again).Macros!.IsLocked));
        read.Protect("open", locked: false);
        Is("a password, and open", (true, false, true), (Saved(again).Macros!.HasPassword, Saved(again).Macros!.IsLocked, Saved(again).Macros!.CheckPassword("open")));
    }

    void Scripts()
    {
        foreach (var (page, text) in new[] { (1251, "\u041F\u0440\u0438\u0432\u0435\u0442"), (932, "\u65E5\u672C\u8A9E"), (1253, "\u039A\u03B1\u03BB\u03B7\u03BC\u03AD\u03C1\u03B1"), (936, "\u4F60\u597D"), (949, "\uC548\uB155"), (1255, "\u05E9\u05DC\u05D5\u05DD"), (1252, "Gr\u00FC\u00DFe \u20AC"), (65001, "\u65E5 \u0416 \uD83D\uDE00") })
        {
            var project = new VbaProject { CodePage = page, Description = text, Constants = "A = 1" };
            var module = project.Add(VbaModuleKind.Standard, "Module1", $"' {text}\r\nSub A()\r\n    MsgBox \"{text}\"\r\nEnd Sub\r\n");
            module.Member("A").Description = text;
            if (page is 1251 or 932)
                project.Add(VbaModuleKind.Standard, text, "");
            var again = VbaProject.Read(project.ToArray());
            Is($"code page {page}", (page, text, module.Code, text), (again.CodePage, again.Description, again["Module1"]!.Code, again["Module1"]!.Member("A").Description));
            if (page is 1251 or 932)
                Is($"a module's name in code page {page}", true, again[text] != null);
        }
        Refused<ArgumentOutOfRangeException>("a code page there is not", () => new VbaProject().CodePage = 12345);
        var narrow = new VbaProject { CodePage = 1252 };
        narrow.Add(VbaModuleKind.Standard, "Module1", "' \u0416\r\n");
        Is("a sign the code page has not", "' ?\r\n", VbaProject.Read(narrow.ToArray())["Module1"]!.Code);
    }

    void Exported(string folder)
    {
        using var book = Workbook.Create();
        var project = book.AddMacros();
        var module = project.Add(VbaModuleKind.Standard, "Module1", "Sub Act()\r\nEnd Sub\r\n");
        module.Member("Act").ShortcutKey = 'q';
        Is("a module's file", "Attribute VB_Name = \"Module1\"\r\nSub Act()\r\nAttribute Act.VB_ProcData.VB_Invoke_Func = \"q\\n14\"\r\nEnd Sub\r\n", Encoding.Latin1.GetString(module.Export().Content));
        var bag = project.Add(VbaModuleKind.Class, "Bag", "Public Count As Long\r\n");
        Is("a class's file", "VERSION 1.0 CLASS\r\nBEGIN\r\n  MultiUse = -1  'True\r\nEND\r\nAttribute VB_Name = \"Bag\"\r\nAttribute VB_GlobalNameSpace = False\r\nAttribute VB_Creatable = False\r\nAttribute VB_PredeclaredId = False\r\nAttribute VB_Exposed = False\r\n"
                             + "Public Count As Long\r\n", Encoding.Latin1.GetString(bag.Export().Content));
        var path = Path.Combine(folder, "Bag.cls");
        bag.Export(path);
        module.Export(Path.Combine(folder, "Module1.bas"));
        Is("imported beside one of the name", ("Bag1", VbaModuleKind.Class, "Public Count As Long\r\n"), project.Import(path) is var made ? (made.Name, made.Kind, made.Code) : default);
        made = project.Import(Path.Combine(folder, "Module1.bas"));
        Is("a number behind the number", ("Module11", 'q'), (made.Name, made.Member("Act").ShortcutKey ?? ' '));
        Is("a sheet's module gives a class", (VbaModuleKind.Class, "Sheet11", true), project.Import(book.Sheets[0].Module!.Export()) is var sheet ? (sheet.Kind, sheet.Name, sheet.HasDefaultInstance) : default);
        Is("a text somebody wrote", ("Tools", VbaModuleKind.Standard, "Sub A()\nEnd Sub"), project.Import(new VbaModuleFile("Tools.bas", "Sub A()\nEnd Sub"u8.ToArray())) is var own ? (own.Name, own.Kind, own.Code) : default);
        Is("all of it saved", Names(book), Names(Saved(book)));
    }

    void Damaged()
    {
        using var book = Workbook.Create();
        book.AddMacros().Add(VbaModuleKind.Standard, "Module1", "Sub A()\r\nEnd Sub\r\n");
        using var file = Saved(book);
        var good = file.ReadPart("/xl/vbaProject.bin")!;
        foreach (var length in new[] { 0, 7, 511, 512, 1024, good.Length / 2, good.Length - 512 })
            Refused<InvalidDataException>($"cut to {length}", () => VbaProject.Read(good[..length]));

        // A chain of sectors that runs in a circle, a table that lies outside.
        foreach (var (at, value) in new[] { (0x30, 0x7FFFFFFF), (0x4C, 0x00FFFFFF), (0x3C, 0x00FFFFFF) })
        {
            var bad = (byte[])good.Clone();
            BitConverter.TryWriteBytes(bad.AsSpan(at), value);
            Refused<InvalidDataException>($"0x{value:X} at 0x{at:X}", () => VbaProject.Read(bad));
        }
        for (var sector = 0; sector < 8; sector++)
        {
            var bad = (byte[])good.Clone();
            var table = (BitConverter.ToInt32(good, 0x4C) + 1) * 512;
            BitConverter.TryWriteBytes(bad.AsSpan(table + 4 * sector), sector);
            Steps1($"a circle at sector {sector}", bad);
        }

        var broken = good[..(good.Length / 2)];
        file.WritePart("/xl/vbaProject.bin", broken);
        Refused<InvalidDataException>("a workbook's damaged project", () => _ = file.Macros);
        file.AddSheet("More");
        file.CopySheet(file.Sheets[0]);
        file.DeleteSheet(file.Sheets[0]);
        using var kept = Saved(file);
        Is("the workbook goes on with it", true, kept.ReadPart("/xl/vbaProject.bin")!.AsSpan().SequenceEqual(broken));
        file.WritePart("/xl/vbaProject.bin", good);
        Is("another project given to it", "ThisWorkbook Sheet1 Module1", Names(file));

        void Steps1(string what, byte[] bytes)
        {
            var clock = System.Diagnostics.Stopwatch.StartNew();
            var fine = false;
            try
            {
                _ = VbaProject.Read(bytes);
                fine = true;
            }
            catch (InvalidDataException)
            {
                fine = true;
            }
            Is(what, true, fine && clock.Elapsed.TotalSeconds < 5);
        }
    }

    /// <summary>Signatures: who signed, whether the project is the one that was signed, and that they stay with a project nobody changes and go with a change.</summary>
    void Signed(string folder)
    {
        using var book = Workbook.Create();
        var project = book.AddMacros();
        project.Add(VbaModuleKind.Standard, "Module1", "Sub A()\r\nEnd Sub\r\n").Member("A").Description = "does nothing";
        project.Add(VbaModuleKind.Form, "Dialog").Form!.Add(VbaControlKind.Frame).Add(VbaControlKind.TextBox);
        var file = book.ToArray();
        var original = Project(file);
        var signer = new ProjectSigner(ProjectSigner.Certificate("CN=A signer, O=Example"));

        using var signed = Workbook.Open(ProjectSigner.Attach(file, All(signer)));
        Is("a signature of every kind", "Legacy: A signer|Agile: A signer|V3: A signer", string.Join('|', signed.Macros!.Signatures));
        Is("the certificate", true, signed.Macros.Signatures[0].Certificate!.Bytes.Span.SequenceEqual(signer.Signer.RawData));
        signed.Sheets[0].SetValue(0, 0, 5);
        using (var again = Workbook.Open(signed.ToArray()))
            Is("cells do not touch the signatures", (3, true), (again.Macros!.Signatures.Count, again.Macros.Signatures.All(s => s.Holds)));
        signed.Macros["Module1"]!.Code = "Sub B()\r\nEnd Sub\r\n";
        Is("a change of the code drops them", 0, signed.Macros.Signatures.Count);
        Is("and their parts", false, Workbook.Open(signed.ToArray()).PartNames.Any(p => p.Contains("ignature", StringComparison.Ordinal) || p.EndsWith("vbaProject.bin.rels", StringComparison.Ordinal)));
        signed.Macros["Module1"]!.Code = "Sub A()\r\nEnd Sub\r\n";
        Is("the code as it was has them again", 3, signed.Macros.Signatures.Count);
        signed.RemoveMacros();
        Is("no parts are left without the project", false, Workbook.Open(signed.ToArray()).PartNames.Any(p => p.Contains("vba", StringComparison.OrdinalIgnoreCase)));

        // Signed was the project as it is above; the file has another one: every kind of signature sees more of it.
        Holding("another line of code", "", p => p["Module1"]!.Code = "Sub B()\r\nEnd Sub\r\n");
        Holding("another control in the dialog", "Legacy", p => p["Dialog"]!.Form!.Add(VbaControlKind.Label));
        Holding("another description of a procedure", "Legacy Agile", p => p["Module1"]!.Member("A").Description = "does something");
        Holding("the same project", "Legacy Agile V3", p => { });

        // Ways to sign, and signatures that are none.
        var service = ProjectSigner.Certificate("CN=A clock", purpose: "1.3.6.1.5.5.7.3.8");
        Is("a time stamp", signer.Time, One(signer with { Service = service }).Time);
        Is("the newer kind of time stamp", signer.Time, One(signer with { Service = service, Token = true }).Time);
        Is("none", null, One(signer).Time);
        Is("a key on a curve", "Legacy: Curve", One(new ProjectSigner(ProjectSigner.Certificate("CN=Curve", curve: true))).ToString());
        Is("something else is signed", "The macros were changed after they were signed.", One(signer with { Before = b => [.. b, 1] }).Findings.Single());
        var broken = signer.Sign(VbaSignatureKind.Legacy, original);
        broken[36 + BitConverter.ToInt32(broken) - 9] ^= 1;
        Is("another signature than the key's", "The signature was not made with the certificate it has, or it was changed.", Of((VbaSignatureKind.Legacy, broken)).Findings.Single());
        Is("no signature at all", "Legacy: , The signature is damaged.", Of((VbaSignatureKind.Legacy, new byte[100])).ToString());
        // To look whether a number of 16384 bits could be a key's would take ten seconds.
        using (var another = RSA.Create(2048))
        {
            var large = new ProjectSigner(Checks.OdfSignatureSteps.LargeCertificate(another)) { Key = another };
            var watch = Stopwatch.StartNew();
            Is("the largest key there is", "The signature was not made with the certificate it has, or it was changed.", string.Join('|', One(large).Findings.Take(1)));
            Is("the largest key there is, soon", true, watch.Elapsed < TimeSpan.FromSeconds(6));
        }

        // Old workbooks have the signature among their properties, documents and decks as workbooks do.
        var path = Path.Combine(folder, "signed.xls");
        using (var plain = Workbook.Create())
            plain.Save(path);
        var old = CompoundStorage.Read(File.ReadAllBytes(path));
        old.Add(CompoundStorage.Read(original).As("_VBA_PROJECT_CUR"));
        var values = new (uint Property, byte[] Value)[] { (0x18, Headed(VbaSignatureKind.Legacy)), (0x19, Headed(VbaSignatureKind.Agile)), (0x1E, Headed(VbaSignatureKind.V3)) };
        var properties = new PropertySet(PropertySet.DocumentSummary);
        properties.Values.AddRange(values.Select(v => (v.Property, (object)v.Value)));
        old.Set(PropertySet.DocumentSummaryStream, PropertySet.Write(properties));
        using (var opened = Workbook.Open(old.ToArray()))
        {
            Is("a signed .xls", "Legacy: A signer|Agile: A signer|V3: A signer", string.Join('|', opened.Macros!.Signatures));
            Is("saved as .xlsm", "Legacy: A signer|Agile: A signer|V3: A signer", string.Join('|', Workbook.Open(opened.ToArray()).Macros!.Signatures));
            Is("and its properties again", string.Join('|', values.Select(v => $"{v.Property} {Convert.ToHexString(v.Value)}")), string.Join('|', opened.Macros.SignatureValues().Select(v => $"{v.Property} {Convert.ToHexString(v.Value)}")));
        }
        Is("its project alone", 3, VbaProject.Read(old.ToArray()).Signatures.Count(s => s.Holds));
        using (var package = OpcPackage.Open(ProjectSigner.Attach(file, All(signer))))
            Is("the project of a package", 3, VbaProject.Read(package)!.Signatures.Count);

        (VbaSignatureKind, byte[])[] All(ProjectSigner how) => [.. Enum.GetValues<VbaSignatureKind>().Select(k => (k, how.Sign(k, original)))];

        byte[] Headed(VbaSignatureKind kind) => (signer with { Headed = true }).Sign(kind, original);

        VbaSignature One(ProjectSigner how) => Of((VbaSignatureKind.Legacy, how.Sign(VbaSignatureKind.Legacy, original)));

        VbaSignature Of((VbaSignatureKind, byte[]) signature)
        {
            using var package = OpcPackage.Open(ProjectSigner.Attach(file, signature));
            return VbaProject.Read(package)!.Signatures.Single();
        }

        void Holding(string what, string wanted, Action<VbaProject> change)
        {
            using var other = Workbook.Open(file);
            change(other.Macros!);
            using var opened = Workbook.Open(ProjectSigner.Attach(other.ToArray(), All(signer)));
            Is(what, wanted, string.Join(' ', opened.Macros!.Signatures.Where(s => s.Holds).Select(s => s.Kind)));
        }

        static byte[] Project(byte[] file)
        {
            using var opened = Workbook.Open(file);
            return opened.ReadPart("/xl/vbaProject.bin")!;
        }
    }
}
