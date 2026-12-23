using System.Globalization;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using FreeSlate;
using FreeSlate.Vba;
using FreeSlate.Xlsx;
using XlsxCheck.Excel;

namespace XlsxCheck.Vba;

/// <summary>
/// Workbooks with macros made by the engine, given to Excel: it opens them, compiles their code and runs functions of it, loads their dialogs and tells every property of
/// every control, and what it saves is read again and held against what was written. Only these projects are run, never one of a file somebody else made.
/// </summary>
[SupportedOSPlatform("windows")]
public sealed class MacroTruthCommand : ICheckCommand
{
    public string Name => "vba-excel";

    public string Help => "vba-excel [name]…        workbooks with macros and dialogs made by the engine opened, run and saved by Excel, and read again";

    public int Run(List<string> words, List<string> options)
    {
        if (!OperatingSystem.IsWindows())
            return 1;
        if (!OwnDesktop.IsHere)
            return OwnDesktop.RunAgain();
        var folder = Directory.CreateTempSubdirectory("freeslate-vba-").FullName;
        var (same, other) = (0, 0);
        try
        {
            using var turn = new ExcelTurn();
            turn.WaitOne();
            foreach (var (name, steps) in Truth.Cases)
            {
                if (words.Count > 0 && !words.Contains(name))
                    continue;
                using var truth = new Truth(name, folder);
                try
                {
                    steps(truth);
                }
                catch (Exception e)
                {
                    truth.Say(e.ToString());
                }
                (same, other) = (same + truth.Same, other + truth.Other);
                Console.WriteLine($"{name}: {truth.Same} as written, {truth.Other} otherwise");
            }
        }
        finally
        {
            Directory.Delete(folder, recursive: true);
        }
        Console.WriteLine($"{same} answers of Excel as written, {other} otherwise");
        return other > 0 ? 1 : 0;
    }

    /// <summary>One workbook after the other in an Excel of their own.</summary>
    sealed class Truth : IDisposable
    {
        const int Macros = 52, Allow = 1;

        public static readonly (string Name, Action<Truth> Steps)[] Cases =
            [("modules", t => t.Modules()), ("locked", t => t.Locked()), ("new", t => t.New()), ("changed", t => t.Changed()), ("events", t => t.Events()), ("deep", t => t.Deep())];

        readonly string name, folder;
        readonly ExcelSession excel = new() { StepLimit = TimeSpan.FromSeconds(60) };
        readonly Timer watch;
        string shown = "";
        dynamic? book;

        public int Same { get; private set; }
        public int Other { get; private set; }

        public Truth(string name, string folder)
        {
            (this.name, this.folder) = (name, folder);
            _ = GetWindowThreadProcessId(new IntPtr((int)excel.Application.Hwnd), out var process);
            watch = new Timer(_ =>
            {
                foreach (var (text, close) in OwnDesktop.Dialogs(process))
                {
                    shown = text;
                    close();
                }
            }, null, 200, 200);
            excel.Application.AutomationSecurity = Allow;
        }

        public void Dispose()
        {
            watch.Dispose();
            excel.Dispose();
        }

        public void Say(string text)
        {
            Other++;
            Console.WriteLine($"  {name}: {text}");
        }

        void Is(string what, string wanted, string got)
        {
            if (wanted == got)
                Same++;
            else
                Say($"{what}: wrote {wanted}, Excel says {got}");
        }

        void Open(Workbook made)
        {
            var path = Path.Combine(folder, name + ".xlsm");
            made.Save(path);
            book = excel.Open(path);
        }

        string Ask(string function, params object[] arguments)
        {
            shown = "";
            string macro = $"'{(string)book!.Name}'!{function}";
            dynamic app = excel.Application;
            try
            {
                var answer = excel.Step(() => (object?)(arguments.Length switch { 0 => app.Run(macro), 1 => app.Run(macro, arguments[0]), _ => app.Run(macro, arguments[0], arguments[1]) }));
                return shown.Length > 0 ? "failed: " + shown : Convert.ToString(answer, CultureInfo.InvariantCulture) ?? "";
            }
            catch (Exception e) when (e is COMException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException)
            {
                return "failed: " + (shown.Length > 0 ? shown : e.Message);
            }
        }

        /// <summary>Lets Excel save the workbook and holds what it wrote against what it was given.</summary>
        void Saved(Workbook made)
        {
            var path = Path.Combine(folder, name + "-saved.xlsm");
            excel.Step(() => { book!.SaveAs(path, Macros); return 0; });
            ExcelSession.Close((object)book!);
            book = null;
            using var again = Workbook.Open(path);
            var (wrote, read) = (made.Macros!, again.Macros!);
            Is("the project saved", $"{wrote.Name}|{wrote.Description}|{wrote.Constants}|{wrote.HasPassword}|{wrote.IsLocked}", $"{read.Name}|{read.Description}|{read.Constants}|{read.HasPassword}|{read.IsLocked}");
            Is("the modules saved", string.Join(" ", wrote.Modules.Select(m => m.Name + ":" + m.Kind)), string.Join(" ", read.Modules.Select(m => m.Name + ":" + m.Kind)));
            Is("the names of the sheets saved", string.Join(" ", made.Sheets.Select(s => s.CodeName)), string.Join(" ", again.Sheets.Select(s => s.CodeName)));
            Is("the references saved", string.Join(" ", wrote.References.Select(r => r.Name)), string.Join(" ", read.References.Select(r => r.Name)));
            foreach (var module in wrote.Modules.Where(m => read[m.Name] != null))
            {
                var had = read[module.Name]!;
                Is($"the code of {module.Name} saved", module.Code, had.Code);
                Is($"what {module.Name} says of itself saved", Told(module), Told(had));
                if (module.Form != null)
                    Is($"the dialog {module.Name} saved", VbaFilesCommand.Describe(module.Form), had.Form == null ? "none" : VbaFilesCommand.Describe(had.Form));
            }
            static string Told(VbaModule module) =>
                $"{module.Description}|{module.IsExposed}|{module.HasDefaultInstance}|" + string.Join("|", module.Members.OrderBy(m => m.Name, StringComparer.Ordinal).Select(m => $"{m.Name}: {m.Description} {m.ShortcutKey} {m.Category} {m.IsDefault} {m.IsEnumerator}"));
        }

        // ---------------------------------------------------------------- the workbooks

        /// <summary>Code in every kind of module, a copied sheet with its own, classes with a default member and an enumerator, constants, a key.</summary>
        void Modules()
        {
            using var made = Workbook.Create();
            var project = made.AddMacros();
            (project.Name, project.Description, project.Constants) = ("Tools", "what \"it\" does", "Trial = 1 : Level = -2");
            made.Module!.Code = "Public Function Hello() As String\r\n    Hello = \"book \" & Me.CodeName\r\nEnd Function\r\n";
            made.Sheets[0].Module!.Code = "Public Function Hello() As String\r\n    Hello = \"sheet \" & Me.Name & \" \" & Me.CodeName\r\nEnd Function\r\n\r\nPrivate Sub Worksheet_Change(ByVal Target As Range)\r\n    Seen = Seen & Target.Address(False, False) & \" \"\r\nEnd Sub\r\n";
            made.CopySheet(made.Sheets[0]);
            var bag = project.Add(VbaModuleKind.Class, "Bag", """
                Option Explicit
                Private things As New Collection

                Public Property Get Value() As Variant
                    Value = things.Count
                End Property

                Public Sub Add(x As Variant)
                    things.Add x
                End Sub

                Public Function NewEnum() As IUnknown
                    Set NewEnum = things.[_NewEnum]
                End Function

                """.ReplaceLineEndings("\r\n"));
            bag.Description = "holds things";
            bag.Member("Value").IsDefault = true;
            bag.Member("NewEnum").IsEnumerator = true;
            var module = project.Add(VbaModuleKind.Standard, "Module1", """
                Option Explicit
                Public Seen As String

                Public Function Whole() As String
                    Dim b As New Bag, x As Variant, all As String
                    b.Add "one"
                    b.Add 2
                    For Each x In b
                        all = all & x & ","
                    Next
                    Whole = b & " " & all
                End Function

                Public Function Constants() As String
                #If Trial And Level = -2 Then
                    Constants = "a trial"
                #Else
                    Constants = "none"
                #End If
                End Function

                Public Function Hellos() As String
                    Hellos = ThisWorkbook.Hello & "|" & Sheet1.Hello & "|" & Sheet2.Hello
                End Function

                Public Function Changing() As String
                    Application.EnableEvents = True
                    Seen = ""
                    Sheet1.Range("B2").Value = 5
                    Sheet2.Range("C3").Value = 6
                    Changing = Seen
                End Function

                Public Function Signs() As String
                    Signs = "Grüße für 5 €"
                End Function

                Sub Act()
                End Sub

                """.ReplaceLineEndings("\r\n"));
            module.Member("Whole").Description = "all things, \"quoted\"";
            module.Member("Act").ShortcutKey = 'k';
            Open(made);
            Is("a class with a default member and an enumerator", "2 one,2,", Ask("Whole"));
            Is("the constants of the project", "a trial", Ask("Constants"));
            Is("the code of documents", $"book ThisWorkbook|sheet {made.Sheets[0].Name} Sheet1|sheet {made.Sheets[1].Name} Sheet2", Ask("Hellos"));
            Is("what sheets are told", "B2 C3 ", Ask("Changing"));
            Is("signs of the code page", "Grüße für 5 €", Ask("Signs"));
            Saved(made);
        }

        /// <summary>A project with a password runs as another, and stays protected.</summary>
        void Locked()
        {
            using var made = Workbook.Create();
            var project = made.AddMacros();
            project.Add(VbaModuleKind.Standard, "Module1", "Function Five() As Long\r\n    Five = 5\r\nEnd Function\r\n");
            project.Protect("Geheim");
            Open(made);
            Is("a protected project runs", "5", Ask("Five"));
            var path = Path.Combine(folder, name + "-saved.xlsm");
            Saved(made);
            using var again = Workbook.Open(path);
            Is("it keeps its password", "True False", $"{again.Macros!.CheckPassword("Geheim")} {again.Macros.CheckPassword("geheim")}");
        }

        static readonly VbaControlKind[] Kinds = [.. Enum.GetValues<VbaControlKind>().Where(k => k is not (VbaControlKind.Form or VbaControlKind.Page or VbaControlKind.Other))];

        /// <summary>A new dialog with a new control of every kind.</summary>
        void New()
        {
            using var made = Workbook.Create();
            var form = Asker(made).Add(VbaModuleKind.Form, "Fresh").Form!;
            foreach (var kind in Kinds)
                form.Add(kind);
            form.Find("Frame1")!.Add(VbaControlKind.OptionButton);
            form.Find("MultiPage1")!.Controls[1].Add(VbaControlKind.TextBox);
            Open(made);
            Loaded(form);
            Saved(made);
        }

        /// <summary>A dialog with every property of every control another one than a new control has.</summary>
        void Changed()
        {
            using var made = Workbook.Create();
            var form = Asker(made).Add(VbaModuleKind.Form, "Other").Form!;
            foreach (var kind in Kinds)
            {
                var control = form.Add(kind);
                Change(control, kind == VbaControlKind.ListBox ? ["Value", "Text"] : []);
                if (kind == VbaControlKind.Frame)
                    Change(control.Add(VbaControlKind.OptionButton, "InFrame"));
                if (kind == VbaControlKind.MultiPage)
                {
                    Change(control.Controls[1], "Enabled");
                    control.Controls[1].Add(VbaControlKind.TextBox, "OnPage");
                    control.Add(VbaControlKind.Page, "Third").Caption = "The third";
                }
            }
            form.Add(VbaControlKind.ComboBox, "DropList")["Style"] = 2;
            form.Add(VbaControlKind.Label, "Hidden").Visible = false;
            form.Add(VbaControlKind.CheckBox, "Neither").Value = null;
            for (var i = 1; i <= 4; i++)
            {
                var list = form.Add(VbaControlKind.ListBox, "Columns" + i);
                (list["ColumnCount"], list["ColumnWidths"]) = (3, string.Join(';', new[] { "10 pt", "", "30 pt", "40 pt" }.Take(i)));
            }
            var rows = form.Add(VbaControlKind.ListBox, "Rows");
            (rows["RowSource"], rows["ColumnCount"], rows["ColumnHeads"], rows["IntegralHeight"]) = ("A2:B4", 2, true, false);
            form.Add(VbaControlKind.Label, "\u00C4rger").Caption = "\u00C4rger \u0416 \u65E5";
            // A view that is not one to one tells the inside of the window in other measures.
            Change(form, "Zoom", "RightToLeft");
            Open(made);
            // A dialog with lines around its inside has less of it while it runs.
            Loaded(form, "InsideWidth", "InsideHeight");
            Saved(made);
        }

        /// <summary>The code of a dialog knows its controls by their names, and runs when something happens to them.</summary>
        void Events()
        {
            using var made = Workbook.Create();
            var project = Asker(made);
            var module = project.Add(VbaModuleKind.Form, "Handled", """
                Option Explicit
                Public Log As String

                Private Sub UserForm_Initialize()
                    Log = "begun"
                    TextBox1.Text = "from the code"
                    ListBox1.AddItem "one"
                    ListBox1.AddItem "two"
                End Sub

                Private Sub CommandButton1_Click()
                    Log = Log & " clicked"
                End Sub

                Private Sub Inner_Click()
                    Log = Log & " inner"
                End Sub

                Private Sub MultiPage1_Change()
                    Log = Log & " page" & MultiPage1.Value
                End Sub

                Private Sub Bar_Change()
                    Log = Log & " bar" & Bar.Value
                End Sub

                """.ReplaceLineEndings("\r\n"));
            var form = module.Form!;
            form.Add(VbaControlKind.CommandButton);
            form.Add(VbaControlKind.TextBox);
            form.Add(VbaControlKind.ListBox);
            form.Add(VbaControlKind.Frame).Add(VbaControlKind.CheckBox, "Inner");
            form.Add(VbaControlKind.MultiPage).Controls[1].Add(VbaControlKind.Label, "Deep").Caption = "deep";
            form.Add(VbaControlKind.ScrollBar, "Bar");
            project.Add(VbaModuleKind.Standard, "Acting", """
                Option Explicit

                Function Acted() As String
                    Load Handled
                    Handled.CommandButton1.Value = True
                    Handled.Inner.Value = True
                    Handled.MultiPage1.Value = 1
                    Handled.Bar.Value = 5
                    Acted = Handled.Log & "|" & Handled.TextBox1.Text & "|" & Handled.ListBox1.ListCount & "|" & Handled.Deep.Caption & "|" & TypeName(Handled.Frame1) & "|" & Handled.Deep.Parent.Name
                    Unload Handled
                End Function

                """.ReplaceLineEndings("\r\n"));
            Open(made);
            Is("what happens in a dialog", "begun clicked inner page1 bar5|from the code|2|deep|Frame|Page2", Ask("Acted"));
            Saved(made);
        }

        /// <summary>Frames in frames.</summary>
        void Deep()
        {
            using var made = Workbook.Create();
            var form = Asker(made).Add(VbaModuleKind.Form, "Deepest").Form!;
            VbaControl holder = form;
            for (var i = 0; i < 40; i++)
                holder = holder.Add(VbaControlKind.Frame);
            holder.Add(VbaControlKind.Label, "Inmost").Caption = "here";
            Open(made);
            Is("loaded", "Deepest 41", Ask("Opened", "Deepest"));
            Is("the label in 40 frames", "Caption=here\n", Ask("Asked", "Inmost", "Caption"));
            Ask("Closed");
            Saved(made);
        }

        // ---------------------------------------------------------------- dialogs

        /// <summary>What tells a dialog's properties from within Excel.</summary>
        const string Asking = """
            Option Explicit
            Dim f As Object

            Function Opened(dialog As String) As String
                Set f = UserForms.Add(dialog)
                Opened = f.Name & " " & f.Controls.Count
            End Function

            Function Closed() As String
                Unload f
                Set f = Nothing
            End Function

            Function Asked(which As String, properties As String) As String
                Dim c As Object, o As Object, n As Variant, v As Variant, t As String, at As Long
                at = InStr(which, "#")
                If which = "" Then
                    Set c = f
                ElseIf at > 0 Then
                    Set c = f.Controls(Left(which, at - 1)).Pages(CLng(Mid(which, at + 1)))
                Else
                    Set c = f.Controls(which)
                End If
                For Each n In Split(properties, ",")
                    On Error Resume Next
                    Err.Clear
                    v = Empty
                    Set o = Nothing
                    t = ""
                    Select Case n
                    Case "Font"
                        Set o = c.Font
                        t = o.Name & "/" & Trim(Str(o.Size)) & "/" & o.Weight & "/" & Abs(o.Bold) & Abs(o.Italic) & Abs(o.Underline) & Abs(o.Strikethrough) & "/" & o.Charset
                    Case "Picture", "MouseIcon"
                        Set o = CallByName(c, n, VbGet)
                        If Not o Is Nothing Then If o.Type <> 0 Then t = "picture"
                    Case Else
                        v = CallByName(c, n, VbGet)
                        Select Case VarType(v)
                        Case vbNull: t = "Null"
                        Case vbBoolean: t = IIf(v, "True", "False")
                        Case vbString: t = Replace(Replace(v, vbCr, "\r"), vbLf, "\n")
                        Case Else: t = Trim(Str(v))
                        End Select
                    End Select
                    If Err.Number <> 0 Then t = "error " & Err.Number
                    Asked = Asked & n & "=" & t & vbLf
                Next
            End Function

            """;

        static VbaProject Asker(Workbook made)
        {
            var project = made.AddMacros();
            project.Add(VbaModuleKind.Standard, "Asks", Asking.ReplaceLineEndings("\r\n"));
            return project;
        }

        /// <summary>Lets Excel load the dialog, without showing it, and tell every property of all that is in it.</summary>
        void Loaded(VbaForm form, params string[] without)
        {
            var count = form.All.Count(c => c.Kind != VbaControlKind.Page);
            Is("loaded", $"{form.Name} {count}", Ask("Opened", form.Name));
            // A dialog in the middle of its program's window is placed there; how it is shown it does not tell while it runs.
            Told(form, "", ["Left", "Top", "ShowModal", .. without]);
            foreach (var control in form.All)
                Told(control, control.Kind == VbaControlKind.Page ? $"{control.Parent!.Name}#{control.Parent.Controls.ToList().IndexOf(control)}" : control.Name);
            Ask("Closed");
        }

        void Told(VbaControl control, string at, params string[] without)
        {
            var names = control.PropertyNames.Except(without).ToList();
            foreach (var line in Ask("Asked", at, string.Join(',', names)).Split('\n', StringSplitOptions.RemoveEmptyEntries))
            {
                var equals = line.IndexOf('=');
                if (equals < 0)
                    Say($"{control}: {line}");
                else
                    Told(control, line[..equals], line[(equals + 1)..]);
            }
        }

        void Told(VbaControl control, string property, string said)
        {
            var mine = control[property];
            var wrote = mine switch
            {
                null => property == "MouseIcon" || property == "Picture" ? "" : "Null",
                bool yes => yes ? "True" : "False",
                string text => text.Replace("\r", "\\r").Replace("\n", "\\n"),
                VbaControlFont font => string.Create(CultureInfo.InvariantCulture, $"{font.Name}/{font.Size}/{font.Weight}/{(font.Bold ? 1 : 0)}{(font.Italic ? 1 : 0)}{(font.Underline ? 1 : 0)}{(font.Strikethrough ? 1 : 0)}/{font.Charset}"),
                byte[] => "picture",
                IFormattable number => number.ToString(null, CultureInfo.InvariantCulture),
                _ => mine.ToString()!,
            };
            // A list in which nothing is chosen has no value; asked twice for lists alike Excel said that and an empty text.
            if (property == "Value" && control.Kind == VbaControlKind.ListBox && mine == null && said.Length == 0)
                said = "Null";
            // Measures come back from the hundredths of a millimeter of the file, and those that are texts in the words of the program's language.
            if (property is "ColumnWidths" or "ListWidth")
                said = said.Replace(',', '.').Replace(" Pt", " pt");
            if (property == "ListWidth")
                said = said.Replace(" pt", "");
            if (property == "ColumnWidths")
                (said, wrote) = (Rounded(said), Rounded(wrote));
            else if (mine is double && double.TryParse(said, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) && Math.Abs(number - (double)mine) < 0.05)
                said = wrote;
            Is($"{control}.{property}", wrote, said);
            static string Rounded(string widths) =>
                string.Join(';', widths.Split(';').Select(w => double.TryParse(w.Replace(" pt", ""), NumberStyles.Float, CultureInfo.InvariantCulture, out var width) ? Math.Round(width, 1).ToString(CultureInfo.InvariantCulture) : w));
        }

        /// <summary>Another value for a property.</summary>
        static object?[] Others(string property, object? was) => property switch
        {
            "Picture" => [Picture],
            "MouseIcon" => [Cursor()],
            "Font" => [new VbaControlFont("Verdana", 12) { Bold = true, Italic = true, Underline = true, Strikethrough = true }],
            "BackColor" => [0x00C0E0FF],
            "ForeColor" => [0x00802010],
            "BorderColor" => [0x000000FF],
            "ColumnWidths" => ["20 pt;;40.5 pt"],
            "Accelerator" or "PasswordChar" => ["x"],
            "MousePointer" => [11],
            "TabFixedWidth" or "TabFixedHeight" or "ListWidth" => [50.0],
            "Max" => [90],
            "Min" => [3],
            "Value" when was is int => [7, 1],
            "Value" when was is bool or null => [true],
            "HelpContextID" => [4711],
            "Zoom" => [150],
            "DrawBuffer" => [64000],
            "TransitionPeriod" => [250],
            "MaxLength" => [30],
            _ => was switch
            {
                bool yes => [!yes],
                int number => [number + 1, number + 2, number - 1, number + 3],
                double number => [number + 10],
                _ => ["About " + property],
            },
        };

        /// <summary>Gives each property another value but those that would change others when the dialog is loaded: a size that follows the text, a cell a value comes from, a scrolled view.</summary>
        static void Change(VbaControl control, params string[] left)
        {
            foreach (var property in control.PropertyNames.Except([.. left, "Name", "TabIndex", "Visible", "AutoSize", "ControlSource", "RowSource", "ScrollLeft", "ScrollTop", "Style"]).OrderBy(p => p is "Value" or "Text" ? 1 : 0))
            {
                if (property.StartsWith("Font", StringComparison.Ordinal) && property != "Font")
                    continue;
                var was = control[property];
                foreach (var other in Others(property, was))
                {
                    try
                    {
                        control[property] = other;
                        if (!Equals(control[property], was))
                            break;
                    }
                    catch (InvalidOperationException)
                    {
                        // Not every number is one of its choices: the next one.
                    }
                }
            }
        }

        /// <summary>A picture of one dot (GIF).</summary>
        static readonly byte[] Picture = [0x47, 0x49, 0x46, 0x38, 0x39, 0x61, 1, 0, 1, 0, 0x80, 0, 0, 0xFF, 0, 0, 0, 0, 0, 0x2C, 0, 0, 0, 0, 1, 0, 1, 0, 0, 2, 2, 0x44, 1, 0, 0x3B];

        /// <summary>An icon of 16 by 16 dots in two colors.</summary>
        static byte[] Cursor()
        {
            var file = new byte[22 + 40 + 8 + 64 + 64];
            (file[2], file[4], file[6], file[7], file[8], file[10], file[12]) = (1, 1, 16, 16, 2, 1, 1);
            BitConverter.TryWriteBytes(file.AsSpan(14), file.Length - 22);
            BitConverter.TryWriteBytes(file.AsSpan(18), 22);
            BitConverter.TryWriteBytes(file.AsSpan(22), 40);
            BitConverter.TryWriteBytes(file.AsSpan(26), 16);
            BitConverter.TryWriteBytes(file.AsSpan(30), 32);
            (file[34], file[36]) = (1, 1);
            file[66] = file[67] = file[68] = 255;
            for (var i = 70; i < 134; i++)
                file[i] = (byte)(i % 4 < 2 ? 0xAA : 0);
            return file;
        }
    }

    [DllImport("user32.dll")]
    static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
}
