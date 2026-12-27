using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>Dialogs: Excel's own dialogs by their numbers, which the program shows (<see cref="IExcelHost.ShowDialog"/>).</summary>
sealed class DialogsObject(ExcelApplication excel) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<DialogsObject>("Dialogs", t =>
    {
        t.Collection("Dialog", _ => Numbers.Length, (o, index) => o.Find(index.ToInt32()), o => Numbers.Select(n => (VbaValue)new DialogObject(o.Excel, n)).ToArray(), "Index As XlBuiltInDialog");
        t.Inherits(Shared);
    });

    /// <summary>The numbers of the dialogs there are: those of the constants (XlBuiltInDialog).</summary>
    static int[] Numbers => numbers ??= [.. ExcelLibrary.Library.Enumerations.First(e => e.Name == "XlBuiltInDialog").Members.Select(m => m.Value).Distinct().Order()];

    static int[]? numbers;

    VbaValue Find(int number) => Array.BinarySearch(Numbers, number) >= 0 ? new DialogObject(Excel, number) : throw ExcelErrors.CannotGet("Item", "Dialogs");

    public override VbaType Type => Described;
}

/// <summary>One of Excel's dialogs.</summary>
sealed class DialogObject(ExcelApplication excel, int number) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<DialogObject>("Dialog", t =>
    {
        t.Method($"Show({Descriptions.Numbered("Arg", 1, 30)}) As Boolean", async (o, a) => (VbaValue)await o.Excel.Host.ShowDialog(o.Excel, o.Number, Given(a.From(0))));
        t.Inherits(Shared);
    });

    int Number => number;

    public override VbaType Type => Described;

    /// <summary>The arguments up to the last that is there.</summary>
    static VbaValue[] Given(VbaValue[] all) => all[..(Array.FindLastIndex(all, v => !v.IsMissing) + 1)];
}

/// <summary>
/// FileDialog: the dialog in which the user chooses files or a folder (<see cref="IExcelHost.ChooseFiles"/>). There is one of each kind, which keeps what a macro set until the program ends (measured).
/// </summary>
sealed class FileDialogObject : ApplicationPart
{
    public static readonly VbaType Described = VbaType.Of<FileDialogObject>("FileDialog", t =>
    {
        t.Get("DialogType As MsoFileDialogType", o => o.kind);
        t.Get("Item As String", o => o.kind switch { Open => "Open", SaveAs => "Save As", FilePicker => "Browse", _ => "Browse" });
        t.Default("Item");
        t.Get("Filters As FileDialogFilters", o => new FileDialogFiltersObject(o));
        // A place behind the last filter is that of the last (measured).
        t.Property("FilterIndex As Long", o => o.filterIndex, (o, value) => o.filterIndex = Math.Clamp(value.ToInt32(), 0, o.All.Count));
        t.Property("Title As String", o => o.title, (o, value) => o.title = value.ToText());
        t.Property("ButtonName As String", o => o.buttonName, (o, value) => o.buttonName = value.ToText());
        t.Property("AllowMultiSelect As Boolean", o => o.several, (o, value) => o.several = value);
        t.Property("InitialView As MsoFileDialogView", o => o.view, (o, value) => o.view = value);
        t.Property("InitialFileName As String", o => o.first, (o, value) => o.first = value.ToText());
        t.Get("SelectedItems As FileDialogSelectedItems", o => new FileDialogSelectedItemsObject(o));
        t.Method("Show As Long", async (o, _) => await o.ShowAsync());
        t.Method("Execute", async (o, _) => { await o.ExecuteAsync(); });
        t.Harmless("InitialView");
        t.Inherits(Shared);
    });

    const int Open = 1, SaveAs = 2, FilePicker = 3, FolderPicker = 4;

    readonly int kind;

    string title = "", buttonName = "OK", first = "";

    bool several;

    int filterIndex, view = 1;

    /// <summary>The kinds of files: what each is called and its patterns.</summary>
    public List<(string Name, string Patterns)> All { get; } = [];

    /// <summary>The paths the user chose.</summary>
    public IReadOnlyList<string> Chosen { get; private set; } = [];

    FileDialogObject(ExcelApplication excel, int kind) : base(excel)
    {
        this.kind = kind;
        several = kind is Open or FilePicker;
        if (kind is Open or SaveAs)
        {
            All.Add(("All Files", "*.*"));
            All.Add(("Excel Files", "*.xl*; *.xlsx; *.xlsm; *.xlsb; *.xls"));
            filterIndex = 1;
        }
    }

    public static FileDialogObject Of(ExcelApplication excel, int kind)
    {
        if (kind is < Open or > FolderPicker)
            throw new VbaException(-2147467259, "There is no file dialog of that kind.");
        if (!excel.FileDialogs.TryGetValue(kind, out var dialog))
            excel.FileDialogs[kind] = dialog = new FileDialogObject(excel, kind);
        return dialog;
    }

    /// <summary>Lets the user choose: -1 where he did, 0 where he cancelled.</summary>
    async ValueTask<VbaValue> ShowAsync()
    {
        var question = new ExcelFileQuestion(kind switch { Open => ExcelFileChoice.Open, SaveAs => ExcelFileChoice.Save, FilePicker => ExcelFileChoice.File, _ => ExcelFileChoice.Folder }, title, first,
            [.. All], Math.Max(0, filterIndex - 1), several && kind is Open or FilePicker, buttonName == "OK" ? "" : buttonName);
        Chosen = await Excel.Host.ChooseFiles(question) ?? [];
        return Chosen.Count > 0 ? -1 : 0;
    }

    /// <summary>Does what the dialog is for with what the user chose: opens the workbooks, or saves the one in front.</summary>
    async ValueTask ExecuteAsync()
    {
        if (kind == Open)
        {
            foreach (var path in Chosen)
                await Excel.OpenAsync(path);
        }
        else if (kind == SaveAs && Chosen is [var path, ..] && Excel.ActiveWorkbook is { } book)
            await Excel.SaveAsAsync(book, path);
    }

    public override VbaType Type => Described;

    public override object Identity => this;
}

/// <summary>FileDialogFilters: the kinds of files a dialog offers.</summary>
sealed class FileDialogFiltersObject(FileDialogObject dialog) : ApplicationPart(dialog.Excel)
{
    public static readonly VbaType Described = VbaType.Of<FileDialogFiltersObject>("FileDialogFilters", t =>
    {
        t.Get("Count As Long", o => o.All.Count);
        t.Method("Item(Index As Long) As FileDialogFilter", (o, a) => new FileDialogFilterObject(o.Excel, o.All[o.Place(a[0])]));
        t.Default("Item");
        t.Each(o => o.All.Select(f => (VbaValue)new FileDialogFilterObject(o.Excel, f)).ToArray());
        t.Method("Clear", o => o.All.Clear());
        t.Method("Delete([filter])", (o, a) => o.All.RemoveAt(a.Has(0) ? o.Place(a[0]) : Math.Max(0, o.All.Count - 1)));
        t.Method("Add(Description As String, Extensions As String, [Position]) As FileDialogFilter", (o, a) =>
        {
            // Patterns need a point; none at all are taken (both measured).
            var (name, patterns) = (a[0].ToText(), a[1].ToText());
            if (patterns.Length > 0 && !patterns.Contains('.'))
                throw ExcelErrors.Invalid();
            var place = a.Has(2) ? a[2].ToInt32() - 1 : o.All.Count;
            if (place < 0 || place > o.All.Count)
                throw ExcelErrors.Invalid();
            o.All.Insert(place, (name, patterns));
            return new FileDialogFilterObject(o.Excel, (name, patterns));
        });
        t.Inherits(Shared);
    });

    List<(string Name, string Patterns)> All => dialog.All;

    int Place(VbaValue index) => ArgumentReading.Place(index, All.Count) is >= 0 and var place ? place : throw ExcelErrors.Invalid();

    public override VbaType Type => Described;

    public override VbaObject? Parent => dialog;
}

sealed class FileDialogFilterObject(ExcelApplication excel, (string Name, string Patterns) filter) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<FileDialogFilterObject>("FileDialogFilter", t =>
    {
        t.Get("Description As String", o => o.Filter.Name);
        t.Get("Extensions As String", o => o.Filter.Patterns);
        t.Inherits(Shared);
    });

    (string Name, string Patterns) Filter => filter;

    public override VbaType Type => Described;
}

/// <summary>FileDialogSelectedItems: the paths the user chose.</summary>
sealed class FileDialogSelectedItemsObject(FileDialogObject dialog) : ApplicationPart(dialog.Excel)
{
    public static readonly VbaType Described = VbaType.Of<FileDialogSelectedItemsObject>("FileDialogSelectedItems", t =>
    {
        t.Get("Count As Long", o => o.Dialog.Chosen.Count);
        t.Method("Item(Index As Long) As String", (o, a) => ArgumentReading.Place(a[0], o.Dialog.Chosen.Count) is >= 0 and var place ? o.Dialog.Chosen[place] : throw ExcelErrors.Invalid());
        t.Default("Item");
        t.Each(o => o.Dialog.Chosen.Select(c => (VbaValue)c).ToArray());
        t.Inherits(Shared);
    });

    FileDialogObject Dialog => dialog;

    public override VbaType Type => Described;

    public override VbaObject? Parent => dialog;
}
