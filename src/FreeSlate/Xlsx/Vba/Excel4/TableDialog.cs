using System.Globalization;
using FreeSlate.Vba;
using FreeSlate.Vba.Dialogs;
using FreeSlate.Vba.Forms;

namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// DIALOG.BOX: a dialog a macro sheet describes in a table of seven columns (the kind of an item, its place and size, its text, what it begins with), while it is shown. It is a dialog like
/// those of today; what the user chose stands in the last column afterwards.
/// </summary>
sealed class TableDialog
{
    /// <summary>A unit across is the eighth of a letter of the system's old font, one down the twelfth of its height: a pixel, and four thirds of one, here in points.</summary>
    const double Across = 0.75, Down = 1;

    /// <summary>A row of the table. The hundreds of its number say that choosing it goes back to the macro at once (1), or that nothing can be done with it (2).</summary>
    sealed class Item(int place, VbaValue[] row)
    {
        /// <summary>Its place, counted from 1 behind the row of the dialog itself.</summary>
        public int Place => place;

        public int Kind { get; } = Whole(row[0]) % 100;

        public bool IsTrigger { get; } = Whole(row[0]) / 100 == 1;

        public bool IsDimmed { get; } = Whole(row[0]) / 100 == 2;

        public double? At(int column) => row[column] is { IsError: false } value && value.IsNumber ? value.ToDouble() : null;

        public string Text { get; } = row[5].IsError || row[5].IsNull ? "" : row[5].ToText();

        public VbaValue Given => row[6];

        public FormControl? Control { get; set; }

        static int Whole(VbaValue value) => value.IsNumber ? value.ToInt32() : 0;
    }

    readonly ExcelApplication excel;
    readonly List<Item> items = [];
    readonly Dialog dialog;
    readonly Worksheet sheet;
    string folder = "";
    Item? ended;
    bool isKept;

    TableDialog(ExcelApplication excel, Worksheet sheet, VbaValue[][] rows)
    {
        (this.excel, this.sheet) = (excel, sheet);
        for (var i = 1; i < rows.Length; i++)
            items.Add(new Item(i, rows[i]));
        var frame = new Item(0, rows[0]);
        Place(out var right, out var bottom);
        // Boxes around others lie behind them.
        var seen = items.Where(i => KindOf(i) != null).OrderBy(i => KindOf(i) == VbaControlKind.Frame ? 0 : 1).ToList();
        dialog = Dialog.Of(excel.DialogMachine(sheet.Workbook).Dialogs, (frame.At(3) ?? right + 10) * Across, (frame.At(4) ?? bottom + 8) * Down, seen.Select(i => KindOf(i)!.Value), HearAsync);
        dialog.Root.Caption = frame.Text;
        if (frame.At(1) is { } x && frame.At(2) is { } y)
            (dialog.StartUpPosition, dialog.Left, dialog.Top) = (0, x * Across, y * Down);
        for (var i = 0; i < seen.Count; i++)
        {
            seen[i].Control = dialog.Root.Controls[i];
            dialog.Root.Controls[i].IsMade = false;
        }
        First = (int)(frame.At(6) ?? 0);
    }

    /// <summary>The item that has the keys when the dialog opens.</summary>
    int First { get; }

    readonly Dictionary<Item, (double X, double Y, double Width, double Height)> places = [];

    /// <summary>Places of the items; what the table leaves out follows from the item before and from what it shows.</summary>
    void Place(out double right, out double bottom)
    {
        var (x, y) = (10.0, 6.0);
        (right, bottom) = (0, 0);
        foreach (var item in items)
        {
            if (KindOf(item) is not { } kind)
                continue;
            var letters = item.Text.Length * 8.0;
            var (width, height) = kind switch
            {
                VbaControlKind.CommandButton => (88.0, 18.0),
                VbaControlKind.TextBox => (160, 18),
                VbaControlKind.CheckBox or VbaControlKind.OptionButton => (letters + 24, 12),
                VbaControlKind.ListBox => (160, 84),
                VbaControlKind.ComboBox => (160, 18),
                VbaControlKind.Frame => (200, 80),
                _ => (item.Kind == 17 ? 32 : Math.Max(letters, 8), item.Kind == 17 ? 24 : 12),
            };
            var at = (X: item.At(1) ?? x, Y: item.At(2) ?? y, Width: item.At(3) ?? width, Height: item.At(4) ?? height);
            places[item] = at;
            (x, y) = (at.X, at.Y + (kind == VbaControlKind.Frame ? 14 : at.Height + 6));
            (right, bottom) = (Math.Max(right, at.X + at.Width), Math.Max(bottom, at.Y + (kind == VbaControlKind.ComboBox ? 18 : at.Height)));
        }
    }

    static VbaControlKind? KindOf(Item item) => item.Kind switch
    {
        >= 1 and <= 4 or 23 or 24 => VbaControlKind.CommandButton,
        5 or 17 or 20 => VbaControlKind.Label,
        >= 6 and <= 10 => VbaControlKind.TextBox,
        11 when item.Text.Length > 0 => VbaControlKind.Frame,
        12 => VbaControlKind.OptionButton,
        13 => VbaControlKind.CheckBox,
        14 => VbaControlKind.Frame,
        15 or 16 or 18 or 19 => VbaControlKind.ListBox,
        21 or 22 => VbaControlKind.ComboBox,
        _ => null,
    };

    /// <summary>
    /// Shows the dialog of a table and waits until the user is done: the number of the button, or of the item that goes back to the macro at once; null where it was canceled. The table
    /// gets what the user chose.
    /// </summary>
    /// <param name="excel">The application.</param>
    /// <param name="sheet">The macro sheet, whose cells the lists' sources mean.</param>
    /// <param name="rows">The table, seven values in each row.</param>
    /// <param name="entries">Gives the lines of a list by the text that names their source.</param>
    /// <returns>The number, and what the last column has afterwards by its rows.</returns>
    internal static async ValueTask<(int? Chosen, List<(int Row, VbaValue Value)> Answers)> ShowAsync(ExcelApplication excel, Worksheet sheet, VbaValue[][] rows, Func<string, ValueTask<string[]>> entries)
    {
        var shown = new TableDialog(excel, sheet, rows);
        try
        {
            await shown.FillAsync(entries);
            await shown.dialog.ShowAsync(VbaValue.Missing);
            // A button that ends it, or the window's cross.
            if (shown.ended is not { } by)
                return (null, []);
            return (by.Place, shown.Answers(by));
        }
        finally
        {
            shown.dialog.Drop();
        }
    }

    async ValueTask FillAsync(Func<string, ValueTask<string[]>> entries)
    {
        folder = excel.WholePath(".").TrimEnd('\\', '.');
        foreach (var item in items)
        {
            if (item.Control is not { } to)
                continue;
            var at = places[item];
            to.Let("Left", at.X * Across);
            to.Let("Top", at.Y * Down);
            to.Let("Width", at.Width * Across);
            to.Let("Height", at.Height * Down);
            if (item.IsDimmed && item.Kind != 23)
                to.Let("Enabled", false);
            if (to.Kind is VbaControlKind.CommandButton or VbaControlKind.CheckBox or VbaControlKind.OptionButton or VbaControlKind.Label or VbaControlKind.Frame)
                Caption(to, item);
            switch (item.Kind)
            {
                case >= 1 and <= 4:
                    to.Let("Default", item.Kind is 1 or 4);
                    to.Let("Cancel", item.Kind is 2 or 4);
                    break;
                case >= 6 and <= 10:
                    to.Let("Text", item.Given.IsError || item.Given.IsNull ? "" : dialog.Machine!.Region.ToText(item.Given));
                    break;
                case 12:
                    {
                        var (group, number) = GroupOf(item);
                        to.Let("GroupName", "G" + (group?.Place ?? 0).ToString(CultureInfo.InvariantCulture));
                        to.Let("Value", group != null && (group.At(6) ?? 1) == number);
                        break;
                    }
                case 13:
                    to.Let("Value", item.Given.IsError ? VbaValue.Null : !item.Given.IsNull && !item.Given.IsEmpty && (item.Given.IsText ? item.Given.ToText().Equals("TRUE", StringComparison.OrdinalIgnoreCase) : item.Given.ToBoolean()));
                    break;
                case 15 or 16 or 21 or 22:
                    if (to.Kind == VbaControlKind.ComboBox)
                    {
                        to.Let("Style", 2);
                        to.Let("ListRows", Math.Clamp((int)((item.At(4) ?? 84) / 12), 3, 30));
                    }
                    foreach (var entry in item.Text.Length > 0 ? await entries(item.Text) : [])
                        to.Call("AddItem", entry);
                    if (item.At(6) is { } chosen && chosen >= 1 && chosen <= to.Rows!.Items.Count)
                        to.Let("ListIndex", (int)chosen - 1);
                    break;
                case 18 or 19:
                    List(item);
                    break;
                case 20:
                    to.Let("Caption", folder);
                    break;
            }
        }
        foreach (var control in dialog.Root.Controls)
            (control.IsMade, control.IsChanged) = (true, false);
        if (items.Find(i => i.Place == First)?.Control is { TakesFocus: true } first)
            await dialog.FocusAsync(first);
    }

    static void Caption(FormControl to, Item item)
    {
        if (item.Kind == 17)
        {
            to.Let("Caption", item.Text switch { "1" => "?", "2" => "i", _ => "!" });
            to.Let("TextAlign", 2);
            return;
        }
        // "&" stands before the letter of the key, as on a sheet's controls.
        var text = item.Text.Replace("&&", "\0", StringComparison.Ordinal);
        var key = text.IndexOf('&');
        to.Let("Caption", text.Replace("&", "", StringComparison.Ordinal).Replace('\0', '&'));
        if (key >= 0 && key + 1 < text.Length && to.Kind != VbaControlKind.Frame)
            to.Let("Accelerator", text[key + 1].ToString());
    }

    /// <summary>The row of the group an option belongs to, and its number in it.</summary>
    (Item? Group, int Number) GroupOf(Item option)
    {
        var at = items.IndexOf(option);
        var number = 0;
        while (at >= 0 && items[at].Kind == 12)
            (at, number) = (at - 1, number + 1);
        return (at >= 0 && items[at].Kind == 11 ? items[at] : null, number);
    }

    /// <summary>The box a list writes into: the item before it.</summary>
    FormControl? BoxOf(Item list) => items.IndexOf(list) is > 0 and var at && items[at - 1].Kind is >= 6 and <= 10 ? items[at - 1].Control : null;

    /// <summary>The names in a list of files (18) or of folders and drives (19).</summary>
    void List(Item item)
    {
        var to = item.Control!;
        to.Call("Clear");
        string[] names;
        try
        {
            var pattern = BoxOf(items.Find(i => i.Kind == 18) ?? item)?.Edit!.Text is { Length: > 0 } text && text.IndexOfAny(['*', '?']) >= 0 ? text : "*.*";
            names = item.Kind == 18 ? excel.FilesLike(folder + "\\" + pattern) : excel.FoldersIn(folder);
        }
        catch (VbaException)
        {
            // No folder that can be read.
            names = [];
        }
        foreach (var name in names)
            to.Call("AddItem", name);
    }

    async ValueTask HearAsync(FormControl control, string name)
    {
        if (ended != null || isKept || items.Find(i => i.Control == control) is not { } item)
            return;
        if (control.Kind == VbaControlKind.CommandButton)
        {
            if (name != "Click")
                return;
            if (item.Kind is 2 or 4)
                dialog.Close();
            else if (item.Kind != 24 && (item.IsTrigger || await FitsAsync()))
                End(item);
            return;
        }
        if (name == "DblClick" && item.Kind is 15 or 16 or 18 && items.Find(i => i.Kind is 1) is { } usual)
        {
            // As the button of the Enter key.
            if (await FitsAsync())
                End(usual);
            return;
        }
        if (name != "Change" || control.Kind == VbaControlKind.OptionButton && control.State != true)
            return;
        if (item.Kind is 16 or 18 or 22 && control.Rows!.Index >= 0 && BoxOf(item) is { } box)
            box.Let("Text", control.Rows.TextOfRow(control.Rows.Index));
        if (item.Kind == 19 && control.Rows!.Index >= 0)
        {
            var into = control.Rows.TextOfRow(control.Rows.Index);
            folder = into == "[..]" ? folder[..Math.Max(folder.LastIndexOf('\\'), 2)] : into.StartsWith("[-", StringComparison.Ordinal) ? into[2..^2].ToUpperInvariant() + ":" : folder.TrimEnd('\\') + "\\" + into[1..^1];
            foreach (var list in items.Where(i => i.Kind is 18 or 19 && i.Control != null))
                List(list);
            foreach (var told in items.Where(i => i.Kind == 20))
                told.Control!.Let("Caption", folder);
        }
        if (item.IsTrigger)
            End(item);
    }

    void End(Item by)
    {
        (ended, isKept) = (by, true);
        dialog.Close();
    }

    /// <summary>Whether what stands in the boxes for numbers and cells can be read; the user is told of the first that cannot, and goes on there.</summary>
    async ValueTask<bool> FitsAsync()
    {
        foreach (var item in items)
        {
            if (item.Kind is not (>= 7 and <= 10) || item.Control is not { } control || Answer(item) is { IsError: false })
                continue;
            await excel.Host.ShowMessage(new VbaMessage(item.Kind switch { 7 => "The integer is not valid.", 8 => "The number is not valid.", 9 => "The formula is not valid.", _ => "The reference is not valid." }, 48, "Microsoft Excel"));
            await dialog.FocusAsync(control);
            return false;
        }
        return true;
    }

    List<(int Row, VbaValue Value)> Answers(Item by)
    {
        // The first row says which item had the keys.
        var all = new List<(int, VbaValue)> { (0, VbaValue.Double(by.Place)) };
        foreach (var item in items)
        {
            if (item.Kind is >= 6 and <= 11 or 13 or 15 or 16 or 18 or 19 or 21 or 22)
                all.Add((item.Place, Answer(item)));
        }
        return all;
    }

    /// <summary>What an item is worth now; an error for a text that is not what its box is for.</summary>
    VbaValue Answer(Item item)
    {
        var na = VbaValue.Error(2042);
        var text = item.Control?.Edit?.Text ?? "";
        switch (item.Kind)
        {
            case 6:
                return text;
            case 7 or 8:
                return text.Length == 0 ? "" : dialog.Machine!.Region.TryParseDouble(text, out var number) && (item.Kind == 8 || number == Math.Truncate(number) && Math.Abs(number) <= 32767) ? VbaValue.Double(number) : na;
            case 9 or 10:
                try
                {
                    // Formulas and cells are read by letters and told by numbers.
                    var formula = text.StartsWith('=') || item.Kind == 10 ? "=" + text.TrimStart('=') : text;
                    if (formula.Length < 2 || !formula.StartsWith('='))
                        return text;
                    var told = sheet.FormulaToLocal(sheet.FormulaFromLocal(formula, default), default, null, ReferenceStyle.R1C1);
                    return item.Kind == 10 ? excel.MacroSheetCells(formula[1..]) != null ? told[1..] : na : told;
                }
                catch (Exception e) when (e is FormatException or ArgumentException)
                {
                    return na;
                }
            case 11:
                {
                    var options = items.Skip(items.IndexOf(item) + 1).TakeWhile(i => i.Kind == 12).ToList();
                    var chosen = options.FindIndex(o => o.Control!.State == true);
                    return chosen >= 0 ? VbaValue.Double(chosen + 1) : na;
                }
            case 13:
                return item.Control!.State is { } state ? state : na;
            default:
                return item.Control!.Rows!.Index >= 0 ? VbaValue.Double(item.Control.Rows.Index + 1) : na;
        }
    }
}
