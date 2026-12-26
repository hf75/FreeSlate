using FreeSlate.Vba;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

/// <summary>DialogSheet: a sheet of Excel 5 with a dialog drawn on it, which Show brings to the user (<see cref="SheetDialog"/>).</summary>
sealed class DialogSheetObject(Worksheet sheet) : SheetObject(sheet)
{
    public static readonly VbaType Described = VbaType.Of<DialogSheetObject>("DialogSheet", t =>
    {
        Describe(t, "DialogSheet");
        t.Get("ProtectScenarios As Boolean", _ => false);
        t.Get("PageSetup As PageSetup", o => new PageSetupObject(o.Sheet));
        // Nobody scrolls or selects cells there (measured: 0 and an empty text).
        t.Get("EnableSelection As XlEnableSelection", _ => 0);
        t.Get("ScrollArea As String", _ => "");
        t.Get("Shapes As Shapes", o => new ShapesObject(o.Sheet));
        // Though it has no cells, it has much of what belongs to them, with nothing in it (measured).
        t.Get("Names As Names", o => new NamesObject(o.Book, o.Sheet));
        t.Get("Comments As Comments", o => new CommentsObject(o.Sheet));
        t.Get("CommentsThreaded As CommentsThreaded", o => new ThreadsObject(o.Sheet, null));
        t.Get("Hyperlinks As Hyperlinks", o => new HyperlinksObject(o.Sheet, null));
        t.Get("HPageBreaks As HPageBreaks", o => new PageBreaksObject(o.Sheet, true));
        t.Get("VPageBreaks As VPageBreaks", o => new PageBreaksObject(o.Sheet, false));
        t.Get("QueryTables As QueryTables", o => new QueryTablesObject(o.Sheet));
        t.Get("CustomProperties As CustomProperties", o => new CustomPropertiesObject(o.Sheet));
        t.Get("Protection As Protection", o => new ProtectionObject(o.Sheet));
        t.Get("SmartTags As SmartTags", o => new SmartTagsObject(o));
        t.Method("OLEObjects([Index]) As Object", (o, a) => a.Has(0) ? OleObjects.At(o.Sheet, a[0]) : new OleObjects(o.Sheet));
        t.Method("ChartObjects([Index]) As Object", (o, a) => ChartFramesObject.Of(o.Sheet, a));
        foreach (var name in new[] { "AutoFilter", "_AutoFilter" })
            t.Get(name + " As AutoFilter", _ => VbaValue.Nothing);
        t.Fails("Sort, _Sort, _CheckSpelling", () => ExcelErrors.Failed());
        t.Fails("NamedSheetViews", ExcelErrors.Invalid);
        t.Method("ResetAllPageBreaks", o => o.Sheet.ClearPageBreaks());
        t.Method("CircleInvalid", _ => { });
        t.Method("ClearCircles", _ => { });
        foreach (var name in new[] { "EnableCalculation", "EnableFormatConditionsCalculation", "DisplayPageBreaks" })
            t.Kept(name + " As Boolean", true);
        foreach (var name in new[] { "DisplayAutomaticPageBreaks", "EnableAutoFilter", "EnableOutlining", "EnablePivotTable" })
            t.Kept(name + " As Boolean", false);
        foreach (var name in new[] { "DisplayRightToLeft As Boolean", "_DisplayRightToLeft As Boolean" })
            t.Property(name, o => o.Kept("DisplayRightToLeft", o.Sheet.View.RightToLeft), (o, value) => o.Keep("DisplayRightToLeft", value.ToBoolean()));
        t.Method("Paste([Destination], [Link])", async (o, _) => await (o.Excel.Clipping ?? throw ExcelErrors.MethodFailed("Paste", "DialogSheet")).PasteAsync(o.Sheet, null, false));
        foreach (var name in new[] { "PasteSpecial([Format], [Link], [DisplayAsIcon], [IconFileName], [IconIndex], [IconLabel], [NoHTMLFormatting])", "_PasteSpecial([Format], [Link], [DisplayAsIcon], [IconFileName], [IconIndex], [IconLabel])" })
            t.Method(name, async (o, _) => await (o.Excel.Clipping ?? throw ExcelErrors.MethodFailed("PasteSpecial", "DialogSheet")).PasteAsync(o.Sheet, null, false));
        foreach (var plural in OldObject.Kinds.Select(k => k.Plural).Append("DrawingObjects"))
        {
            t.Method(plural + "([Index]) As Object", (o, a) => OldObjects.Of(o.Sheet, plural, a));
            t.Hide(plural);
        }
        t.Get("DialogFrame As DialogFrame", o => new DialogFrameObject(SheetDialog.FrameOf(o.Sheet)));
        t.Hide("DialogFrame");
        t.Method("Show As Boolean", async (o, a) => (VbaValue)await SheetDialog.ShowAsync(o.Excel, o.Sheet, a.Caller ?? o.Excel.Machine(o.Book) ?? throw ExcelErrors.MethodFailed("Show", "DialogSheet")));
        t.Method("Hide([Cancel]) As Boolean", (o, a) =>
        {
            (o.Shown ?? throw ExcelErrors.MethodFailed("Hide", "DialogSheet")).End(!a.Flag(0, false));
            return true;
        });
        // What has the keys, and the button of the Enter key; only a dialog that is shown has them (measured: #N/A, and 1004 for who sets one).
        t.Property("Focus", o => o.Shown is { } shown ? shown.Find(c => c.Dialog!.Focus == c) is { } focus ? ShapeNames.Told(focus) : VbaValue.Error(2042) : VbaValue.Error(2042), (o, value) =>
        {
            var (shown, drawing) = o.Named(value, "Focus");
            shown.Of(drawing)!.Call("SetFocus");
        });
        t.Property("DefaultButton", o => o.Shown?.Find(c => c.IsDefault) is { } button ? ShapeNames.Told(button) : VbaValue.Error(2042), (o, value) =>
        {
            var (_, drawing) = o.Named(value, "DefaultButton");
            (drawing.Control is { Kind: ControlKind.Button } button ? button : throw ExcelErrors.CannotSet("DefaultButton", "DialogSheet")).IsDefault = true;
        });
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    /// <summary>The dialog while it is shown.</summary>
    SheetDialog? Shown => Excel.ShownDialogs.Find(d => d.Sheet == OriginSheet);

    (SheetDialog Shown, SheetDrawing Drawing) Named(VbaValue value, string member)
    {
        var name = value.ToText();
        return Shown is { } shown && Sheet.Drawings.FirstOrDefault(d => ShapeNames.Told(d).Equals(name, StringComparison.OrdinalIgnoreCase)) is { } drawing && shown.Of(drawing) != null
            ? (shown, drawing) : throw ExcelErrors.CannotSet(member, "DialogSheet");
    }
}

/// <summary>DialogFrame: the window of the dialog as it is drawn on its sheet, with its title and the macro that runs before it is shown.</summary>
sealed class DialogFrameObject(SheetDrawing drawing) : SheetPart(drawing.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<DialogFrameObject>("DialogFrame", t =>
    {
        t.Property("Left As Double", o => o.Drawing.Left, (o, value) => o.Put(value.ToDouble(), o.Drawing.Top, o.Drawing.Width, o.Drawing.Height));
        t.Property("Top As Double", o => o.Drawing.Top, (o, value) => o.Put(o.Drawing.Left, value.ToDouble(), o.Drawing.Width, o.Drawing.Height));
        t.Property("Width As Double", o => o.Drawing.Width, (o, value) => o.Put(o.Drawing.Left, o.Drawing.Top, value.ToDouble(), o.Drawing.Height));
        t.Property("Height As Double", o => o.Drawing.Height, (o, value) => o.Put(o.Drawing.Left, o.Drawing.Top, o.Drawing.Width, value.ToDouble()));
        foreach (var name in new[] { "Caption As String", "Text As String" })
            t.Property(name, o => o.Drawing.Control!.Text, (o, value) => o.Drawing.Control!.Text = value.ToText());
        t.Get("Characters([Start], [Length]) As Characters", (o, a) => DrawnCharactersObject.Of(o, o.Book, [o.Drawing.Words], a));
        t.Property("Name As String", o => ShapeNames.Told(o.Drawing), (o, value) => ShapeObject.Rename(o.Excel, o.Drawing, value.ToText() is { Length: > 0 } name ? name : throw ExcelErrors.CannotSet("Name", "DialogFrame")));
        t.Property("OnAction As String", o => ControlMembers.ActionOf(o.Drawing), (o, value) => ControlMembers.SetAction(o.Drawing, value.ToText()));
        t.Property("Locked As Boolean", o => o.Drawing.Locked, (o, value) => o.Drawing.Locked = value.ToBoolean());
        t.Kept("LockedText As Boolean", true, o => o.Excel.KeptOf(o.Identity));
        t.Get("ShapeRange As ShapeRange", o => new ShapeRangeObject(o.Sheet, [o.Drawing]));
        t.Method("Select([Replace])", async (o, a) => await o.Excel.SelectDrawingsAsync(o.Sheet, [o.Drawing], a.Flag(0, true)));
        t.Method("CheckSpelling([CustomDictionary], [IgnoreUppercase], [AlwaysSuggest], [SpellLang])", _ => { });
        t.Harmless("CheckSpelling");
        t.Method("CopyPicture([Appearance As XlPictureAppearance = 1], [Format As XlCopyPictureFormat = -4147])", async (o, _) => await DrawingClips.CopyAsync(o.Excel, [o.Drawing], false));
        t.Inherits(Shared);
    });

    SheetDrawing Drawing => drawing.Sheet.Drawings.Any(d => d.Number == drawing.Number) ? drawing : throw ExcelErrors.Deleted();

    void Put(double left, double top, double width, double height) => ShapeObject.Put(Drawing, left, top, Math.Max(0, width), Math.Max(0, height));

    public override VbaObject? Parent => Excel.ObjectOf(Sheet);

    public override VbaType Type => Described;

    public override object Identity => (OriginSheet, drawing.Number, nameof(DialogFrameObject));
}

static partial class OldMembers
{
    /// <summary>The kinds of input as macros number them: xlText, xlInteger, xlNumber, xlReference, xlFormula (measured).</summary>
    static readonly Choices<EditInput> Inputs = new((EditInput.Text, -4158), (EditInput.Integer, 2), (EditInput.Number, -4145), (EditInput.Reference, 4), (EditInput.Formula, 5));

    /// <summary>What the controls of dialog sheets have beside those of worksheets.</summary>
    static void DescribeDialogs<T>(VbaTypeBuilder<T> t, string kind) where T : OldSet
    {
        void Yes(string name, Func<SheetControl, bool> read, Action<SheetControl, bool> change) => t.Property(name + " As Boolean", o => read(One(o)), (o, value) =>
        {
            foreach (var control in All(o))
                change(control, value.ToBoolean());
        });

        if (kind is "Button" or "CheckBox" or "OptionButton" or "Label" or "GroupBox")
        {
            foreach (var name in new[] { "Accelerator", "PhoneticAccelerator" })
            {
                t.Property(name, o => One(o).Accelerator?.ToString() ?? "", (o, value) =>
                {
                    foreach (var control in All(o))
                        control.Accelerator = value.ToText() is [var letter, ..] ? letter : null;
                });
            }
        }
        switch (kind)
        {
            case "Button":
                Yes("DefaultButton", c => c.IsDefault, (c, value) => c.IsDefault = value);
                Yes("CancelButton", c => c.IsCancel, (c, value) => c.IsCancel = value);
                Yes("DismissButton", c => c.Dismisses, (c, value) => c.Dismisses = value);
                Yes("HelpButton", c => c.IsHelp, (c, value) => c.IsHelp = value);
                break;
            case "EditBox":
                Yes("MultiLine", c => c.MultiLine, (c, value) => c.MultiLine = value);
                Yes("PasswordEdit", c => c.HidesText, (c, value) => c.HidesText = value);
                Yes("DisplayVerticalScrollBar", c => c.HasScrollBar, (c, value) => c.HasScrollBar = value);
                t.Property("InputType", o => One(o).Input is var input && input == EditInput.Text ? Inputs.Of(input) : (double)Inputs.Of(input), (o, value) =>
                {
                    var input = Inputs.TryGet(value, out var wanted) ? wanted : throw ExcelErrors.CannotSet("InputType", kind);
                    foreach (var control in All(o))
                        control.Input = input;
                });
                t.Get("LinkedObject As String", _ => "");
                break;
            case "DropDown" or "ListBox":
                t.Get("LinkedObject", _ => "");
                break;
            case "":
                // Several objects have what the first of them has that knows it; where none does it is an error (measured).
                foreach (var (names, kinds) in new[] { ("Accelerator, PhoneticAccelerator", "Button, CheckBox, OptionButton, Label, GroupBox"), ("DefaultButton, CancelButton, DismissButton, HelpButton", "Button"),
                    ("MultiLine, DisplayVerticalScrollBar, InputType", "EditBox") })
                {
                    foreach (var name in names.Split(", "))
                        t.Property(name, o => Fitting(o, kinds)[0].Call(name), (o, value) => Fitting(o, kinds).ForEach(one => one.Let(name, value)));
                }
                t.Fails("LinkCombo", () => ExcelErrors.Failed());
                break;
            case "OptionButton":
                t.Get("GroupBox As GroupBox", o => BoxAround(One(o)) is { } box ? OldObject.Of(box) : VbaValue.Nothing);
                break;
        }

        // Those within groups as well (measured).
        static IEnumerable<SheetDrawing> Singles(SheetDrawing d) => d.Kind == DrawingKind.Group ? d.Members.SelectMany(Singles) : [d];

        static List<VbaObject> Fitting(T o, string kinds) => o.Drawings.SelectMany(Singles).Where(d => kinds.Split(", ").Contains(OldObject.KindOf(d))).Select(OldObject.Of).ToList() is { Count: > 0 } found ? found : throw ExcelErrors.Failed();

        static IEnumerable<SheetControl> All(T o) => o.Drawings.Select(d => d.Control).OfType<SheetControl>();

        static SheetControl One(T o) => All(o).FirstOrDefault() ?? throw ExcelErrors.Failed();
    }

    /// <summary>The group box an option button stands in.</summary>
    static SheetDrawing? BoxAround(SheetControl control) => control.Sheet.Drawings.LastOrDefault(d => d.Control is { Kind: FreeSlate.Xlsx.ControlKind.GroupBox } && d.Left <= control.Drawing.Left && d.Top <= control.Drawing.Top
        && d.Left + d.Width >= control.Drawing.Left + control.Drawing.Width && d.Top + d.Height >= control.Drawing.Top + control.Drawing.Height);

    /// <summary>The text of a list that drops down on a dialog sheet: what the user or a macro wrote while it is shown, else the entry that is chosen; one without a field for a text has none (measured: 1004).</summary>
    static string ListText(SheetControl control) => !control.IsEditable ? throw ExcelErrors.Failed()
        : ShownOf(control)?.Edit is { } edit ? edit.Text : control.Value is > 0 and var chosen && chosen <= control.Items.Count ? control.Items[chosen - 1]
        : KeptText(control).TryGetValue("Text", out var own) ? own.ToText() : "";

    /// <summary>What a macro wrote into the field of a list, which no file has.</summary>
    internal static IDictionary<string, VbaValue> KeptText(SheetControl control) => ExcelApplication.Of(control.Sheet.Workbook).KeptOf((control.Sheet, control.Drawing.Number, "Text"));

    static void SetListText(SheetControl control, string text)
    {
        if (!control.IsEditable)
            throw ExcelErrors.Failed();
        control.Value = Math.Max(0, control.Items.ToList().IndexOf(text) + 1);
        KeptText(control)["Text"] = text;
        ShownOf(control)?.Let("Text", text);
    }

    static FreeSlate.Vba.Dialogs.FormControl? ShownOf(SheetControl control) => ExcelApplication.Of(control.Sheet.Workbook).ShownDialogs.Find(d => d.Sheet == control.Sheet)?.Of(control.Drawing);
}
