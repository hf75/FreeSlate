using FreeSlate.Vba;
using FreeSlate.Vba.Dialogs;

namespace FreeSlate.Xlsx.Vba;

/// <summary>An object of another program on a sheet: an ActiveX control, whose members for macros are those of Object, or something embedded.</summary>
sealed class OleObject(SheetDrawing drawing) : OldSet(drawing.Sheet, "OLEObject")
{
    public static readonly VbaType Described = VbaType.Of<OleObject>("OLEObject", t =>
    {
        // Looks, clipboard, ShapeRange and Select are as those of all things drawn.
        Describe(t, "OLEObject");
        t.Get("Object As Object", (o, a) => o.Control(a.Machine) ?? throw ExcelErrors.CannotGet("Object", "OLEObject"));
        t.Property("Name As String", o => o.Drawing.Name, (o, v) => ShapeObject.Rename(o.Excel, o.Drawing, v.ToText()));
        t.Property("Left As Double", o => o.Drawing.Left, (o, v) => o.Drawing.Left = v);
        t.Property("Top As Double", o => o.Drawing.Top, (o, v) => o.Drawing.Top = v);
        t.Property("Width As Double", o => o.Drawing.Width, (o, v) => o.Drawing.Width = v);
        t.Property("Height As Double", o => o.Drawing.Height, (o, v) => o.Drawing.Height = v);
        t.Property("Visible As Boolean", o => !o.Drawing.Hidden, (o, v) => o.Drawing.Hidden = !v);
        t.Property("Enabled As Boolean", (o, a) => o.IsEnabled(a.Machine), (o, a, v) => o.Enable(a.Machine, v.ToBoolean()));
        t.Property("Locked As Boolean", o => o.Drawing.Locked, (o, v) => o.Drawing.Locked = v);
        t.Property("PrintObject As Boolean", o => o.Drawing.Prints, (o, v) => o.Drawing.Prints = v);
        t.Property("Placement As Variant", o => o.Placement, (o, v) => o.Placement = v.ToInt32());
        t.Property("OnAction As String", o => o.Drawing.Macro, (o, v) => o.Drawing.Macro = v);
        t.Property("LinkedCell As String", o => o.LinkedCell, (o, v) => o.LinkedCell = v);
        t.Property("ListFillRange As String", o => o.ListFillRange, (o, v) => o.ListFillRange = v);
        t.Get("TopLeftCell As Range", o => o.Corner(false));
        t.Get("BottomRightCell As Range", o => o.Corner(true));
        t.Get("Index As Long", o => o.Index);
        t.Get("ZOrder As Long", o => o.Sheet.Drawings.ToList().FindIndex(d => d.Kept?.Id == o.id) + 1);
        t.Get("progID As String", o => o.ProgramId);
        // xlOLEControl, xlOLELink or xlOLEEmbed.
        t.Get("OLEType As Variant", o => o.Drawing.Kind == DrawingKind.ActiveX ? 2 : o.Drawing.Embedded?.IsLinked == true ? 0 : 1);
        t.Get("SourceName As String", o => o.Drawing.Embedded?.LinkPath ?? throw ExcelErrors.CannotGet("SourceName", "OLEObject"));
        t.Method("BringToFront() As Variant", (o, _) => o.Drawing.BringToFront());
        t.Method("SendToBack() As Variant", (o, _) => o.Drawing.SendToBack());
        t.Method("Delete() As Variant", (o, _) => o.Delete());
        t.Method("Activate() As Variant", (o, a) => o.Control(a.Machine) is { } control ? control.Dialog!.SetFocusAsync(control) : throw ExcelErrors.MethodFailed("Activate", "OLEObject"));
        t.Refused("Update, Verb", "needs the program the object belongs to");
        t.Refused("AutoLoad, AutoUpdate", "belongs to linked objects, which are not followed here");
        t.Refused("AltHTML", "belongs to web pages of old, which are not written here");
        t.Raises("GotFocus, LostFocus");
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override IReadOnlyList<SheetDrawing> Drawings => [Drawing];

    public override object Identity => (OriginSheet, id);

    readonly int id = drawing.Kept?.Id ?? 0;

    /// <summary>The object, which another program or an undo may have taken away.</summary>
    internal SheetDrawing Drawing => Sheet.Drawings.FirstOrDefault(d => d.Kept?.Id == id) ?? ActiveXControl.On(Sheet).FirstOrDefault(d => d.Kept?.Id == id) ?? throw ExcelErrors.Deleted();

    /// <summary>The control as it runs; null for what is no control of Microsoft's forms.</summary>
    FormControl? Control(VbaMachine? caller) => Excel.FormOf(Sheet, caller)?.Of(Drawing);

    internal bool IsEnabled(VbaMachine? caller) => Control(caller) is { } control ? control.IsEnabled : Drawing.ActiveX?.Enabled ?? true;

    internal void Enable(VbaMachine? caller, bool isEnabled)
    {
        if (Control(caller) is not { } control)
            throw ExcelErrors.CannotSet("Enabled", "OLEObject");
        control.IsEnabled = isEnabled;
        control.Show();
    }

    /// <summary>What becomes of it when the cells beneath it change: xlMoveAndSize 1, xlMove 2, xlFreeFloating 3.</summary>
    internal int Placement
    {
        get => (int)Drawing.Placement + 1;
        set => Drawing.Placement = value is >= 1 and <= 3 ? (DrawingPlacement)(value - 1) : throw ExcelErrors.CannotSet("Placement", "OLEObject");
    }

    internal string LinkedCell
    {
        get => Drawing.ActiveX?.LinkedCell ?? throw ExcelErrors.CannotGet("LinkedCell", "OLEObject");
        set => Name(active => active.LinkedCell = value, "LinkedCell");
    }

    internal string ListFillRange
    {
        get => Drawing.ActiveX?.InputRange ?? throw ExcelErrors.CannotGet("ListFillRange", "OLEObject");
        set => Name(active => active.InputRange = value, "ListFillRange");
    }

    void Name(Action<ActiveXControl> give, string property)
    {
        try
        {
            // What the control has by now is not lost when its file's part is read again.
            Excel.KeepControls();
            give(Drawing.ActiveX ?? throw ExcelErrors.CannotSet(property, "OLEObject"));
        }
        catch (InvalidOperationException)
        {
            throw ExcelErrors.CannotSet(property, "OLEObject");
        }
    }

    internal string ProgramId => EmbeddedObjects.ProgramOf(Drawing) is { Length: > 0 } known ? known : throw ExcelErrors.CannotGet("progID", "OLEObject");

    /// <summary>Its number among the objects of other programs on the sheet, from 1.</summary>
    internal int Index => OleObjects.On(Sheet).FindIndex(d => d.Kept?.Id == id) + 1;

    internal RangeObject Corner(bool isLast) => Drawing.Cells is var cells && isLast ? new(Sheet, new RangeRef(cells.LastRow, cells.LastColumn, cells.LastRow, cells.LastColumn)) : new(Sheet, new RangeRef(cells.Row, cells.Column, cells.Row, cells.Column));

    internal void Delete() => Drawing.Delete();
}

/// <summary>The objects of other programs on a sheet: its ActiveX controls and what is embedded.</summary>
sealed class OleObjects(Worksheet sheet) : OldSet(sheet, "OLEObjects")
{
    public static readonly VbaType Described = VbaType.Of<OleObjects>("OLEObjects", t =>
    {
        Describe(t, "OLEObject");
        t.Get("Count As Long", o => On(o.Sheet).Count);
        t.Method("Item(Index) As Object", (o, a) => At(o.Sheet, a[0]));
        t.Property("Visible As Boolean", o => On(o.Sheet).TrueForAll(d => !d.Hidden), (o, v) => On(o.Sheet).ForEach(d => d.Hidden = !v));
        t.Property("PrintObject As Boolean", o => On(o.Sheet).TrueForAll(d => d.Prints), (o, v) => On(o.Sheet).ForEach(d => d.Prints = v));
        t.Property("Locked As Boolean", o => On(o.Sheet).TrueForAll(d => d.Locked), (o, v) => On(o.Sheet).ForEach(d => d.Locked = v));
        t.Property("Left As Double", o => First(o).Left, (o, v) => On(o.Sheet).ForEach(d => d.Left = v));
        t.Property("Top As Double", o => First(o).Top, (o, v) => On(o.Sheet).ForEach(d => d.Top = v));
        t.Property("Width As Double", o => First(o).Width, (o, v) => On(o.Sheet).ForEach(d => d.Width = v));
        t.Property("Height As Double", o => First(o).Height, (o, v) => On(o.Sheet).ForEach(d => d.Height = v));
        t.Property("Enabled As Boolean", (o, a) => All(o).TrueForAll(one => one.IsEnabled(a.Machine)), (o, a, v) => All(o).ForEach(one => one.Enable(a.Machine, v.ToBoolean())));
        t.Property("Placement As Variant", o => new OleObject(First(o)).Placement, (o, v) => All(o).ForEach(one => one.Placement = v.ToInt32()));
        t.Property("OnAction As String", o => First(o).Macro, (o, v) => On(o.Sheet).ForEach(d => d.Macro = v));
        // Each at a time, so that they lie over each other as before.
        t.Method("BringToFront() As Variant", (o, _) => All(o).ForEach(one => one.Drawing.BringToFront()));
        t.Method("SendToBack() As Variant", (o, _) => All(o).AsEnumerable().Reverse().ToList().ForEach(one => one.Drawing.SendToBack()));
        t.Method("Delete() As Variant", (o, _) => On(o.Sheet).AsEnumerable().Reverse().ToList().ForEach(d => d.Delete()));
        t.Method("Add([ClassType], [Filename], [Link], [DisplayAsIcon], [IconFileName], [IconIndex], [IconLabel], [Left], [Top], [Width], [Height]) As OLEObject",
            (o, a) => new OleObject(EmbeddedObjects.Made(o.Sheet, o.Excel, a)));
        t.Refused("AutoLoad, SourceName", "is done for one object at a time here");
        t.Default("Item");
        t.Each(o => On(o.Sheet).Select(d => (VbaValue)new OleObject(d)));
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override IReadOnlyList<SheetDrawing> Drawings => On(Sheet);

    internal static List<SheetDrawing> On(Worksheet sheet) => [.. sheet.DrawingsLeft.Where(EmbeddedObjects.Fits)];

    static List<OleObject> All(OleObjects o) => On(o.Sheet).ConvertAll(d => new OleObject(d));

    static SheetDrawing First(OleObjects o) => On(o.Sheet) is [var first, ..] ? first : throw ExcelErrors.CannotGet("Left", "OLEObjects");

    /// <summary>One of them by its number or its name; error 1004 where there is none.</summary>
    internal static OleObject At(Worksheet sheet, VbaValue index)
    {
        var all = On(sheet);
        var found = index.IsText ? all.Find(d => d.Name.Equals(index.ToText(), StringComparison.OrdinalIgnoreCase)) : index.ToInt32() is var number && number >= 1 && number <= all.Count ? all[number - 1] : null;
        return found != null ? new OleObject(found) : throw ExcelErrors.CannotGet("OLEObjects", "Worksheet");
    }
}

sealed partial class WorksheetObject
{
    static partial void AddControls(VbaTypeBuilder<WorksheetObject> t) => t.Method("OLEObjects([Index]) As Object", (o, a) => a.Has(0) ? OleObjects.At(o.Sheet, a[0]) : new OleObjects(o.Sheet));

    /// <summary>A control on the sheet by its name: "ActiveSheet.TextBox1".</summary>
    internal override VbaObject? Inside(string name) => Excel.FormOf(Sheet)?.Named(name);
}

static partial class ExcelLibrary
{
    static partial void AddControls(VbaLibrary l) => l.Add(OleObject.Described, OleObjects.Described);
}
