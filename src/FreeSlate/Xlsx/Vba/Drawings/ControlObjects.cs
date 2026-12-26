using FreeSlate.Vba;
using FreeSlate.Xlsx.Drawings;

namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// What form controls hold: a value, limits, entries, a linked cell. ControlFormat has it for all kinds, and refuses what the control before it has not (438, as Excel does); the objects of old (CheckBox,
/// DropDown, ScrollBar …) have each what is theirs. Measured: questions/vba/vbaexcel3/07-olds, Buttons1 and Controls1.
/// </summary>
static class ControlMembers
{
    /// <summary>The kinds as XlFormControl numbers them.</summary>
    public static readonly Choices<ControlKind> Kinds = new((ControlKind.Button, 0), (ControlKind.CheckBox, 1), (ControlKind.DropDown, 2), (ControlKind.EditBox, 3), (ControlKind.GroupBox, 4),
        (ControlKind.Label, 5), (ControlKind.ListBox, 6), (ControlKind.OptionButton, 7), (ControlKind.ScrollBar, 8), (ControlKind.Spinner, 9));

    static readonly Choices<ListSelection> Selections = new((ListSelection.Single, -4142), (ListSelection.Multiple, -4154), (ListSelection.Extended, 3));

    static readonly ControlKind[] Marks = [ControlKind.CheckBox, ControlKind.OptionButton], Lists = [ControlKind.DropDown, ControlKind.ListBox], Bars = [ControlKind.ScrollBar, ControlKind.Spinner];

    /// <summary>Describes the members.</summary>
    /// <param name="t">The description.</param>
    /// <param name="controls">The controls an object stands for.</param>
    /// <param name="only">The kind whose members are wanted; null for those of all.</param>
    public static void Describe<T>(VbaTypeBuilder<T> t, Func<T, IReadOnlyList<SheetControl>> controls, ControlKind? only) where T : SheetPart
    {
        bool Fits(ControlKind[] kinds) => only is not { } one || kinds.Contains(one);

        SheetControl First(T o, ControlKind[] kinds) => controls(o) is [var first, ..] && kinds.Contains(first.Kind) ? first : throw ExcelErrors.NoSuchMember();

        void Each(T o, ControlKind[] kinds, Action<SheetControl> change)
        {
            _ = First(o, kinds);
            foreach (var control in controls(o).Where(c => kinds.Contains(c.Kind)))
                change(control);
            o.Excel.Pend(o.Book);
        }

        void Add(ControlKind[] kinds, string signature, Func<SheetControl, VbaValue> read, Action<SheetControl, VbaValue> change)
        {
            if (Fits(kinds))
                t.Property(signature, o => read(First(o, kinds)), (o, value) => Each(o, kinds, c => change(c, value)));
        }

        ControlKind[] valued = [.. Marks, .. Lists, .. Bars];
        Add(valued, only is { } mark && Marks.Contains(mark) ? "Value" : "Value As Long", ValueOf, SetValue);
        if (Fits(valued))
            t.Default("Value");
        Add(valued, "LinkedCell As String", c => c.LinkedCell, (c, value) => c.LinkedCell = value.ToText());

        // Lists.
        Add(Lists, "ListFillRange As String", c => c.InputRange, (c, value) => c.InputRange = value.ToText());
        Add(Lists, "ListIndex As Long", c => c.Value, (c, value) => c.Value = value.ToInt32());
        Add([ControlKind.DropDown], "DropDownLines As Long", c => c.DropDownLines, (c, value) => c.DropDownLines = value.ToInt32());
        if (only is null or ControlKind.ListBox)
        {
            // A list that drops down answers with an error of its own (measured: 1004, the others 438).
            t.Property("MultiSelect As Long", o => First(o, Lists) is { Kind: ControlKind.ListBox } list ? Selections.Of(list.Selection) : throw ExcelErrors.Failed(), (o, value) =>
            {
                var selection = Selections.TryGet(value, out var wanted) ? wanted : throw ExcelErrors.Failed();
                Each(o, Lists, c => c.Selection = c.Kind == ControlKind.ListBox ? selection : throw ExcelErrors.Failed());
            });
        }
        if (Fits(Lists))
        {
            t.Get("ListCount As Long", o => First(o, Lists).Items.Count);
            t.Property("List([Index])", (o, a) =>
            {
                var items = First(o, Lists).Items;
                if (a.Has(0))
                    return a[0].ToInt32() is >= 1 and var index && index <= items.Count ? items[index - 1] : throw ExcelErrors.Failed();
                var all = new VbaArray(VbaKind.Variant, (1, Math.Max(1, items.Count)));
                for (var i = 0; i < items.Count; i++)
                    all[i + 1] = items[i];
                return all;
            }, (o, a, value) => Each(o, Lists, c =>
            {
                if (!a.Has(0))
                {
                    c.SetItems(Entries(value).Select(v => v.ToText()));
                    return;
                }
                var items = c.Items.ToList();
                items[a[0].ToInt32() is >= 1 and var index && index <= items.Count ? index - 1 : throw ExcelErrors.Failed()] = value.ToText();
                c.SetItems(items);
            }));
            t.Property("Selected([Index])", (o, a) =>
            {
                var list = First(o, Lists);
                var (count, chosen) = (list.Items.Count, list.SelectedEntries);
                if (a.Has(0))
                    return a[0].ToInt32() is >= 1 and var index && index <= count ? chosen.Contains(index) : throw ExcelErrors.Failed();
                var all = new VbaArray(VbaKind.Variant, (1, Math.Max(1, count)));
                for (var i = 1; i <= count; i++)
                    all[i] = chosen.Contains(i);
                return all;
            }, (o, a, value) => Each(o, Lists, c =>
            {
                var wanted = a.Has(0) ? null : Entries(value);
                for (var i = 1; i <= c.Items.Count; i++)
                {
                    if (a.Has(0) ? a[0].ToInt32() == i : i <= wanted!.Count)
                        c.Select(i, (a.Has(0) ? value : wanted![i - 1]).ToBoolean());
                }
            }));
            // A list of cells becomes one of its own with the first entry a macro adds, and gives none away.
            t.Method("AddItem(Text As String, [Index])", (o, a) => Each(o, Lists, c =>
            {
                var items = c.InputRange.Length > 0 ? [] : c.Items.ToList();
                var place = a.Has(1) ? a[1].ToInt32() - 1 : items.Count;
                if (place is < 0 or > short.MaxValue)
                    throw ExcelErrors.Failed();
                while (items.Count < place)
                    items.Add("");
                items.Insert(place, a[0].ToText());
                c.SetItems(items);
            }));
            t.Method("RemoveItem(Index As Long, [Count])", (o, a) => Each(o, Lists, c =>
            {
                var items = c.Items.ToList();
                var (place, count) = (a[0].ToInt32() - 1, a.Whole(1, 1));
                if (c.InputRange.Length > 0 || place < 0 || place >= items.Count || count < 1)
                    throw ExcelErrors.Failed();
                items.RemoveRange(place, Math.Min(count, items.Count - place));
                c.SetItems(items);
            }));
            t.Method("RemoveAllItems", o => Each(o, Lists, c => c.SetItems([])));
        }

        // Scroll bars and spinners.
        Add(Bars, "Max As Long", c => c.Maximum, (c, value) => c.Maximum = value.ToInt32());
        Add(Bars, "Min As Long", c => c.Minimum, (c, value) => c.Minimum = value.ToInt32());
        Add(Bars, "SmallChange As Long", c => c.SmallChange, (c, value) => c.SmallChange = value.ToInt32());
        Add([ControlKind.ScrollBar], "LargeChange As Long", c => c.LargeChange, (c, value) => c.LargeChange = value.ToInt32());
    }

    /// <summary>The entries of an array, those of a range's values row by row; a single value is one.</summary>
    static IReadOnlyList<VbaValue> Entries(VbaValue value) => value.IsArray ? [.. Enumerable.Range(0, value.AsArray!.Length).Select(value.AsArray.ElementAt)] : [value];

    /// <summary>The value a control has: 1, −4146 and 2 for on, off and neither, the number of a list's entry, where a bar stands.</summary>
    static VbaValue ValueOf(SheetControl control) => Marks.Contains(control.Kind) ? control.State switch { ControlState.On => 1, ControlState.Mixed => 2, _ => -4146 } : control.Value;

    static void SetValue(SheetControl control, VbaValue value)
    {
        if (Marks.Contains(control.Kind))
            control.State = value.ToInt32() switch { 1 or -1 => ControlState.On, 0 or -4146 => ControlState.Off, 2 => ControlState.Mixed, _ => throw ExcelErrors.Failed() };
        else
            control.Value = value.ToInt32();
    }

    // ---- The macro a click calls

    /// <summary>The macro as macros are told it: a control's with the workbook (Book1.xlsm!Act), that of anything else alone (measured).</summary>
    public static string ActionOf(SheetDrawing drawing) =>
        drawing.Macro is { Length: > 0 } macro && drawing.Control != null && macro[0] != '\'' && !macro.Contains('!') ? Own(drawing) + macro : drawing.Macro;

    /// <summary>Has clicks call a macro; one of the workbook itself may be named with it.</summary>
    public static void SetAction(SheetDrawing drawing, string macro)
    {
        var own = Own(drawing);
        drawing.Macro = macro.StartsWith(own, StringComparison.OrdinalIgnoreCase) ? macro[own.Length..] : macro;
    }

    static string Own(SheetDrawing drawing) => Culture.EnUS.SheetName(ExcelApplication.Of(drawing.Sheet.Workbook).NameOf(drawing.Sheet.Workbook)) + "!";
}

/// <summary>ControlFormat: what a form control holds.</summary>
sealed class ControlFormatObject(ShapeObject shape) : SheetPart(shape.Drawing.Home)
{
    public static readonly VbaType Described = VbaType.Of<ControlFormatObject>("ControlFormat", t =>
    {
        ControlMembers.Describe(t, o => [o.Control], null);
        t.Property("Enabled As Boolean", o => o.Control.Enabled, (o, value) => o.Control.Enabled = value.ToBoolean());
        t.Property("PrintObject As Boolean", o => o.Control.Drawing.Prints, (o, value) => o.Control.Drawing.Prints = value.ToBoolean());
        t.Property("LockedText As Boolean", o => o.Worded().Call("LockedText"), (o, value) => o.Worded().Let("LockedText", value));
        t.Property("_Default", o => o.Call("Value") is var value && value.IsNumber ? value.ToDouble() : value, (o, value) => o.Let("Value", value));
        t.Default("_Default");
        t.Hide("_Default");
        t.Inherits(Shared);
    });

    SheetControl Control => shape.Drawing.Control ?? throw ExcelErrors.Deleted();

    public override VbaObject? Parent => shape;

    public override VbaType Type => Described;

    public override object Identity => (shape.Identity, nameof(ControlFormatObject));

    /// <summary>The object of old, which says whether the text can be changed on a protected sheet; lists and bars have no text (measured: 438).</summary>
    VbaObject Worded() => ObjectNames.HasText(Control.Kind) ? OldObject.Of(Control.Drawing) : throw ExcelErrors.NoSuchMember();
}

/// <summary>OLEFormat: what stands behind a control or an embedded file.</summary>
sealed class OleFormatObject(ShapeObject shape) : SheetPart(shape.Drawing.Home)
{
    public static readonly VbaType Described = VbaType.Of<OleFormatObject>("OLEFormat", t =>
    {
        t.Get("Object As Object", o => OldObject.Of(shape(o).Drawing));
        t.Get("progID As String", o => EmbeddedObjects.ProgramOf(shape(o).Drawing) ?? throw ExcelErrors.Failed());
        t.Refused("Activate, Verb", "opens another program, which is the host's to do");
        t.Inherits(Shared);

        static ShapeObject shape(OleFormatObject o) => o.Shape;
    });

    ShapeObject Shape => shape;

    public override VbaObject? Parent => shape;

    public override VbaType Type => Described;

    public override object Identity => (shape.Identity, nameof(OleFormatObject));
}

/// <summary>LinkFormat: the link of a picture or an embedded file to the file it shows.</summary>
sealed class LinkFormatObject(ShapeObject shape) : SheetPart(shape.Drawing.Home)
{
    public static readonly VbaType Described = VbaType.Of<LinkFormatObject>("LinkFormat", t =>
    {
        t.Kept("AutoUpdate As Boolean", true, o => o.Excel.KeptOf(o.Identity));
        t.Property("Locked As Boolean", o => o.Shape.Drawing.Locked, (o, value) => o.Shape.Drawing.Locked = value.ToBoolean());
        t.Refused("Update", "reads the linked file again, which is the host's to give");
        t.Inherits(Shared);
    });

    ShapeObject Shape => shape;

    public override VbaObject? Parent => shape;

    public override VbaType Type => Described;

    public override object Identity => (shape.Identity, nameof(LinkFormatObject));
}

/// <summary>The hyperlink of a shape: where a click on it leads.</summary>
sealed class ShapeLink(ShapeObject shape) : HyperlinkSource
{
    public override Workbook Book => shape.Book;

    public override Worksheet Sheet => shape.Drawing.Sheet;

    public override VbaObject Owner => shape;

    public override RangeObject Cells => throw ExcelErrors.Failed();

    public override VbaObject Shape => shape;

    public override int Type => 1;

    ObjectLink Own => shape.Drawing.Link ?? throw ExcelErrors.Failed();

    public override (string? Address, string? Place, string? Tip) Target
    {
        get => Own is var own ? (own.Address, own.Location, own.Tip) : default;
        set => shape.Drawing.Link = Own with { Address = Said(value.Address), Location = Said(value.Place), Tip = Said(value.Tip) };
    }

    static string? Said(string? text) => string.IsNullOrEmpty(text) ? null : text;

    public override string Name => Own.Address is { Length: > 0 } address ? address : Own.Location ?? "";

    /// <summary>A shape shows its own text, not that of a link.</summary>
    public override string Text => throw NoText();

    public override ValueTask PutTextAsync(string text) => throw NoText();

    /// <summary>An error without a number of its own (0x80004005), as for the subject of what is no mail (measured).</summary>
    static VbaException NoText() => new(unchecked((int)0x80004005), "A shape's link shows no text.");

    public override void Delete() => shape.Drawing.Link = null;

    public override object Identity => (shape.Identity, nameof(ShapeLink));

    /// <summary>Has a shape lead somewhere.</summary>
    public static HyperlinkObject Give(ShapeObject shape, string address, string? place, string? tip)
    {
        shape.Drawing.Link = new ObjectLink(Said(address), Said(place), Said(tip));
        return new HyperlinkObject(new ShapeLink(shape));
    }
}

sealed partial class ShapeObject
{
    static partial void DescribeKinds(VbaTypeBuilder<ShapeObject> t)
    {
        t.Property("OnAction As String", o => ControlMembers.ActionOf(o.Drawing), (o, value) => ControlMembers.SetAction(o.Drawing, value.ToText()));
        t.Get("FormControlType As XlFormControl", o => o.Drawing.Control is { } control ? ControlMembers.Kinds.Of(control.Kind) : throw ExcelErrors.Failed());
        // What a shape is not, it does not have: 438 (measured), and 1004 for the two that every shape could have.
        t.Get("ControlFormat As ControlFormat", o => o.Drawing.Control != null ? new ControlFormatObject(o) : throw ExcelErrors.NoSuchMember());
        t.Get("OLEFormat As OLEFormat", o => o.Drawing.Kind is DrawingKind.Control or DrawingKind.ActiveX or DrawingKind.Embedded ? new OleFormatObject(o) : throw ExcelErrors.NoSuchMember());
        t.Get("LinkFormat As LinkFormat", o => o.Drawing.IsLinked || o.Drawing.Embedded?.IsLinked == true ? new LinkFormatObject(o) : throw ExcelErrors.NoSuchMember());
        t.Get("Hyperlink As Hyperlink", o => o.Drawing.Link != null ? new HyperlinkObject(new ShapeLink(o)) : throw ExcelErrors.Failed());
        DrawingClips.Describe(t, o => o.Drawings);
    }
}

static partial class OldMembers
{
    /// <summary>The type of a control; null for what is none.</summary>
    public static string? ControlKind(SheetDrawing drawing) => drawing.Control is { } control && Array.Exists(OldObject.Kinds, k => k.Single == control.Kind.ToString()) ? control.Kind.ToString() : null;

    /// <summary>OnAction, Formula, Enabled, Copy, and what buttons, boxes and lists have.</summary>
    public static void DescribeControls<T>(VbaTypeBuilder<T> t, string kind) where T : OldSet
    {
        static SheetDrawing First(T o) => o.Drawings is [var first, ..] ? first : throw ExcelErrors.Failed();
        static void Each(T o, Action<SheetDrawing> change)
        {
            foreach (var drawing in o.Drawings)
                change(drawing);
        }

        t.Property("OnAction As String", o => ControlMembers.ActionOf(First(o)), (o, value) => Each(o, d => ControlMembers.SetAction(d, value.ToText())));
        // Only controls can be put out of use (measured: 1004 for shapes).
        t.Property("Enabled As Boolean", o => First(o).Control is { } control ? control.Enabled : throw ExcelErrors.Failed(), (o, value) =>
            Each(o, d => (d.Control ?? throw ExcelErrors.Failed()).Enabled = value.ToBoolean()));
        DrawingClips.Describe(t, o => o.Drawings);
        // Read, it has no sign before it but a space behind it (measured with shapes, text boxes and pictures, on sheets and in charts).
        if (kind is "" or "Rectangle" or "Oval" or "Arc" or "TextBox" or "Picture" or "Drawing" or "Button")
            t.Property("Formula As String", o => First(o).Formula is { Length: > 0 } formula ? formula + " " : "", (o, value) => Each(o, d => d.Formula = value.ToText()));
        if (kind.Length > 0 && !Enum.TryParse<ControlKind>(kind, out _))
            return;
        ControlMembers.Describe(t, o => [.. o.Drawings.Select(d => d.Control).OfType<SheetControl>()], kind.Length == 0 ? null : Enum.Parse<ControlKind>(kind));
        DescribeDialogs(t, kind);
        if (kind is "" or "CheckBox" or "OptionButton" or "DropDown" or "ListBox" or "ScrollBar" or "Spinner" or "GroupBox")
            t.Property("Display3DShading As Boolean", o => First(o).Control?.ThreeD == true, (o, value) => Each(o, d => d.Control?.ThreeD = value.ToBoolean()));
    }

    /// <summary>Add of the kinds of controls.</summary>
    public static void DescribeAdding(VbaTypeBuilder<OldObjects> t, string kind)
    {
        if (!Enum.TryParse<ControlKind>(kind, out var control))
            return;
        t.Method($"Add(Left As Double, Top As Double, Width As Double, Height As Double{(control == FreeSlate.Xlsx.ControlKind.DropDown ? ", [Editable]" : "")}) As {kind}", (o, a) =>
        {
            if (o.Sheet.Canvas != null)
                throw ExcelErrors.NotDone($"{kind} on a sheet of a chart");
            var made = o.Sheet.Ground.AddControl(control, a[0].ToDouble(), a[1].ToDouble(), Math.Max(0, a[2].ToDouble()), Math.Max(0, a[3].ToDouble()));
            // Only a dialog sheet has lists with a field for a text.
            if (control == FreeSlate.Xlsx.ControlKind.DropDown && o.Sheet.Kind == SheetKind.Dialog && a.Flag(4, false))
                made.IsEditable = true;
            return OldObject.Of(made.Drawing);
        });
    }
}
