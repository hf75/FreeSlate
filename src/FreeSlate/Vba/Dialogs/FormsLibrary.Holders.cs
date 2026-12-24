using FreeSlate.Vba.Forms;

namespace FreeSlate.Vba.Dialogs;

// The dialog itself, frames and pages, and the collections of controls, pages and tabs.
static partial class FormsLibrary
{
    /// <summary>What the dialog, a frame and a page have alike.</summary>
    static void Holding(VbaTypeBuilder<FormControl> t)
    {
        t.Get("Controls As Controls", o => new ControlsObject(o));
        t.Get("Selected As Controls", _ => new ControlsObject(null));
        t.Get("ActiveControl As Control", o => o.Active is { Kind: not VbaControlKind.Page } active ? active : null);
        t.Get("CanPaste As Boolean", _ => false);
        t.Get("CanRedo As Boolean", o => o.Dialog?.Focus?.Edit is { CanRedo: true });
        t.Get("CanUndo As Boolean", o => o.Dialog?.Focus?.Edit is { CanUndo: true });
        t.Property("Cycle As fmCycle", o => o.View!.Cycle, (o, v) => o.View!.Cycle = FormControl.Among(v, 0, 2));
        Fit(t, "Caption As String", o => o.Caption, (o, v) => o.Caption = v);
        Later(t, "Enabled As Boolean", o => o.IsEnabled, (o, v) => o.SetEnabledAsync(v));
        t.Get("InsideHeight As Single", o => FormControl.Single(FormControl.Points(o.View!.Inside.Height)));
        t.Get("InsideWidth As Single", o => FormControl.Single(FormControl.Points(o.View!.Inside.Width)));
        Placed(t);
        Shown(t, "ScrollBars As fmScrollBars", o => o.View!.ScrollBars, (o, v) => o.View!.ScrollBars = Bars(o, v, 3));
        Shown(t, "KeepScrollBarsVisible As fmScrollBars", o => o.View!.KeepScrollBarsVisible, (o, v) => o.View!.KeepScrollBarsVisible = Bars(o, v, 3));
        Shown(t, "VerticalScrollBarSide As fmVerticalScrollBarSide", o => o.View!.VerticalScrollBarSide, (o, v) => o.View!.VerticalScrollBarSide = Bars(o, v, 1));
        Shown(t, "ScrollHeight As Single", o => FormControl.Single(FormControl.Points(o.View!.ScrollHeight)), (o, v) => o.View!.ScrollHeight = FormControl.Measure(v, true));
        Shown(t, "ScrollWidth As Single", o => FormControl.Single(FormControl.Points(o.View!.ScrollWidth)), (o, v) => o.View!.ScrollWidth = FormControl.Measure(v, true));
        Later(t, "ScrollLeft As Single", o => FormControl.Single(FormControl.Points(o.View!.ScrollLeft)), (o, v) => o.View!.ScrollAsync(FormControl.Measure(v), o.View.ScrollTop, 8, 8));
        Later(t, "ScrollTop As Single", o => FormControl.Single(FormControl.Points(o.View!.ScrollTop)), (o, v) => o.View!.ScrollAsync(o.View.ScrollLeft, FormControl.Measure(v), 8, 8));
        Later(t, "Zoom As Integer", o => VbaValue.Integer((short)o.View!.Zoom), (o, v) => o.View!.ZoomAsync(v));
        t.Property("DesignMode As fmMode", o => o.View!.DesignMode, (o, v) => o.View!.DesignMode = FormControl.Among(v, -2, -1, 0));
        t.Property("ShowToolbox As fmMode", o => o.View!.ShowToolbox, (o, v) => o.View!.ShowToolbox = FormControl.Among(v, -2, -1, 0));
        t.Property("ShowGridDots As fmMode", o => o.View!.ShowGridDots, (o, v) => o.View!.ShowGridDots = FormControl.Among(v, -2, -1, 0));
        t.Property("SnapToGrid As fmMode", o => o.View!.SnapToGrid, (o, v) => o.View!.SnapToGrid = FormControl.Among(v, -2, -1, 0));
        t.Property("GridX As Single", o => FormControl.Single(o.View!.GridX), (o, v) => o.View!.GridX = v);
        t.Property("GridY As Single", o => FormControl.Single(o.View!.GridY), (o, v) => o.View!.GridY = v);
        t.Method("Copy()", (o, _) => o.Dialog is { Focus: { } control } dialog ? dialog.CopyAsync(control) : default);
        t.Method("Cut()", (o, _) => o.Dialog is { Focus: { Edit: { } text } control } dialog ? dialog.CutAsync(control, text) : default);
        t.Method("Paste()", (o, _) => o.Dialog is { Focus: { } control } dialog ? dialog.PasteAsync(control) : default);
        t.Method("UndoAction()", (o, _) => o.Dialog?.Focus?.Edit?.UndoAsync() ?? default);
        t.Method("RedoAction()", (o, _) => o.Dialog?.Focus?.Edit?.RedoAsync() ?? default);
        t.Method("Repaint()", o => o.Show());
        t.Method("Scroll([xAction], [yAction])", (o, a) => o.View!.ScrollAsync(a.Has(0) ? a.Region.ToLong(a[0]) : 0, a.Has(1) ? a.Region.ToLong(a[1]) : 0));
        t.Method("SetDefaultTabOrder()", o => o.OrderByPlace());
        t.Hide("Selected, DesignMode, ShowToolbox, ShowGridDots, SnapToGrid, GridX, GridY");
        t.Default("Controls");
    }

    /// <summary>Error 5 for a dialog and a frame, 380 for a page (measured).</summary>
    static int Bars(FormControl holder, int value, int most) => value >= 0 && value <= most ? value : throw (holder.Kind == VbaControlKind.Page ? FormErrors.Refused() : VbaErrors.Invalid());

    static void Framed(VbaTypeBuilder<FormControl> t)
    {
        Shown(t, "BackColor As Long", o => o.BackColor, (o, v) => o.BackColor = FormControl.Color(v));
        Bordered(t);
        t.Get("Font As Font", o => o.Font);
        t.Set("Font As Font", (o, v) => o.TakeFont(v));
        Shown(t, "ForeColor As Long", o => o.ForeColor, (o, v) => o.ForeColor = FormControl.Color(v));
        Pointed(t);
    }

    static void Held(VbaTypeBuilder<FormControl> t)
    {
        t.Event("AddControl(ByVal Control As Control)");
        t.Event("RemoveControl(ByVal Control As Control)");
        t.Event("Layout()");
        t.Event("Scroll(ByVal ActionX As fmScrollAction, ByVal ActionY As fmScrollAction, ByVal RequestDx As Single, ByVal RequestDy As Single, ByVal ActualDx As ReturnSingle, ByVal ActualDy As ReturnSingle)");
        t.Event("Zoom(ByRef Percent As Integer)");
        Touched(t);
        Typed(t);
    }

    static readonly VbaType Frame = VbaType.Of<FormControl>("Frame", t =>
    {
        Holding(t);
        Framed(t);
        Held(t);
        t.Inherits(Control);
        // Measured, as with the other calls of StandsFor: a frame and a multipage are taken for a UserForm, an option button and a toggle button for a CheckBox, a page for a Control.
        t.StandsFor(UserForm!);
    });

    static readonly VbaType Page = VbaType.Of<FormControl>("Page", t =>
    {
        Holding(t);
        t.Property("Name As String", o => o.Name, (o, v) => o.Rename(v));
        t.Property("Tag As String", o => o.Tag, (o, v) => o.Tag = v);
        t.Property("ControlTipText As String", o => o.Tip, (o, v) => o.Tip = v);
        Lettered(t);
        t.Property("Index As Long", o => o.Tab!.strip.Items.IndexOf(o.Tab), (o, v) => o.Tab!.strip.Move(o.Tab, v));
        Later(t, "Visible As Boolean", o => o.IsVisible, (o, v) => o.SetVisibleAsync(v));
        t.Property("TransitionEffect As fmTransitionEffect", o => o.View!.TransitionEffect, (o, v) => o.View!.TransitionEffect = FormControl.UpTo(v, 12));
        t.Property("TransitionPeriod As Long", o => o.View!.TransitionPeriod, (o, v) => o.View!.TransitionPeriod = FormControl.UpTo(v, 10000));
        t.Get("Parent As Object", o => o.ParentObject);
        t.StandsFor(Control);
    });

    internal static readonly VbaType UserForm = VbaType.Of<FormControl>("UserForm", t =>
    {
        Holding(t);
        Framed(t);
        t.Property("DrawBuffer As Long", o => o.View!.DrawBuffer, (o, v) => o.View!.DrawBuffer = v >= 16000 && v <= 1048576 ? (int)v : throw FormErrors.Refused());

        // What the window of the dialog has beside.
        t.Property("Name As String", o => Alive(o).Root.Name, (_, _) => throw VbaErrors.Raise(382));
        t.Property("Tag As String", o => Alive(o).Root.Tag, (o, v) => Alive(o).Root.Tag = v);
        t.Property("Caption As String", o => Alive(o).Root.Caption, (o, v) => Alive(o).Root.Fit(() => o.Caption = v));
        t.Property("HelpContextID As Long", o => o.HelpTopic, (o, v) => o.HelpTopic = v);
        t.Property("StartUpPosition As Integer", o => VbaValue.Integer((short)Alive(o).StartUpPosition), (o, v) => Alive(o).StartUpPosition = FormControl.UpTo(v, 3));
        t.Property("Left As Single", o => FormControl.Single(Alive(o).Left), (o, v) => Alive(o).MoveTo(v, o.Dialog!.Top));
        t.Property("Top As Single", o => FormControl.Single(Alive(o).Top), (o, v) => Alive(o).MoveTo(o.Dialog!.Left, v));
        Later(t, "Width As Single", o => FormControl.Single(Alive(o).OuterWidth), (o, v) => Alive(o).SizeAsync(v, o.Dialog!.OuterHeight));
        Later(t, "Height As Single", o => FormControl.Single(Alive(o).OuterHeight), (o, v) => Alive(o).SizeAsync(o.Dialog!.OuterWidth, v));
        t.Property("Visible As Boolean", o => Alive(o).IsVisible, (_, _) => throw VbaErrors.Raise(383));
        t.Property("WhatsThisButton As Boolean", o => Alive(o).HasHelpButton, (o, v) => { Alive(o).Decide("WhatsThisButton", v, 383); o.Dialog!.HasHelpButton = v; });
        t.Property("WhatsThisHelp As Boolean", o => Alive(o).HasHelp, (o, v) => { Alive(o).Decide("WhatsThisHelp", v, 383); o.Dialog!.HasHelp = v; });
        t.Property("RightToLeft As Boolean", o => Alive(o).IsRightToLeft, (o, v) => { Alive(o).Decide("RightToLeft", v, 383); o.Dialog!.IsRightToLeft = v; });
        t.Property("ShowModal As Boolean", o => Alive(o) is { Design: not null } designer ? designer.ShowsModal : throw VbaErrors.Raise(393), (o, v) => { Alive(o).Decide("ShowModal", v, 382); o.Dialog!.ShowsModal = v; });
        t.Method("Show([Modal])", (o, a) => Alive(o).ShowAsync(a[0]), "Shows the dialog; the macro waits until it is hidden or unloaded, except with vbModeless.");
        t.Method("Hide()", o => Alive(o).Hide(), "Hides the dialog, which stays loaded.");
        t.Method("Move([Left], [Top], [Width], [Height], [Layout])", (o, a) => Alive(o).MoveAsync(a));
        t.Method("PrintForm()", (o, a) =>
        {
            a.Host.PrintForm(Alive(o).Window);
        }, "Prints the dialog as it stands on the screen.");
        t.Method("WhatsThisMode()", _ => { });
        t.Harmless("WhatsThisMode");

        Held(t);
        t.Event("Initialize()");
        t.Event("Activate()");
        t.Event("Deactivate()");
        t.Event("QueryClose(ByRef Cancel As Integer, ByRef CloseMode As Integer)");
        t.Event("Resize()");
        t.Event("Terminate()");
        Dragged(t);
    });

    /// <summary>The dialog of a form; a program that holds one that is unloaded is told that it is gone (measured).</summary>
    static Dialog Alive(FormControl form) => form.Dialog is { IsLoaded: true } dialog ? dialog : throw (form.Dialog is { EndedEarly: true } ? VbaErrors.Raise(VbaErrors.ObjectNotSet) : FormErrors.Raise(FormErrors.Gone));
}

/// <summary>The controls of a dialog, a frame or a page; the dialog's are all, those in frames and pages too.</summary>
sealed class ControlsObject(FormControl? holder) : VbaObject
{
    internal static readonly VbaType Described = VbaType.Of<ControlsObject>("Controls", t =>
    {
        t.Get("Count As Long", o => o.All.Count);
        t.Get("Item(varg) As Object", (o, a) => o.At(a[0]));
        t.Method("Add(bstrProgID As String, [Name], [Visible]) As Control", (o, a) => o.AddAsync(a));
        t.Method("Remove(varg)", (o, a) => o.RemoveAsync(o.At(a[0])));
        t.Method("Clear()", async (o, _) =>
        {
            foreach (var control in o.All.Where(c => !c.IsDesigned || c.Dialog is { Design: not null }).ToList())
                await o.RemoveAsync(control);
        });
        t.Method("Move(cx As Single, cy As Single)", async (o, a) =>
        {
            foreach (var control in o.All)
                await control.PlaceAsync(control.X + FormControl.Measure(a[0]), control.Y + FormControl.Measure(a[1]), control.Width, control.Height);
        });
        t.Method("SelectAll()", _ => { });
        t.Harmless("SelectAll");
        t.Hide("SelectAll");
        t.Default("Item");
        t.Each(o => o.All);
    });

    List<FormControl> All => holder?.Named.ToList() ?? [];

    public override VbaType Type => Described;

    public override object Identity => holder ?? (object)this;

    /// <summary>A control by its name or its number; error -2147024809 for one there is not (measured).</summary>
    FormControl At(VbaValue key)
    {
        if (key.AsObject is { } given)
            key = given is FormControl control ? control.Name : given.GetDefault();
        if (key.kind == VbaKind.String)
            return holder?.Find(key.Characters) ?? throw FormErrors.Raise(FormErrors.BadArgument);
        var all = All;
        return (holder?.Site.Machine?.Region ?? VbaRegion.Current).ToLong(key) is var i && i >= 0 && i < all.Count ? all[i] : throw FormErrors.Raise(FormErrors.BadArgument);
    }

    async ValueTask<VbaValue> AddAsync(VbaArguments a)
    {
        var name = a.Region.ToText(a[0]);
        if (FormsLibrary.KindOf(name) is not { } kind || holder == null)
        {
            // A class that is known to the system but is no control is another error (measured with "Excel.Sheet" and "Forms.HTML:Text.1").
            throw FormErrors.Raise(name.StartsWith("Forms.HTML:", StringComparison.OrdinalIgnoreCase) || name.StartsWith("Excel.", StringComparison.OrdinalIgnoreCase) ? FormErrors.BadArgument : FormErrors.NoClass);
        }
        if (holder.Dialog is { Design: not null } designer)
        {
            var designed = designer.DesignControl(holder, kind, a.Has(1) && a.Region.ToText(a[1]) is { Length: > 0 } given ? given : null);
            designed.IsVisible = !a.Has(2) || a.Region.ToBoolean(a[2]);
            return designed;
        }
        var control = FormControl.Fresh(holder, kind, a.Has(1) ? a.Region.ToText(a[1]) : null);
        control.IsVisible = !a.Has(2) || a.Region.ToBoolean(a[2]);
        holder.Put(control);
        await holder.RaiseAsync("AddControl", control);
        return control;
    }

    /// <summary>Takes a control out: only one that was put in while the program runs (measured: error 444 for a designed one).</summary>
    async ValueTask RemoveAsync(FormControl control)
    {
        if (control.Dialog is { Design: not null } designer)
        {
            designer.Undesign(control);
            return;
        }
        if (control.IsDesigned)
            throw VbaErrors.Raise(444);
        if (control.Dialog is { } dialog)
            await dialog.RemoveAsync(control);
    }
}

/// <summary>The pages of a multipage.</summary>
sealed class PagesObject(FormControl owner) : VbaObject
{
    internal static readonly VbaType Described = VbaType.Of<PagesObject>("Pages", t =>
    {
        t.Get("Count As Long", o => o.Strip.Items.Count);
        // Measured: a page there is not raises 5, not the error of a control or a tab there is not.
        t.Get("Item(varg) As Page", (o, a) => (o.Strip.Has(a[0], a.Region) ?? throw VbaErrors.Invalid()).Page);
        t.Method("Add([bstrName], [bstrCaption], [lIndex]) As Page", (o, a) => o.Strip.Add(a).Page);
        t.Method("Remove(varg)", (o, a) => o.Strip.RemoveAsync(o.Strip.At(a[0], a.Region)));
        t.Method("Clear()", async (o, _) =>
        {
            foreach (var tab in o.Strip.Items.ToList())
                await o.Strip.RemoveAsync(tab);
        });
        t.Default("Item");
        t.Each(o => o.Strip.Items.Select(tab => tab.Page!).ToList());
    });

    FormTabs Strip => owner.Tabs!;

    public override VbaType Type => Described;

    public override object Identity => owner;
}

/// <summary>The tabs of a tab strip.</summary>
sealed class TabsObject(FormControl owner) : VbaObject
{
    internal static readonly VbaType Described = VbaType.Of<TabsObject>("Tabs", t =>
    {
        t.Get("Count As Long", o => o.Strip.Items.Count);
        t.Get("Item(varg) As Tab", (o, a) => o.Strip.At(a[0], a.Region));
        t.Method("Add([bstrName], [bstrCaption], [lIndex]) As Tab", (o, a) => o.Strip.Add(a));
        t.Method("Remove(varg)", (o, a) => o.Strip.RemoveAsync(o.Strip.At(a[0], a.Region)));
        t.Method("Clear()", async (o, _) =>
        {
            foreach (var tab in o.Strip.Items.ToList())
                await o.Strip.RemoveAsync(tab);
        });
        t.Default("Item");
        t.Each(o => o.Strip.Items.ToList());
    });

    FormTabs Strip => owner.Tabs!;

    public override VbaType Type => Described;

    public override object Identity => owner;
}

/// <summary>A piece of data on its way to the clipboard or from it (MSForms.DataObject): texts by the numbers or names of their formats, 1 for a plain one.</summary>
sealed class DataObject : VbaObject
{
    /// <summary>The number of plain text among the clipboard's formats.</summary>
    const string Plain = "1";

    /// <summary>"Invalid FORMATETC structure": there is no such text.</summary>
    const int NoFormat = unchecked((int)0x80040064);

    internal static readonly VbaType Described = VbaType.Of<DataObject>("DataObject", t =>
    {
        t.Method("SetText(StoreData As String, [StoreFormat])", (o, a) => o.texts[Key(a, 1)] = a[0]);
        t.Method("GetText([Format]) As String", (o, a) => o.texts.TryGetValue(Key(a, 0), out var text) ? text : throw new VbaException(NoFormat, "Invalid FORMATETC structure."));
        t.Method("GetFormat(Format) As Boolean", (o, a) => o.texts.ContainsKey(Key(a, 0)));
        t.Method("Clear()", o => o.texts.Clear());
        t.Method("PutInClipboard()", (o, a) => Clipboard.WriteAsync(a.Host, o.texts.GetValueOrDefault(Plain, "")));
        t.Method("GetFromClipboard()", async (o, a) =>
        {
            o.texts.Clear();
            if (await Clipboard.ReadAsync(a.Host) is { Length: > 0 } text)
                o.texts[Plain] = text;
        });
        t.Unsupported("StartDrag([OKEffect]) As fmDropEffect", "nothing can be dragged out of a dialog here");
        t.Create(() => new DataObject());
    });

    readonly Dictionary<string, string> texts = new(StringComparer.OrdinalIgnoreCase);

    static string Key(VbaArguments a, int index) => a.Has(index) ? a.Region.ToText(a[index]) : Plain;

    public override VbaType Type => Described;
}

/// <summary>The clipboard as the host lets it be used.</summary>
static class Clipboard
{
    internal static ValueTask<string?> ReadAsync(IVbaHost host) => host.ReadClipboard();

    internal static ValueTask WriteAsync(IVbaHost host, string text) => text.Length > 0 ? host.WriteClipboard(text) : default;
}
