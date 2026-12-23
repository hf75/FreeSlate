using FreeSlate.Vba.Forms;

namespace FreeSlate.Vba.Dialogs;

// The types of the controls, with what each has of its own. What several have is described once, in the groups at the end.
static partial class FormsLibrary
{
    // ---------------------------------------------------------------- what the holder gives every control

    static readonly VbaType Control = VbaType.Of<FormControl>("Control", t =>
    {
        t.Property("Cancel As Boolean", o => Only(o, VbaControlKind.CommandButton).IsCancel, (o, v) => Only(o, VbaControlKind.CommandButton).SetCancel(v));
        t.Property("Default As Boolean", o => Only(o, VbaControlKind.CommandButton).IsDefault, (o, v) => Only(o, VbaControlKind.CommandButton).SetDefault(v));
        Later(t, "ControlSource As String", o => Bound(o).CellSource, (o, v) => Bound(o).BindAsync(v));
        t.Property("RowSource As String", o => Listed(o).Source, (o, v) => Listed(o).SetSource(v));
        t.Get("RowSourceType As Integer", _ => VbaValue.Integer(0));
        t.Property("ControlTipText As String", o => o.Tip, (o, v) => o.Tip = v);
        t.Property("HelpContextID As Long", o => Stop(o).HelpTopic, (o, v) => Stop(o).HelpTopic = v);
        t.Property("TabStop As Boolean", o => Stop(o).TabStop, (o, v) => Stop(o).TabStop = v);
        t.Property("TabIndex As Integer", o => VbaValue.Integer((short)(o.HasTabIndex ? o : throw VbaErrors.Raise(438)).TabIndex), (o, v) => (o.HasTabIndex ? o : throw VbaErrors.Raise(438)).MoveTab(v));
        t.Property("Name As String", o => o.Name, (o, v) => o.Rename(v));
        t.Property("Tag As String", o => o.Tag, (o, v) => o.Tag = v);
        Later(t, "Visible As Boolean", o => o.IsVisible, (o, v) => o.SetVisibleAsync(v));
        Later(t, "Left As Single", o => FormControl.Single(FormControl.Points(o.X)), (o, v) => o.PlaceAsync(FormControl.Measure(v), o.Y, o.Width, o.Height));
        Later(t, "Top As Single", o => FormControl.Single(FormControl.Points(o.Y)), (o, v) => o.PlaceAsync(o.X, FormControl.Measure(v), o.Width, o.Height));
        Later(t, "Width As Single", o => FormControl.Single(FormControl.Points(o.Width)), (o, v) => o.PlaceAsync(o.X, o.Y, FormControl.Measure(v, true), o.Height));
        Later(t, "Height As Single", o => FormControl.Single(FormControl.Points(o.Height)), (o, v) => o.PlaceAsync(o.X, o.Y, o.Width, FormControl.Measure(v, true)));
        t.Get("OldLeft As Single", o => FormControl.Single(FormControl.Points(o.Before.X)));
        t.Get("OldTop As Single", o => FormControl.Single(FormControl.Points(o.Before.Y)));
        t.Get("OldWidth As Single", o => FormControl.Single(FormControl.Points(o.Before.Width)));
        t.Get("OldHeight As Single", o => FormControl.Single(FormControl.Points(o.Before.Height)));
        t.Get("LayoutEffect As fmLayoutEffect", o => o.Dialog is { IsLayingOut: true } ? 0 : throw VbaErrors.Raise(440));
        t.Property("InSelection As Boolean", _ => false, (_, _) => { });
        t.Get("Object As Object", o => o);
        t.Get("Parent As Object", o => o.ParentObject);
        Later(t, "BoundValue As Variant", o => o.BoundValue, (o, v) => o.SetValueAsync(v));
        t.Method("Move([Left], [Top], [Width], [Height], [Layout])", (o, a) => o.MoveAsync(a));
        t.Method("ZOrder([zPosition])", (o, a) => o.Reorder(a.Has(0) && a.Region.ToLong(a[0]) != 0));
        t.Method("SetFocus()", (o, _) => o.Dialog?.SetFocusAsync(o) ?? default);
        t.Method("Select(SelectInGroup As Boolean)", (_, _) => { });
        t.Hide("RowSourceType, InSelection, BoundValue, Select");
        // Programs work with all controls through a variable of this type, and with what only some have too.
        t.Extensible();
    });

    static FormControl Only(FormControl control, VbaControlKind kind) => control.Kind == kind ? control : throw VbaErrors.Raise(438);

    /// <summary>A control that can be bound to a cell; error 438 for others (measured for labels, buttons, pictures, frames, tab strips and multipages).</summary>
    static FormControl Bound(FormControl control) =>
        control.Edit != null || control.Rows != null || control.Bar != null || control.Kind is VbaControlKind.CheckBox or VbaControlKind.OptionButton or VbaControlKind.ToggleButton ? control : throw VbaErrors.Raise(438);

    static FormRows Listed(FormControl control) => control.Rows ?? throw VbaErrors.Raise(438);

    static FormControl Stop(FormControl control) => control.TakesFocus ? control : throw VbaErrors.Raise(438);

    // ---------------------------------------------------------------- the kinds

    static readonly VbaType Label = VbaType.Of<FormControl>("Label", t =>
    {
        Fitting(t);
        Ground(t);
        Bordered(t);
        Captioned(t);
        Lettered(t);
        Fonts(t);
        Pointed(t);
        Pictured(t);
        Common(t);
        t.Property("_Value As String", o => o.Caption, (o, v) => o.Fit(() => o.Caption = v));
        t.Hide("_Value");
        t.Default("Caption");
        Touched(t);
        t.Inherits(Control);
    });

    static readonly VbaType CommandButton = VbaType.Of<FormControl>("CommandButton", t =>
    {
        Fitting(t);
        Ground(t);
        Captioned(t);
        Lettered(t);
        Fonts(t);
        Pointed(t);
        Pictured(t);
        Common(t);
        Locked(t);
        t.Property("TakeFocusOnClick As Boolean", o => o.TakesFocusOnClick, (o, v) => o.TakesFocusOnClick = v);
        Later(t, "Value As Boolean", _ => false, (o, v) => o.SetValueAsync(v));
        t.Hide("Value");
        t.Default("Value");
        Touched(t);
        Typed(t);
        t.Inherits(Control);
    });

    static void DescribeText(VbaTypeBuilder<FormControl> t)
    {
        Fitting(t);
        Ground(t);
        Bordered(t);
        Fonts(t);
        Pointed(t);
        Common(t);
        Locked(t);
        Written(t);
        Fit(t, "IntegralHeight As Boolean", o => o.Edit!.IsIntegral, (o, v) => o.Edit!.IsIntegral = v);
        Fit(t, "MultiLine As Boolean", o => o.Edit!.IsMultiLine, (o, v) => o.Edit!.IsMultiLine = v);
        Fit(t, "ScrollBars As fmScrollBars", o => o.Edit!.ScrollBars, (o, v) => o.Edit!.ScrollBars = FormControl.UpTo(v, 3));
        Shown(t, "PasswordChar As String", o => o.Edit!.PasswordSign, (o, v) => o.Edit!.PasswordSign = FormControl.Letter(v));
        t.Property("EnterKeyBehavior As Boolean", o => o.Edit!.EnterKeyBehavior, (o, v) => o.Edit!.EnterKeyBehavior = v);
        t.Property("TabKeyBehavior As Boolean", o => o.Edit!.TabKeyBehavior, (o, v) => o.Edit!.TabKeyBehavior = v);
        t.Property("CurLine As Long", o => WithFocus(o).LineOf(o.Edit!.Caret), (o, v) => WithFocus(o).GoToLine(v));
        Later(t, "Value As Variant", o => o.Value, (o, v) => o.SetValueAsync(v));
        Later(t, "Text As String", o => o.Edit!.Text, (o, v) => o.Edit!.SetAsync(v));
        t.Get("DisplayStyle As fmDisplayStyle", _ => 1);
        t.Hide("BordersSuppress, DisplayStyle, Valid, CurY, CurTargetY, DropButtonStyle, ShowDropButtonWhen");
        t.Default("Value");
        t.Event("Change()");
        t.Event("DropButtonClick()");
        Touched(t, hasClick: false);
        Typed(t);
        t.Inherits(Control);
    }

    static readonly VbaType TextBox = VbaType.Of<FormControl>("TextBox", DescribeText);

    static readonly VbaType RefEdit = VbaType.Of<FormControl>("RefEdit", DescribeText);

    static readonly VbaType ComboBox = VbaType.Of<FormControl>("ComboBox", t =>
    {
        Fitting(t, hasWrap: false);
        Ground(t);
        Bordered(t);
        Fonts(t);
        Pointed(t);
        Common(t);
        Locked(t);
        Written(t);
        Listed(t);
        Shown(t, "ListRows As Long", o => o.Rows!.ListRows, (o, v) => o.Rows!.ListRows = FormControl.UpTo(v, int.MaxValue));
        t.Property("MatchRequired As Boolean", o => o.Rows!.IsMatchRequired, (o, v) => o.Rows!.IsMatchRequired = v);
        t.Get("MatchFound As Boolean", o => o.Rows!.IsMatch);
        Shown(t, "Style As fmStyle", o => o.Rows!.Style, (o, v) => o.Rows!.Style = FormControl.Among(v, 0, 2));
        t.Method("DropDown()", (o, _) => o.Dialog?.OpenListAsync(o) ?? default);
        Later(t, "Value As Variant", o => o.Value, (o, v) => o.SetValueAsync(v));
        Later(t, "Text As String", o => o.Edit!.Text, (o, v) => o.Rows!.SetTextAsync(v));
        t.Get("DisplayStyle As fmDisplayStyle", o => o.Rows!.Style == 2 ? 7 : 3);
        t.Hide("BordersSuppress, DisplayStyle, Valid, CurTargetY, CurY, ListCursor");
        t.Default("Value");
        t.Event("Change()");
        t.Event("DropButtonClick()");
        Touched(t);
        Typed(t);
        t.Inherits(Control);
    });

    static readonly VbaType ListBox = VbaType.Of<FormControl>("ListBox", t =>
    {
        Bordered(t);
        Fonts(t);
        Pointed(t);
        Common(t);
        Locked(t);
        Listed(t);
        Shown(t, "BackColor As Long", o => o.BackColor, (o, v) => o.BackColor = FormControl.Color(v));
        Shown(t, "TextAlign As fmTextAlign", o => o.TextAlign, (o, v) => o.TextAlign = FormControl.Among(v, 1, 2, 3));
        Fit(t, "IntegralHeight As Boolean", o => o.Rows!.IsIntegral, (o, v) => o.Rows!.IsIntegral = v);
        Shown(t, "MultiSelect As fmMultiSelect", o => o.Rows!.MultiSelect, (o, v) => o.Rows!.SetMultiSelect(FormControl.UpTo(v, 2)));
        t.Get("Selected(pvargIndex) As Boolean", (o, a) => o.Rows!.IsSelected(a.Region.ToLong(a[0])));
        t.Let("Selected(pvargIndex) As Boolean", (o, a, v) => o.Rows!.SelectAsync(a.Region.ToLong(a[0]), v));
        Later(t, "Value As Variant", o => o.Value, (o, v) => o.SetValueAsync(v));
        Later(t, "Text As String", o => o.Rows!.Text, (o, v) => o.Rows!.SetTextAsync(v));
        t.Get("DisplayStyle As fmDisplayStyle", _ => 2);
        t.Property("BordersSuppress As Boolean", o => o.BordersSuppress, (o, v) => o.BordersSuppress = v);
        t.Property("IMEMode As fmIMEMode", o => o.ImeMode, (o, v) => o.ImeMode = FormControl.UpTo(v, 12));
        t.Get("Valid As Boolean", _ => true);
        t.Hide("BordersSuppress, DisplayStyle, Valid, ListWidth, ListCursor");
        t.Default("Value");
        t.Event("Change()");
        Touched(t);
        Typed(t);
        t.Inherits(Control);
    });

    static readonly VbaType CheckBox = VbaType.Of<FormControl>("CheckBox", t => Switch(t, 4));

    static readonly VbaType OptionButton = VbaType.Of<FormControl>("OptionButton", t => Switch(t, 5));

    static readonly VbaType ToggleButton = VbaType.Of<FormControl>("ToggleButton", t => Switch(t, 6));

    /// <summary>What can be on and off. A toggle button has some properties only by name: reading them is refused with 394, setting them with 387 (measured).</summary>
    static void Switch(VbaTypeBuilder<FormControl> t, int style)
    {
        Fitting(t);
        Ground(t);
        Captioned(t);
        Lettered(t);
        Fonts(t);
        Pointed(t);
        Pictured(t);
        Common(t);
        Locked(t);
        Of(t, "Alignment As fmAlignment", o => o.Alignment, (o, v) => o.Alignment = FormControl.UpTo(v, 1));
        Of(t, "SpecialEffect As fmButtonEffect", o => o.SpecialEffect, (o, v) => o.SpecialEffect = FormControl.Among(v, 0, 2));
        Of(t, "GroupName As String", o => o.GroupName, (o, v) => o.GroupName = v);
        t.Property("TripleState As Boolean", o => o.IsTripleState, (o, v) => o.IsTripleState = v);
        t.Property("BordersSuppress As Boolean", o => o.BordersSuppress, (o, v) => o.BordersSuppress = v);
        t.Property("MultiSelect As fmMultiSelect", o => o.HiddenMultiSelect, (o, v) => o.HiddenMultiSelect = FormControl.UpTo(v, 2));
        t.Get("Valid As Boolean", _ => true);
        t.Get("DisplayStyle As fmDisplayStyle", _ => style);
        Later(t, "Value As Variant", o => o.Value, (o, v) => o.SetValueAsync(v));
        t.Hide("BordersSuppress, MultiSelect, Valid, DisplayStyle");
        t.Default("Value");
        t.Event("Change()");
        Touched(t);
        Typed(t);
        t.Inherits(Control);
        // Measured: "TypeOf c Is MSForms.CheckBox" is true for option buttons and toggle buttons too.
        if (style != 4)
            t.StandsFor(CheckBox);

        static void Of(VbaTypeBuilder<FormControl> t, string signature, Func<FormControl, VbaValue> get, Action<FormControl, VbaValue> let) => Shown(t, signature,
            o => o.Kind == VbaControlKind.ToggleButton ? throw FormErrors.Raise(FormErrors.NotReadable) : get(o), (o, v) =>
            {
                if (o.Kind != VbaControlKind.ToggleButton)
                {
                    let(o, v);
                    return;
                }
                // What is no number, or no text, is refused before (measured).
                if (!signature.EndsWith("String", StringComparison.Ordinal))
                    o.Region.ToLong(v);
                throw FormErrors.Raise(FormErrors.NotSettable);
            });
    }

    static readonly VbaType ScrollBar = VbaType.Of<FormControl>("ScrollBar", t =>
    {
        Stepped(t);
        Shown(t, "LargeChange As Long", o => o.Bar!.LargeChange, (o, v) => o.Bar!.LargeChange = v);
        Shown(t, "ProportionalThumb As Boolean", o => o.Bar!.IsProportional, (o, v) => o.Bar!.IsProportional = v);
        t.Event("Change()");
        t.Event("Scroll()");
        Dragged(t);
        Typed(t);
        t.Inherits(Control);
    });

    static readonly VbaType SpinButton = VbaType.Of<FormControl>("SpinButton", t =>
    {
        Stepped(t);
        t.Event("Change()");
        t.Event("SpinUp()");
        t.Event("SpinDown()");
        Dragged(t);
        Typed(t);
        t.Inherits(Control);
    });

    static readonly VbaType Image = VbaType.Of<FormControl>("Image", t =>
    {
        Fit(t, "AutoSize As Boolean", o => o.AutoSize, (o, v) => o.AutoSize = v);
        Ground(t, hasFore: false);
        Bordered(t);
        Pointed(t);
        Common(t);
        Placed(t);
        t.Event("Click()");
        t.Event("DblClick(ByVal Cancel As ReturnBoolean)");
        Moused(t);
        Dragged(t);
        t.Inherits(Control);
    });

    static readonly VbaType TabStrip = VbaType.Of<FormControl>("TabStrip", t =>
    {
        Tabbed(t);
        t.Get("Tabs As Tabs", o => new TabsObject(o));
        t.Get("SelectedItem As Tab", o => o.Tabs!.Front);
        Pointed(t);
        t.Get("ClientLeft As Single", o => FormControl.Single(FormControl.Points(FormSizes.ClientMeasure(o).X)));
        t.Get("ClientTop As Single", o => FormControl.Single(FormControl.Points(FormSizes.ClientMeasure(o).Y)));
        t.Get("ClientWidth As Single", o => FormControl.Single(FormControl.Points(FormSizes.ClientMeasure(o).Width)));
        t.Get("ClientHeight As Single", o => FormControl.Single(FormControl.Points(FormSizes.ClientMeasure(o).Height)));
        t.Default("Tabs");
        Indexed(t);
        t.Event("BeforeDragOver(ByVal Index As Long, ByVal Cancel As ReturnBoolean, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal DragState As fmDragState, ByVal Effect As ReturnEffect, ByVal Shift As Integer)");
        t.Event("BeforeDropOrPaste(ByVal Index As Long, ByVal Cancel As ReturnBoolean, ByVal Action As fmAction, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal Effect As ReturnEffect, ByVal Shift As Integer)");
        t.Event("Error(ByVal Number As Integer, ByVal Description As ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As ReturnBoolean)");
        t.Inherits(Control);
    });

    static readonly VbaType MultiPage = VbaType.Of<FormControl>("MultiPage", t =>
    {
        Tabbed(t);
        t.Get("Pages As Pages", o => new PagesObject(o));
        t.Get("SelectedItem As Page", o => o.Tabs!.FrontPage);
        t.Default("Pages");
        t.Event("AddControl(ByVal Index As Long, ByVal Control As Control)");
        t.Event("RemoveControl(ByVal Index As Long, ByVal Control As Control)");
        t.Event("Layout(ByVal Index As Long)");
        t.Event("Scroll(ByVal Index As Long, ByVal ActionX As fmScrollAction, ByVal ActionY As fmScrollAction, ByVal RequestDx As Single, ByVal RequestDy As Single, ByVal ActualDx As ReturnSingle, ByVal ActualDy As ReturnSingle)");
        t.Event("Zoom(ByVal Index As Long, ByRef Percent As Integer)");
        Indexed(t);
        t.Event("BeforeDragOver(ByVal Index As Long, ByVal Cancel As ReturnBoolean, ByVal Control As Control, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal State As fmDragState, ByVal Effect As ReturnEffect, ByVal Shift As Integer)");
        t.Event("BeforeDropOrPaste(ByVal Index As Long, ByVal Cancel As ReturnBoolean, ByVal Control As Control, ByVal Action As fmAction, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal Effect As ReturnEffect, ByVal Shift As Integer)");
        t.Event("Error(ByVal Index As Long, ByVal Number As Integer, ByVal Description As ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As ReturnBoolean)");
        // "MultiPage1.Page2": its pages are found by their names.
        t.Extensible();
        t.Inherits(Control);
        t.StandsFor(UserForm!);
    });

    // ---------------------------------------------------------------- groups of members

    /// <summary>A property that is seen: the control is drawn again.</summary>
    static void Shown(VbaTypeBuilder<FormControl> t, string signature, Func<FormControl, VbaValue> get, Action<FormControl, VbaValue> let) => t.Property(signature, get, (o, v) =>
    {
        let(o, v);
        o.Show();
    });

    /// <summary>A property the size of the control may follow from.</summary>
    static void Fit(VbaTypeBuilder<FormControl> t, string signature, Func<FormControl, VbaValue> get, Action<FormControl, VbaValue> let) => t.Property(signature, get, (o, v) => o.Fit(() => let(o, v)));

    /// <summary>A property whose change raises events the program has to hear before it goes on.</summary>
    static void Later(VbaTypeBuilder<FormControl> t, string signature, Func<FormControl, VbaValue> get, Func<FormControl, VbaValue, ValueTask> let)
    {
        t.Get(signature, get);
        t.Let(signature, (o, _, v) => let(o, v));
    }

    static void Fitting(VbaTypeBuilder<FormControl> t, bool hasWrap = true)
    {
        Fit(t, "AutoSize As Boolean", o => o.AutoSize, (o, v) => o.AutoSize = v);
        if (hasWrap)
            Fit(t, "WordWrap As Boolean", o => o.WordWrap, (o, v) => o.WordWrap = v);
        Shown(t, "TextAlign As fmTextAlign", o => o.TextAlign, (o, v) => o.TextAlign = FormControl.Among(v, 1, 2, 3));
    }

    static void Ground(VbaTypeBuilder<FormControl> t, bool hasFore = true)
    {
        Shown(t, "BackColor As Long", o => o.BackColor, (o, v) => o.BackColor = FormControl.Color(v));
        Shown(t, "BackStyle As fmBackStyle", o => o.BackStyle, (o, v) => o.BackStyle = FormControl.UpTo(v, 1));
    }

    static void Bordered(VbaTypeBuilder<FormControl> t)
    {
        Shown(t, "BorderColor As Long", o => o.BorderColor, (o, v) => o.BorderColor = FormControl.Color(v));
        // A line and an effect exclude each other: setting one takes the other away (measured). The size stays as it is, also of one that sizes itself (measured).
        Shown(t, "BorderStyle As fmBorderStyle", o => o.BorderStyle, (o, v) => o.SetBorder(FormControl.UpTo(v, 1), v.bits != 0 ? 0 : o.SpecialEffect));
        Shown(t, "SpecialEffect As fmSpecialEffect", o => o.SpecialEffect, (o, v) => o.SetBorder(v.bits != 0 ? 0 : o.BorderStyle, FormControl.Among(v, 0, 1, 2, 3, 6)));
    }

    static void Captioned(VbaTypeBuilder<FormControl> t) => Fit(t, "Caption As String", o => o.Caption, (o, v) => o.Caption = v);

    static void Lettered(VbaTypeBuilder<FormControl> t) => Shown(t, "Accelerator As String", o => o.Accelerator, (o, v) => o.Accelerator = FormControl.Letter(v));

    static void Fonts(VbaTypeBuilder<FormControl> t)
    {
        t.Get("Font As Font", o => o.Font);
        t.Set("Font As Font", (o, v) => o.TakeFont(v));
        // "Label1.Font = "Arial"" is no way to its name (measured).
        t.Let("Font As Font", (_, _) => throw VbaErrors.Raise(VbaErrors.NoSuchMember));
        t.Property("FontName As String", o => o.Font.Name, (o, v) => o.ChangeFont(f => f.Name = v));
        t.Property("FontSize As Currency", o => Money(o.Font.Size), (o, v) => o.ChangeFont(f => f.Size = o.Region.ToDouble(v) is >= 0 and var size ? size : throw FormErrors.Refused()));
        t.Property("FontBold As Boolean", o => o.Font.IsBold, (o, v) => o.ChangeFont(f => f.IsBold = v));
        t.Property("FontItalic As Boolean", o => o.Font.IsItalic, (o, v) => o.ChangeFont(f => f.IsItalic = v));
        t.Property("FontUnderline As Boolean", o => o.Font.IsUnderlined, (o, v) => o.ChangeFont(f => f.IsUnderlined = v));
        t.Property("FontStrikethru As Boolean", o => o.Font.IsStruckThrough, (o, v) => o.ChangeFont(f => f.IsStruckThrough = v));
        t.Property("FontWeight As Integer", o => VbaValue.Integer((short)o.Font.Weight), (o, v) => o.ChangeFont(f => f.Weight = FormControl.UpTo(o.Region.ToInteger(v), short.MaxValue)));
        t.Hide("FontName, FontSize, FontBold, FontItalic, FontUnderline, FontStrikethru, FontWeight");
        Shown(t, "ForeColor As Long", o => o.ForeColor, (o, v) => o.ForeColor = FormControl.Color(v));
    }

    static VbaValue Money(double size) => VbaValue.Currency((long)Math.Round(size * 10000));

    static void Common(VbaTypeBuilder<FormControl> t) => Later(t, "Enabled As Boolean", o => o.IsEnabled, (o, v) => o.SetEnabledAsync(v));

    static void Locked(VbaTypeBuilder<FormControl> t) => t.Property("Locked As Boolean", o => o.IsLocked, (o, v) => o.IsLocked = v);

    static void Pointed(VbaTypeBuilder<FormControl> t)
    {
        t.Property("MousePointer As fmMousePointer", o => o.MousePointer, (o, v) => o.MousePointer = v == 99 ? 99 : FormControl.UpTo(v, 15));
        t.Get("MouseIcon As Picture", o => o.MouseIcon ?? new VbaPicture([]));
        t.Let("MouseIcon As Picture", (o, v) => o.MouseIcon = v.As<VbaPicture>());
        t.Set("MouseIcon As Picture", (o, v) => o.MouseIcon = v.As<VbaPicture>());
    }

    /// <summary>The picture beside a text. One that has none gives an empty picture, not Nothing (measured).</summary>
    static void Pictured(VbaTypeBuilder<FormControl> t)
    {
        t.Get("Picture As Picture", o => o.Picture ?? new VbaPicture([]));
        t.Let("Picture As Picture", (o, v) => o.Fit(() => o.Picture = Given(v)));
        t.Set("Picture As Picture", (o, v) => o.Fit(() => o.Picture = Given(v)));
        Fit(t, "PicturePosition As fmPicturePosition", o => o.PicturePosition, (o, v) => o.PicturePosition = FormControl.UpTo(v, 12));
    }

    static VbaPicture? Given(VbaValue value) => value.As<VbaPicture>() is { Kind: not 0 } picture ? picture : null;

    /// <summary>The picture that fills a ground: Nothing where there is none (measured).</summary>
    internal static void Placed(VbaTypeBuilder<FormControl> t)
    {
        t.Get("Picture As Picture", o => o.Picture);
        t.Let("Picture As Picture", (o, v) => o.Fit(() => o.Picture = Given(v)));
        t.Set("Picture As Picture", (o, v) => o.Fit(() => o.Picture = Given(v)));
        Shown(t, "PictureAlignment As fmPictureAlignment", o => o.PictureAlignment, (o, v) => o.PictureAlignment = FormControl.UpTo(v, 4));
        Shown(t, "PictureSizeMode As fmPictureSizeMode", o => o.PictureSizeMode, (o, v) => o.PictureSizeMode = FormControl.Among(v, 0, 1, 3));
        Shown(t, "PictureTiling As Boolean", o => o.PictureTiling, (o, v) => o.PictureTiling = v);
    }

    /// <summary>Error 2185 where the control has not the focus: only then it knows lines and places (measured).</summary>
    static FormText WithFocus(FormControl control) => control.HasFocus && control.Dialog is { IsVisible: true } ? control.Edit! : throw FormErrors.Raise(FormErrors.NeedsFocus);

    static void Written(VbaTypeBuilder<FormControl> t)
    {
        t.Property("AutoTab As Boolean", o => o.Edit!.AutoTab, (o, v) => o.Edit!.AutoTab = v);
        t.Property("AutoWordSelect As Boolean", o => o.Edit!.AutoWordSelect, (o, v) => o.Edit!.AutoWordSelect = v);
        t.Property("BordersSuppress As Boolean", o => o.BordersSuppress, (o, v) => o.BordersSuppress = v);
        t.Property("DragBehavior As fmDragBehavior", o => o.DragBehavior, (o, v) => o.DragBehavior = FormControl.UpTo(v, 1));
        Shown(t, "DropButtonStyle As fmDropButtonStyle", o => o.Edit!.DropButtonStyle, (o, v) => o.Edit!.DropButtonStyle = FormControl.UpTo(v, 3));
        Shown(t, "ShowDropButtonWhen As fmShowDropButtonWhen", o => o.Edit!.ShowDropButtonWhen, (o, v) => o.Edit!.ShowDropButtonWhen = FormControl.UpTo(v, 2));
        t.Property("EnterFieldBehavior As fmEnterFieldBehavior", o => o.EnterFieldBehavior, (o, v) => o.EnterFieldBehavior = FormControl.UpTo(v, 1));
        Shown(t, "HideSelection As Boolean", o => o.Edit!.HidesSelection, (o, v) => o.Edit!.HidesSelection = v);
        t.Property("IMEMode As fmIMEMode", o => o.ImeMode, (o, v) => o.ImeMode = FormControl.UpTo(v, 12));
        t.Property("MaxLength As Long", o => o.Edit!.MaxLength, (o, v) => o.Edit!.MaxLength = FormControl.UpTo(v, int.MaxValue));
        Fit(t, "SelectionMargin As Boolean", o => o.Edit!.HasSelectionMargin, (o, v) => o.Edit!.HasSelectionMargin = v);
        t.Get("LineCount As Long", o => WithFocus(o).Lines.Count);
        t.Property("CurX As Long", o => FormSizes.MeasureOf(WithFocus(o).XOf(o.Edit!.Caret)), (o, v) => WithFocus(o).GoToX(v));
        t.Property("CurY As Long", o => FormSizes.MeasureOf(WithFocus(o).LineOf(o.Edit!.Caret) * FormFont.Of(o).Height), (_, _) => { });
        t.Get("CurTargetX As Long", o => FormSizes.MeasureOf(WithFocus(o).XOf(o.Edit!.Caret)));
        t.Get("CurTargetY As Long", o => FormSizes.MeasureOf(WithFocus(o).LineOf(o.Edit!.Caret) * FormFont.Of(o).Height));
        t.Property("SelStart As Long", o => o.Edit!.Told(o.Edit.Start), (o, v) => o.Edit!.SelectTold(FormControl.UpTo(v, int.MaxValue), null));
        t.Property("SelLength As Long", o => o.Edit!.Told(o.Edit.End) - o.Edit.Told(o.Edit.Start), (o, v) => o.Edit!.SelectTold(null, Math.Max(0, (int)v)));
        t.Get("SelText As String", o => o.Edit!.SelectedText);
        t.Let("SelText As String", async (o, _, v) => await o.Edit!.WriteAsync(v, false, false));
        t.Get("TextLength As Long", o => o.Edit!.Text.Length);
        t.Get("Valid As Boolean", _ => true);
        t.Get("CanPaste As Boolean", async (o, a) => await Clipboard.ReadAsync(a.Host) is { Length: > 0 });
        t.Method("Copy()", (o, a) => Clipboard.WriteAsync(a.Host, o.Edit!.CopiedText));
        t.Method("Cut()", async (o, a) =>
        {
            await Clipboard.WriteAsync(a.Host, o.Edit!.CopiedText);
            await o.Edit.WriteAsync("", false);
        });
        t.Method("Paste()", async (o, a) =>
        {
            if (await Clipboard.ReadAsync(a.Host) is { Length: > 0 } text)
                await o.Edit!.WriteAsync(text, false);
        });
    }

    static void Listed(VbaTypeBuilder<FormControl> t)
    {
        t.Property("BoundColumn As Variant", o => o.Rows!.BoundColumn, (o, v) => o.Rows!.BoundColumn = Number(o, v, 0));
        t.Property("TextColumn As Variant", o => o.Rows!.TextColumn, (o, v) => o.Rows!.SetTextColumn(Number(o, v, -1)));
        Shown(t, "ColumnCount As Long", o => o.Rows!.ColumnCount, (o, v) => o.Rows!.ColumnCount = v >= -1 ? (int)v : throw FormErrors.Refused());
        Shown(t, "ColumnHeads As Boolean", o => o.Rows!.HasHeads, (o, v) => o.Rows!.SetHeads(v));
        Shown(t, "ColumnWidths As String", o => o.Rows!.ToldWidths, (o, v) => o.Rows!.Widths = FormRows.Parse(v, o.Region));
        t.Get("ListCount As Long", o => o.Rows!.Items.Count);
        Later(t, "ListIndex As Variant", o => o.Rows!.Index, (o, v) => o.Rows!.SetIndexAsync(Number(o, v, -1)));
        Fit(t, "ListStyle As fmListStyle", o => o.Rows!.ListStyle, (o, v) => o.Rows!.ListStyle = FormControl.UpTo(v, 1));
        Shown(t, "ListWidth As Variant", o => o.Rows!.ToldListWidth, (o, v) => o.Rows!.SetListWidth(v));
        Later(t, "MatchEntry As fmMatchEntry", o => o.Rows!.MatchEntry, (o, v) => o.Rows!.SetMatchEntryAsync(FormControl.UpTo(v, 2)));
        Shown(t, "TopIndex As Variant", o => o.Rows!.Items.Count == 0 ? -1 : o.Rows.Top, (o, v) => o.Rows!.SetTop(Number(o, v, -1)));
        t.Get("List([pvargIndex], [pvargColumn])", (o, a) => a.Has(0) ? o.Rows!.Get(a.Region.ToLong(a[0]), a.Has(1) ? a.Region.ToLong(a[1]) : 0) : o.Rows!.All(false));
        t.Let("List([pvargIndex], [pvargColumn])", async (o, a, v) =>
        {
            if (a.Has(0))
                o.Rows!.Set(a.Region.ToLong(a[0]), a.Has(1) ? a.Region.ToLong(a[1]) : 0, v);
            else
                await o.Rows!.FillAsync(v, false);
        });
        t.Get("Column([pvargColumn], [pvargIndex])", (o, a) => a.Has(0) ? o.Rows!.Get(a.Has(1) ? a.Region.ToLong(a[1]) : o.Rows.Index, a.Region.ToLong(a[0])) : o.Rows!.All(true));
        t.Let("Column([pvargColumn], [pvargIndex])", async (o, a, v) =>
        {
            if (a.Has(0))
                o.Rows!.Set(a.Has(1) ? a.Region.ToLong(a[1]) : o.Rows.Index, a.Region.ToLong(a[0]), v);
            else
                await o.Rows!.FillAsync(v, true);
        });
        t.Method("AddItem([pvargItem], [pvargIndex])", (o, a) => o.Rows!.Add(a[0], a[1]));
        t.Method("RemoveItem(pvargIndex)", (o, a) => o.Rows!.RemoveAsync(a.Region.ToLong(a[0])));
        t.Method("Clear()", (o, _) => o.Rows!.ClearAsync());
        t.Unsupported("ListCursor As Object", "a list has no cursor of a database here");
    }

    /// <summary>A number a property takes as Variant; error 380 for what is none (measured with "x" and Null).</summary>
    static int Number(FormControl control, VbaValue value, int least)
    {
        try
        {
            var number = control.Region.ToLong(value);
            return number >= least ? number : throw FormErrors.Refused();
        }
        catch (VbaException)
        {
            throw FormErrors.Refused();
        }
    }

    static void Stepped(VbaTypeBuilder<FormControl> t)
    {
        Shown(t, "BackColor As Long", o => o.BackColor, (o, v) => o.BackColor = FormControl.Color(v));
        Shown(t, "ForeColor As Long", o => o.ForeColor, (o, v) => o.ForeColor = FormControl.Color(v));
        Common(t);
        Pointed(t);
        Later(t, "Value As Long", o => o.Bar!.Value, (o, v) => o.Bar!.SetAsync(v));
        Later(t, "Min As Long", o => o.Bar!.Min, (o, v) => o.Bar!.BoundAsync(v, o.Bar.Max));
        Later(t, "Max As Long", o => o.Bar!.Max, (o, v) => o.Bar!.BoundAsync(o.Bar.Min, v));
        t.Property("SmallChange As Long", o => o.Bar!.SmallChange, (o, v) => o.Bar!.SmallChange = v);
        Shown(t, "Orientation As fmOrientation", o => o.Bar!.Orientation, (o, v) => o.Bar!.Orientation = FormControl.Among(v, -1, 0, 1));
        t.Property("Delay As Long", o => o.Bar!.Delay, (o, v) => o.Bar!.Delay = FormControl.UpTo(v, int.MaxValue));
        t.Default("Value");
    }

    static void Tabbed(VbaTypeBuilder<FormControl> t)
    {
        Shown(t, "BackColor As Long", o => o.BackColor, (o, v) => o.BackColor = FormControl.Color(v));
        Fonts(t);
        Common(t);
        Fit(t, "MultiRow As Boolean", o => o.Tabs!.IsMultiRow, (o, v) => o.Tabs!.IsMultiRow = v);
        Fit(t, "Style As fmTabStyle", o => o.Tabs!.Style, (o, v) => o.Tabs!.Style = FormControl.UpTo(v, 2));
        Fit(t, "TabOrientation As fmTabOrientation", o => o.Tabs!.Orientation, (o, v) => o.Tabs!.Orientation = FormControl.UpTo(v, 3));
        Fit(t, "TabFixedWidth As Single", o => FormControl.Single(FormControl.Points(o.Tabs!.FixedWidth)), (o, v) => o.Tabs!.FixedWidth = FormTabs.Fixed(v));
        Fit(t, "TabFixedHeight As Single", o => FormControl.Single(FormControl.Points(o.Tabs!.FixedHeight)), (o, v) => o.Tabs!.FixedHeight = FormTabs.Fixed(v));
        Later(t, "Value As Long", o => o.Tabs!.Index, (o, v) => o.Tabs!.SetAsync(v));
    }

    // ---------------------------------------------------------------- events

    /// <summary>The mouse: a label, a button and most others have the same.</summary>
    static void Touched(VbaTypeBuilder<FormControl> t, bool hasClick = true)
    {
        if (hasClick)
            t.Event("Click()");
        t.Event("DblClick(ByVal Cancel As ReturnBoolean)");
        Moused(t);
        Dragged(t);
    }

    static void Moused(VbaTypeBuilder<FormControl> t)
    {
        t.Event("MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)");
        t.Event("MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)");
        t.Event("MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)");
    }

    static void Typed(VbaTypeBuilder<FormControl> t)
    {
        t.Event("KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)");
        t.Event("KeyPress(ByVal KeyAscii As ReturnInteger)");
        t.Event("KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)");
    }

    /// <summary>What is dragged from elsewhere never comes here, and nothing raises Error: procedures for them are there and wait.</summary>
    static void Dragged(VbaTypeBuilder<FormControl> t)
    {
        t.Event("BeforeDragOver(ByVal Cancel As ReturnBoolean, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal DragState As fmDragState, ByVal Effect As ReturnEffect, ByVal Shift As Integer)");
        t.Event("BeforeDropOrPaste(ByVal Cancel As ReturnBoolean, ByVal Action As fmAction, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal Effect As ReturnEffect, ByVal Shift As Integer)");
        t.Event("Error(ByVal Number As Integer, ByVal Description As ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As ReturnBoolean)");
    }

    /// <summary>The events of what has tabs, with the number of the tab under the mouse.</summary>
    static void Indexed(VbaTypeBuilder<FormControl> t)
    {
        t.Event("Change()");
        t.Event("Click(ByVal Index As Long)");
        t.Event("DblClick(ByVal Index As Long, ByVal Cancel As ReturnBoolean)");
        t.Event("MouseDown(ByVal Index As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)");
        t.Event("MouseMove(ByVal Index As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)");
        t.Event("MouseUp(ByVal Index As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)");
        Typed(t);
    }
}
