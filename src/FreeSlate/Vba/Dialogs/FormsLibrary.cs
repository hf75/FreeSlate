using FreeSlate.Vba.Forms;
using FreeSlate.Vba.Library;

namespace FreeSlate.Vba.Dialogs;

/// <summary>
/// The library MSForms: the dialogs of Office's macros and their controls. The members and the numbers of its enumerations are those of its type library; what
/// they do was measured with the questions in tests/corpus/xlsx/questions/vba/vbaforms.
/// </summary>
static partial class FormsLibrary
{
    public static readonly VbaLibrary Library = new("MSForms", Describe, "Microsoft Forms 2.0 Object Library");

    static void Describe(VbaLibrary l)
    {
        l.Add(Control, Label, TextBox, ComboBox, ListBox, CheckBox, OptionButton, ToggleButton, CommandButton, ScrollBar, SpinButton, TabStrip, MultiPage, Page, Image, Frame, UserForm);
        l.Add(ControlsObject.Described, PagesObject.Described, TabsObject.Described, FormTab.Described, DataObject.Described, NewFont, NewPicture);
        l.Add(ReturnValue.OfInteger, ReturnValue.OfBoolean, ReturnValue.OfText, ReturnValue.OfSingle, ReturnValue.OfEffect);
        l.Uses(StandardOle.Library);
        l.Enum("fmAction", "fmActionCut = 0, fmActionCopy, fmActionPaste, fmActionDragDrop");
        l.Enum("fmAlignment", "fmAlignmentLeft = 0, fmAlignmentRight");
        l.Enum("fmBackStyle", "fmBackStyleTransparent = 0, fmBackStyleOpaque");
        l.Enum("fmBorders", "fmBordersNone = 0, fmBordersBox, fmBordersLeft, fmBordersTop");
        l.Enum("fmBorderStyle", "fmBorderStyleNone = 0, fmBorderStyleSingle");
        l.Enum("fmButtonEffect", "fmButtonEffectFlat = 0, fmButtonEffectSunken = 2");
        l.Enum("fmButtonStyle", "fmButtonStylePushButton = 0, fmButtonStyleToggleButton");
        l.Enum("fmCycle", "fmCycleAllForms = 0, fmCycleCurrentForm = 2");
        l.Enum("fmDisplayStyle", "fmDisplayStyleText = 1, fmDisplayStyleList, fmDisplayStyleCombo, fmDisplayStyleCheckBox, fmDisplayStyleOptionButton, fmDisplayStyleToggle, fmDisplayStyleDropList");
        l.Enum("fmDragBehavior", "fmDragBehaviorDisabled = 0, fmDragBehaviorEnabled");
        l.Enum("fmDragState", "fmDragStateEnter = 0, fmDragStateLeave, fmDragStateOver");
        l.Enum("fmDropButtonStyle", "fmDropButtonStylePlain = 0, fmDropButtonStyleArrow, fmDropButtonStyleEllipsis, fmDropButtonStyleReduce");
        l.Enum("fmDropEffect", "fmDropEffectNone = 0, fmDropEffectCopy, fmDropEffectMove, fmDropEffectCopyOrMove");
        l.Enum("fmEnterFieldBehavior", "fmEnterFieldBehaviorSelectAll = 0, fmEnterFieldBehaviorRecallSelection");
        l.Enum("fmIMEMode", "fmIMEModeNoControl = 0, fmIMEModeOn, fmIMEModeOff, fmIMEModeDisable, fmIMEModeHiragana, fmIMEModeKatakana, fmIMEModeKatakanaHalf, fmIMEModeAlphaFull, fmIMEModeAlpha, fmIMEModeHangulFull, fmIMEModeHangul, fmIMEModeHanziFull, fmIMEModeHanzi");
        l.Enum("fmLayoutEffect", "fmLayoutEffectNone = 0, fmLayoutEffectInitiate");
        l.Enum("fmListStyle", "fmListStylePlain = 0, fmListStyleOption");
        l.Enum("fmMatchEntry", "fmMatchEntryFirstLetter = 0, fmMatchEntryComplete, fmMatchEntryNone");
        l.Enum("fmMode", "fmModeInherit = -2, fmModeOn = -1, fmModeOff = 0");
        l.Enum("fmMousePointer", "fmMousePointerDefault = 0, fmMousePointerArrow, fmMousePointerCross, fmMousePointerIBeam, fmMousePointerSizeNESW = 6, fmMousePointerSizeNS, fmMousePointerSizeNWSE, fmMousePointerSizeWE, fmMousePointerUpArrow, fmMousePointerHourGlass, fmMousePointerNoDrop, fmMousePointerAppStarting, fmMousePointerHelp, fmMousePointerSizeAll, fmMousePointerCustom = 99");
        l.Enum("fmMultiSelect", "fmMultiSelectSingle = 0, fmMultiSelectMulti, fmMultiSelectExtended");
        l.Enum("fmOrientation", "fmOrientationAuto = -1, fmOrientationVertical, fmOrientationHorizontal");
        l.Enum("fmPictureAlignment", "fmPictureAlignmentTopLeft = 0, fmPictureAlignmentTopRight, fmPictureAlignmentCenter, fmPictureAlignmentBottomLeft, fmPictureAlignmentBottomRight");
        l.Enum("fmPicturePosition", "fmPicturePositionLeftTop = 0, fmPicturePositionLeftCenter, fmPicturePositionLeftBottom, fmPicturePositionRightTop, fmPicturePositionRightCenter, fmPicturePositionRightBottom, fmPicturePositionAboveLeft, fmPicturePositionAboveCenter, fmPicturePositionAboveRight, fmPicturePositionBelowLeft, fmPicturePositionBelowCenter, fmPicturePositionBelowRight, fmPicturePositionCenter");
        l.Enum("fmPictureSizeMode", "fmPictureSizeModeClip = 0, fmPictureSizeModeStretch, fmPictureSizeModeZoom = 3");
        l.Enum("fmScrollAction", "fmScrollActionNoChange = 0, fmScrollActionLineUp, fmScrollActionLineDown, fmScrollActionPageUp, fmScrollActionPageDown, fmScrollActionBegin, fmScrollActionEnd, fmScrollActionPropertyChange = 8, fmScrollActionControlRequest, fmScrollActionFocusRequest");
        l.Enum("fmScrollBars", "fmScrollBarsNone = 0, fmScrollBarsHorizontal, fmScrollBarsVertical, fmScrollBarsBoth");
        l.Enum("fmShowDropButtonWhen", "fmShowDropButtonWhenNever = 0, fmShowDropButtonWhenFocus, fmShowDropButtonWhenAlways");
        l.Enum("fmShowListWhen", "fmShowListWhenNever = 0, fmShowListWhenButton, fmShowListWhenFocus, fmShowListWhenAlways");
        l.Enum("fmSpecialEffect", "fmSpecialEffectFlat = 0, fmSpecialEffectRaised, fmSpecialEffectSunken, fmSpecialEffectEtched, fmSpecialEffectBump = 6");
        l.Enum("fmStyle", "fmStyleDropDownCombo = 0, fmStyleDropDownList = 2");
        l.Enum("fmTabOrientation", "fmTabOrientationTop = 0, fmTabOrientationBottom, fmTabOrientationLeft, fmTabOrientationRight");
        l.Enum("fmTabStyle", "fmTabStyleTabs = 0, fmTabStyleButtons, fmTabStyleNone");
        l.Enum("fmTextAlign", "fmTextAlignLeft = 1, fmTextAlignCenter, fmTextAlignRight");
        l.Enum("fmTransitionEffect", "fmTransitionEffectNone = 0, fmTransitionEffectCoverUp, fmTransitionEffectCoverRightUp, fmTransitionEffectCoverRight, fmTransitionEffectCoverRightDown, fmTransitionEffectCoverDown, fmTransitionEffectCoverLeftDown, fmTransitionEffectCoverLeft, fmTransitionEffectCoverLeftUp, fmTransitionEffectPushUp, fmTransitionEffectPushRight, fmTransitionEffectPushDown, fmTransitionEffectPushLeft");
        l.Enum("fmVerticalScrollBarSide", "fmVerticalScrollBarSideRight = 0, fmVerticalScrollBarSideLeft");
        l.Enum("fmZOrder", "fmZOrderFront = 0, fmZOrderBack");
        l.Enum("fmPicPosition", "fmPicPositionCenter = 0, fmPicPositionTopLeft, fmPicPositionTopCenter, fmPicPositionTopRight, fmPicPositionCenterLeft, fmPicPositionCenterRight, fmPicPositionBottomLeft, fmPicPositionBottomCenter, fmPicPositionBottomRight");
        l.Enum("fmSnapPoint", "fmSnapPointTopLeft = 0, fmSnapPointTopCenter, fmSnapPointTopRight, fmSnapPointCenterLeft, fmSnapPointCenter, fmSnapPointCenterRight, fmSnapPointBottomLeft, fmSnapPointBottomCenter, fmSnapPointBottomRight");
    }

    /// <summary>The library of the box to choose cells in, which Excel gives beside.</summary>
    public static readonly VbaLibrary Edits = new("RefEdit", l => l.Add(RefEdit), "Ref Edit Control");

    static readonly VbaType NewFont = VbaType.Of<VbaObject>("NewFont", t =>
    {
        t.Create(() => new VbaFont { Name = "Tahoma" });
        t.Inherits(VbaFont.Described);
    });

    static readonly VbaType NewPicture = VbaType.Of<VbaObject>("NewPicture", t =>
    {
        t.Create(() => new VbaPicture([]));
        t.Inherits(VbaPicture.Described);
    });

    internal static VbaType TypeOf(VbaControlKind kind) => kind switch
    {
        VbaControlKind.Label => Label,
        VbaControlKind.TextBox => TextBox,
        VbaControlKind.ComboBox => ComboBox,
        VbaControlKind.ListBox => ListBox,
        VbaControlKind.CheckBox => CheckBox,
        VbaControlKind.OptionButton => OptionButton,
        VbaControlKind.ToggleButton => ToggleButton,
        VbaControlKind.CommandButton => CommandButton,
        VbaControlKind.ScrollBar => ScrollBar,
        VbaControlKind.SpinButton => SpinButton,
        VbaControlKind.TabStrip => TabStrip,
        VbaControlKind.MultiPage => MultiPage,
        VbaControlKind.Page => Page,
        VbaControlKind.Image => Image,
        VbaControlKind.Frame => Frame,
        VbaControlKind.RefEdit => RefEdit,
        VbaControlKind.Form => UserForm,
        _ => Control,
    };

    /// <summary>The control a class names that Controls.Add is given: "Forms.TextBox.1"; null for one that is none of these (measured: without the number at the end it is unknown).</summary>
    internal static VbaControlKind? KindOf(string className)
    {
        var name = className.Trim();
        if (name.Equals("RefEdit.Ctrl", StringComparison.OrdinalIgnoreCase))
            return VbaControlKind.RefEdit;
        if (!name.StartsWith("Forms.", StringComparison.OrdinalIgnoreCase) || !name.EndsWith(".1", StringComparison.Ordinal))
            return null;
        return name[6..^2].ToLowerInvariant() switch
        {
            "label" => VbaControlKind.Label,
            "textbox" => VbaControlKind.TextBox,
            "combobox" => VbaControlKind.ComboBox,
            "listbox" => VbaControlKind.ListBox,
            "checkbox" => VbaControlKind.CheckBox,
            "optionbutton" => VbaControlKind.OptionButton,
            "togglebutton" => VbaControlKind.ToggleButton,
            "commandbutton" => VbaControlKind.CommandButton,
            "scrollbar" => VbaControlKind.ScrollBar,
            "spinbutton" => VbaControlKind.SpinButton,
            "tabstrip" => VbaControlKind.TabStrip,
            "multipage" => VbaControlKind.MultiPage,
            "image" => VbaControlKind.Image,
            "frame" => VbaControlKind.Frame,
            _ => null,
        };
    }

    /// <summary>
    /// The type of a module's dialogs: those of every dialog with the module's controls as members of their own ("Me.TextBox1", "UserForm1.TextBox1"). A control that
    /// was put in while the program runs is reached by Controls alone, as in Excel.
    /// </summary>
    internal static VbaType TypeOf(string module, VbaForm? design)
    {
        var type = VbaType.Of<FormControl>(module, t =>
        {
            t.EventName("UserForm");
            foreach (var control in design?.All ?? [])
            {
                var name = control.Name;
                if (control.Kind != VbaControlKind.Other && VbaTypeNames.IsName(name))
                    t.Get(name + " As " + TypeOf(control.Kind).Name, o => o.Dialog!.Named(name));
            }
            t.Inherits(UserForm);
        });
        type.Library = Library;
        return type;
    }
}

static class VbaTypeNames
{
    /// <summary>Whether a text can be a name in a program.</summary>
    internal static bool IsName(string text) => text.Length > 0 && char.IsLetter(text[0]) && text.All(c => char.IsLetterOrDigit(c) || c == '_');
}
