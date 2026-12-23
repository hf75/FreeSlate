using static FreeSlate.Vba.Forms.FormType;

namespace FreeSlate.Vba.Forms;

/// <summary>
/// The structures of dialogs and their controls ([MS-OFORMS] 2.2 and 2.3): which bit of the mask stands for which value, how it is stored, and what it is where the file says nothing.
/// Colors count as the file has them: 0x8000000F is the 15th of the system's.
/// </summary>
static class FormLayouts
{
    const long ButtonText = 0x80000012, ButtonFace = 0x8000000F, Window = 0x80000005, WindowText = 0x80000008, Frame = 0x80000006;
    const long AboveCenter = 0x00070001;

    static readonly FormField Bits = new(2, "VariousPropertyBits", Long, 0x0000001B);

    public static readonly FormLayout CommandButton = new(0x0200,
        new(0, "ForeColor", Long, ButtonText), new(1, "BackColor", Long, ButtonFace), Bits, new(3, "Caption", FormType.Text), new(4, "PicturePosition", Long, AboveCenter), new(5, "Size", Pair), new(6, "MousePointer", FormType.Byte),
        new(7, "Picture", Thing), new(8, "Accelerator", Word), new(9, "TakeFocusOnClick", Flag), new(10, "MouseIcon", Thing));

    public static readonly FormLayout Label = new(0x0200,
        new(0, "ForeColor", Long, ButtonText), new(1, "BackColor", Long, ButtonFace), Bits with { Default = 0x0080001B }, new(3, "Caption", FormType.Text), new(4, "PicturePosition", Long, AboveCenter), new(5, "Size", Pair),
        new(6, "MousePointer", FormType.Byte), new(7, "BorderColor", Long, Frame), new(8, "BorderStyle", Word), new(9, "SpecialEffect", Word), new(10, "Picture", Thing), new(11, "Accelerator", Word), new(12, "MouseIcon", Thing));

    public static readonly FormLayout Image = new(0x0200,
        new(2, "AutoSize", Flag), new(3, "BorderColor", Long, Frame), new(4, "BackColor", Long, ButtonFace), new(5, "BorderStyle", FormType.Byte, 1), new(6, "MousePointer", FormType.Byte), new(7, "PictureSizeMode", FormType.Byte),
        new(8, "SpecialEffect", FormType.Byte), new(9, "Size", Pair), new(10, "Picture", Thing), new(11, "PictureAlignment", FormType.Byte, 2), new(12, "PictureTiling", Flag), Bits with { Bit = 13 }, new(14, "MouseIcon", Thing));

    /// <summary>Text box, list box, combo box, check box, option button and toggle button.</summary>
    public static readonly FormLayout Morph = new(0x0200,
        Bits with { Bit = 0, Default = 0x2C80081B }, new(1, "BackColor", Long, Window), new(2, "ForeColor", Long, WindowText), new(3, "MaxLength", Long), new(4, "BorderStyle", FormType.Byte), new(5, "ScrollBars", FormType.Byte),
        new(6, "DisplayStyle", FormType.Byte, 1), new(7, "MousePointer", FormType.Byte), new(8, "Size", Pair), new(9, "PasswordChar", Word), new(10, "ListWidth", Long), new(11, "BoundColumn", Word, 1), new(12, "TextColumn", Word, 0xFFFF),
        new(13, "ColumnCount", Word, 1), new(14, "ListRows", Word, 8), new(15, "ColumnInfoCount", Word), new(16, "MatchEntry", FormType.Byte, 2), new(17, "ListStyle", FormType.Byte), new(18, "ShowDropButtonWhen", FormType.Byte),
        new(20, "DropButtonStyle", FormType.Byte, 1), new(21, "MultiSelect", FormType.Byte), new(22, "Value", FormType.Text), new(23, "Caption", FormType.Text), new(24, "PicturePosition", Long, AboveCenter), new(25, "BorderColor", Long, Frame),
        new(26, "SpecialEffect", Long, 2), new(27, "MouseIcon", Thing), new(28, "Picture", Thing), new(29, "Accelerator", Word), new(31, "Reserved", Flag), new(32, "GroupName", FormType.Text));

    /// <summary>The width of a column of a list.</summary>
    public static readonly FormLayout Column = new(0x0200, new FormField(0, "Width", Long, 0xFFFFFFFF));

    public static readonly FormLayout ScrollBar = new(0x0200,
        new(0, "ForeColor", Long, ButtonText), new(1, "BackColor", Long, ButtonFace), Bits, new(3, "Size", Pair), new(4, "MousePointer", FormType.Byte), new(5, "Min", Long), new(6, "Max", Long, 32767), new(7, "Position", Long),
        new(9, "PrevEnabled", Long, 1), new(10, "NextEnabled", Long, 1), new(11, "SmallChange", Long, 1), new(12, "LargeChange", Long, 1), new(13, "Orientation", Long, 0xFFFFFFFF), new(14, "ProportionalThumb", Word, 0xFFFF),
        new(15, "Delay", Long, 50), new(16, "MouseIcon", Thing));

    public static readonly FormLayout SpinButton = new(0x0200,
        new(0, "ForeColor", Long, ButtonText), new(1, "BackColor", Long, ButtonFace), Bits, new(3, "Size", Pair), new(5, "Min", Long), new(6, "Max", Long, 100), new(7, "Position", Long), new(8, "PrevEnabled", Long, 1),
        new(9, "NextEnabled", Long, 1), new(10, "SmallChange", Long, 1), new(11, "Orientation", Long, 0xFFFFFFFF), new(12, "Delay", Long, 50), new(13, "MouseIcon", Thing), new(14, "MousePointer", FormType.Byte));

    public static readonly FormLayout TabStrip = new(0x0200,
        new(0, "ListIndex", Long, 0xFFFFFFFF), new(1, "BackColor", Long, ButtonFace), new(2, "ForeColor", Long, ButtonText), new(4, "Size", Pair), new(5, "Items", Texts), new(6, "MousePointer", FormType.Byte), new(8, "TabOrientation", Long),
        new(9, "Style", Long), new(10, "MultiRow", Flag), new(11, "TabFixedWidth", Long), new(12, "TabFixedHeight", Long), new(13, "Tooltips", Flag), new(15, "TipStrings", Texts), new(17, "Names", Texts), Bits with { Bit = 18 },
        new(19, "NewVersion", Flag), new(20, "TabsAllocated", Long), new(21, "Tags", Texts), new(22, "TabData", Long), new(23, "Accelerators", Texts), new(24, "MouseIcon", Thing));

    /// <summary>A dialog, a frame, a page of a multipage, and the multipage itself as far as it holds pages.</summary>
    public static readonly FormLayout Form = new(0x0400,
        new(1, "BackColor", Long, ButtonFace), new(2, "ForeColor", Long, ButtonText), new(3, "NextAvailableID", Long), new(6, "BooleanProperties", Long, 4), new(7, "BorderStyle", FormType.Byte), new(8, "MousePointer", FormType.Byte),
        new(9, "ScrollBars", FormType.Byte, 0x0C), new(10, "DisplayedSize", Pair, 4000, 3000), new(11, "LogicalSize", Pair, 4000, 3000), new(12, "ScrollPosition", Pair), new(13, "GroupCount", Long), new(15, "MouseIcon", Thing),
        new(16, "Cycle", FormType.Byte), new(17, "SpecialEffect", FormType.Byte), new(18, "BorderColor", Long, ButtonText), new(19, "Caption", FormType.Text), new(20, "Font", Thing), new(21, "Picture", Thing), new(22, "Zoom", Long, 100),
        new(23, "PictureAlignment", FormType.Byte, 2), new(24, "PictureTiling", Flag), new(25, "PictureSizeMode", FormType.Byte), new(26, "ShapeCookie", Long), new(27, "DrawBuffer", Long));

    /// <summary>What a form keeps of each control in it.</summary>
    public static readonly FormLayout Site = new(0x0000,
        new(0, "Name", FormType.Text), new(1, "Tag", FormType.Text), new(2, "ID", Long), new(3, "HelpContextID", Long), new(4, "BitFlags", Long, 0x33), new(5, "ObjectStreamSize", Long), new(6, "TabIndex", Word, 0xFFFF), new(7, "ClsidCacheIndex", Word, 0x7FFF),
        new(8, "Position", Pair), new(9, "GroupID", Word), new(11, "ControlTipText", FormType.Text), new(12, "RuntimeLicKey", FormType.Text), new(13, "ControlSource", FormType.Text), new(14, "RowSource", FormType.Text));

    /// <summary>How a control writes its text.</summary>
    public static readonly FormLayout TextLook = new(0x0200,
        new(0, "FontName", FormType.Text), new(1, "FontEffects", Long), new(2, "FontHeight", Long, 160), new(4, "FontCharSet", FormType.Byte, 1), new(5, "FontPitchAndFamily", FormType.Byte), new(6, "ParagraphAlign", FormType.Byte, 1),
        new(7, "FontWeight", Word, 400));

    /// <summary>What the designer keeps for itself: the grid and what a click does.</summary>
    public static readonly FormLayout Design = new(0x0200,
        new(0, "BitFlags", Long, 0x15F55), new(1, "GridX", Long), new(2, "GridY", Long), new(3, "ClickControlMode", FormType.Byte), new(4, "DblClickControlMode", FormType.Byte));

    public static readonly FormLayout MultiPage = new(0x0200, new(1, "PageCount", Long), new(2, "ID", Long), new(3, "Flags", Flag));

    public static readonly FormLayout Page = new(0x0200, new(1, "TransitionEffect", Long), new(2, "TransitionPeriod", Long));
}
