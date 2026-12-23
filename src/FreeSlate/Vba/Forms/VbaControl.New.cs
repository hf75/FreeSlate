using System.Globalization;
using FreeSlate.Vba.Forms;

namespace FreeSlate.Vba;

// Controls put into a dialog and taken out of it.
public partial class VbaControl
{
    /// <summary>The longest name of a control.</summary>
    const int LongestName = 40;

    /// <summary>
    /// Puts a new control into the dialog, the frame or the page, in front of the others and last in the order of the Tab key, or a new page into the multipage: with the
    /// size, the colors and the font the designer of Office's editor gives it, at the left top.
    /// </summary>
    /// <param name="kind">What it is.</param>
    /// <param name="name">Its name; null for its kind and the first number that is free ("TextBox1").</param>
    /// <exception cref="InvalidOperationException">This holds no such controls, it stands too deep in others, or the name is none or another control has it.</exception>
    public VbaControl Add(VbaControlKind kind, string? name = null)
    {
        if (!HoldsOthers(Kind) || kind is VbaControlKind.Form or VbaControlKind.Other || kind == VbaControlKind.Page != (Kind == VbaControlKind.MultiPage))
            throw new InvalidOperationException($"A {Kind} cannot hold a {kind}.");
        // A multipage holds its pages, which hold others again.
        var depth = HoldsOthers(kind) ? kind == VbaControlKind.MultiPage ? 2 : 1 : 0;
        for (var holder = Parent; holder != null; holder = holder.Parent)
            depth++;
        if (depth > Deepest)
            throw new InvalidOperationException($"Controls stand in each other {Deepest} deep at most.");
        name = name == null ? FreeName(kind) : Checked(name, null, kind, this);
        var control = new VbaControl(kind, this) { Site = new FormRecord(FormLayouts.Site) { ["Name"] = name, ["ID"] = NextId(), ["TabIndex"] = (long)controls.Count, ["ClsidCacheIndex"] = (long)IndexOf(kind) } };
        // Pages a multipage begins with get their numbers beside its own.
        controls.Add(control);
        control.Begin(name);
        if (kind == VbaControlKind.RefEdit)
            control.Site["ClsidCacheIndex"] = (long)(0x8000 + ClassOf(RangeField));
        if (Kind == VbaControlKind.MultiPage)
            BeginPage(control);
        for (var holder = this; holder != null; holder = holder.Parent)
            holder.Holder!["NextAvailableID"] = Math.Max(holder.Holder.Number("NextAvailableID"), control.LastId);
        Counted();
        return control;
    }

    /// <summary>Takes a control out of the dialog, the frame or the page with all it holds, or a page out of the multipage. Its code stays, as in Office's editor.</summary>
    /// <exception cref="InvalidOperationException">It is not in this one.</exception>
    public void Remove(VbaControl control)
    {
        ArgumentNullException.ThrowIfNull(control);
        var at = controls.IndexOf(control);
        if (at < 0)
            throw new InvalidOperationException($"The {Kind} {Name} does not hold {control.Name}.");
        var place = control.TabIndex;
        controls.RemoveAt(at);
        control.Parent = null;
        foreach (var other in controls.Where(c => c.TabIndex > place))
            other.Site!["TabIndex"] = (long)(other.TabIndex - 1);
        if (Kind == VbaControlKind.MultiPage)
            RemoveTab(at);
        Counted();
    }

    /// <summary>Brings a control in front of those beside it, behind them, or anywhere between them.</summary>
    /// <param name="control">One of those in this one.</param>
    /// <param name="index">Its new place among them: 0 behind all others. The pages of a multipage are ordered as their tabs.</param>
    public void Move(VbaControl control, int index)
    {
        ArgumentNullException.ThrowIfNull(control);
        var at = controls.IndexOf(control);
        if (at < 0)
            throw new InvalidOperationException($"The {Kind} {Name} does not hold {control.Name}.");
        ArgumentOutOfRangeException.ThrowIfNegative(index);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(index, controls.Count);
        controls.RemoveAt(at);
        controls.Insert(index, control);
        if (Kind != VbaControlKind.MultiPage)
            return;
        var tab = TabList[at];
        TabList.RemoveAt(at);
        TabList.Insert(index, tab);
        for (var i = 0; i < controls.Count; i++)
            controls[i].Site!["TabIndex"] = (long)i;
    }

    /// <summary>Adds a tab to a tab strip; a multipage gets one with every page (<see cref="Add"/>).</summary>
    /// <param name="caption">What it is labelled with; null for its name.</param>
    /// <exception cref="InvalidOperationException">The control is no tab strip.</exception>
    public VbaTab AddTab(string? caption = null)
    {
        if (Kind != VbaControlKind.TabStrip)
            throw new InvalidOperationException($"A {Kind} has no tabs of its own.");
        var tab = NewTab(caption);
        if (Data.Number("ListIndex") == uint.MaxValue)
            Data["ListIndex"] = 0L;
        return tab;
    }

    /// <summary>Takes a tab out of a tab strip.</summary>
    /// <exception cref="InvalidOperationException">The control is no tab strip, or it is not one of its tabs.</exception>
    public void RemoveTab(VbaTab tab)
    {
        if (Kind != VbaControlKind.TabStrip || TabList.IndexOf(tab) is not (>= 0 and var at))
            throw new InvalidOperationException($"{Name} has no such tab.");
        RemoveTab(at);
    }

    void RemoveTab(int at)
    {
        if (at < TabList.Count)
            TabList.RemoveAt(at);
        // The one in front stays in front; where it was that, the next one is.
        if (Data.Number("ListIndex") is var front && front != uint.MaxValue && (front > at || front >= TabList.Count))
            Data["ListIndex"] = (long)(uint)((int)front - 1);
        ShowFront();
    }

    VbaTab NewTab(string? caption)
    {
        // The tabs of a multipage have names nobody sees, with a number that belongs to the multipage.
        var number = TabList.Count + 1;
        while (TabList.Exists(t => t.Name.Equals("Tab" + number.ToString(CultureInfo.InvariantCulture), StringComparison.OrdinalIgnoreCase)))
            number++;
        var name = "Tab" + number.ToString(CultureInfo.InvariantCulture);
        var tab = new VbaTab(this) { Name = name, Caption = caption ?? name };
        TabList.Add(tab);
        return tab;
    }

    /// <summary>Which class of the dialog's own list a class is, put there where it is missing.</summary>
    int ClassOf(byte[] entry)
    {
        var at = Classes.FindIndex(c => c.AsSpan().SequenceEqual(entry));
        if (at < 0)
        {
            Classes.Add(entry);
            at = Classes.Count - 1;
            Holder!.Set("BooleanProperties", NoClasses, false);
        }
        return at;
    }

    /// <summary>
    /// What a form says of the class of Excel's range field: the class itself, its events, its interface, and that its first property is the one bound to a
    /// cell ([MS-OFORMS] 3.4 shows such an entry).
    /// </summary>
    static readonly byte[] RangeField =
    [
        0, 0, 0x38, 0, 0x4B, 0, 0, 0, 0, 0, 0, 0,
        .. RangeClass.ToByteArray(), .. new Guid("8BD21D12-EC42-11CE-9E0D-00AA006002F3").ToByteArray(), .. new Guid("00024518-0000-0000-C000-000000000046").ToByteArray(),
    ];

    /// <summary>The largest number of a control in this one, or of this one.</summary>
    long LastId => Math.Max(Math.Max(Site?.Number("ID") ?? 0, StripSite?.Number("ID") ?? 0), Math.Max(Holder?.Number("NextAvailableID") ?? 0, controls.Select(c => c.LastId).DefaultIfEmpty().Max()));

    /// <summary>A number no control of the dialog has or had: storages are called by it.</summary>
    long NextId()
    {
        VbaControl top = this;
        while (top.Parent != null)
            top = top.Parent;
        return top.LastId + 1;
    }

    /// <summary>The form counts how often what it offers to programs changed.</summary>
    internal void Counted()
    {
        for (var holder = this; holder != null; holder = holder.Parent)
        {
            if (holder.Holder != null)
                holder.Holder["ShapeCookie"] = holder.Holder.Number("ShapeCookie") + 1;
        }
    }

    /// <summary>The controls among which a name has to be the only one: a multipage's pages, or all others of the dialog.</summary>
    static IEnumerable<VbaControl> Beside(VbaControlKind kind, VbaControl? holder) =>
        kind == VbaControlKind.Page ? holder?.controls ?? [] : (holder?.Form ?? holder)?.All.Where(c => c.Kind != VbaControlKind.Page) ?? [];

    static string Checked(string name, VbaControl? own, VbaControlKind kind, VbaControl? holder)
    {
        if (!VbaProject.IsName(name, LongestName, (holder?.Form)?.Module.Project.Encoding ?? System.Text.Encoding.Unicode))
            throw new InvalidOperationException($"'{name}' cannot be the name of a control: it has to begin with a letter, to hold letters, digits and underscores alone, {LongestName} at most, and to be no word of the language.");
        if (Beside(kind, holder).Any(c => c != own && string.Equals(c.Name, name, StringComparison.OrdinalIgnoreCase)))
            throw new InvalidOperationException($"The dialog has a control {name} already.");
        return name;
    }

    string FreeName(VbaControlKind kind)
    {
        var others = Beside(kind, this).Select(c => c.Name).ToHashSet(StringComparer.OrdinalIgnoreCase);
        for (var number = 1; ; number++)
        {
            var name = kind.ToString() + number.ToString(CultureInfo.InvariantCulture);
            if (!others.Contains(name))
                return name;
        }
    }

    /// <summary>Moves the control in the order of the Tab key, and the others with it.</summary>
    internal void MoveTab(int index)
    {
        if (Parent == null)
            throw new InvalidOperationException("Only a control in a dialog has a place in the order of the Tab key.");
        var order = Parent.controls.Where(c => c != this).OrderBy(c => (uint)c.TabIndex).ToList();
        if (index < 0)
            throw new InvalidOperationException("The places in the order of the Tab key count from 0.");
        order.Insert(Math.Min(index, order.Count), this);
        for (var i = 0; i < order.Count; i++)
            order[i].Site!["TabIndex"] = (long)i;
        if (Parent.Kind == VbaControlKind.MultiPage)
            Parent.Move(this, TabIndex);
    }

    /// <summary>How large it is, in hundredths of a millimeter.</summary>
    internal (int X, int Y) Extent
    {
        get => Holder?.Pair("DisplayedSize") ?? (Kind == VbaControlKind.Other ? default : Data.Pair("Size"));
        set
        {
            var before = Extent;
            if (value == before)
                return;
            if (Kind == VbaControlKind.Other)
                throw new InvalidOperationException("The size of a control of another library is in its own hands.");
            if (Holder != null)
                Holder["DisplayedSize"] = value;
            if (Kind == VbaControlKind.MultiPage)
            {
                foreach (var page in controls)
                    page.Extent = (Math.Max(0, page.Extent.X + value.X - before.X), Math.Max(0, page.Extent.Y + value.Y - before.Y));
            }
            if (!HoldsOthers(Kind) || Kind == VbaControlKind.MultiPage)
                Data["Size"] = value;
            (this as VbaForm)?.Resized(value);
        }
    }

    /// <summary>The widths of a list's columns as the property says them: "90 pt;;72 pt", nothing for one that takes its share. The file has the last column first (measured).</summary>
    internal string ColumnWidths
    {
        get => string.Join(';', Columns.AsEnumerable().Reverse().Select(c => c.Number("Width") is var width && width > int.MaxValue ? "" : FormProperties.Points((int)width).ToString(CultureInfo.InvariantCulture) + " pt"));
        set
        {
            var widths = new List<FormRecord>();
            foreach (var piece in value.Length == 0 ? [] : value.Split(';'))
                widths.Add(new FormRecord(FormLayouts.Column) { ["Width"] = (long)(uint)Width(piece.Trim()) });
            widths.Reverse();
            Columns = widths;
            static int Width(string text)
            {
                if (text.Length == 0)
                    return -1;
                var (unit, inch) = text switch
                {
                    _ when text.EndsWith("pt", StringComparison.OrdinalIgnoreCase) => (2, 72.0),
                    _ when text.EndsWith("in", StringComparison.OrdinalIgnoreCase) => (2, 1.0),
                    _ when text.EndsWith("cm", StringComparison.OrdinalIgnoreCase) => (2, 2.54),
                    _ => (0, 72.0),
                };
                if (!double.TryParse(text.AsSpan(0, text.Length - unit).Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out var number) || !double.IsFinite(number) || number is < 0 and not -1 or > 1E6)
                    throw new InvalidOperationException($"'{text}' is no width of a column.");
                return number < 0 ? -1 : (int)Math.Round(number / inch * 2540);
            }
        }
    }

    // ---------------------------------------------------------------- what a new control is

    /// <summary>What the designer grants a new control beside the file's defaults: the bits of text boxes and combo boxes with the one that lets write into them.</summary>
    const long Editable = 0x2C80481B;

    /// <summary>Points as the file has them.</summary>
    static (int X, int Y) Points(double width, double height) => (FormProperties.Length(width), FormProperties.Length(height));

    /// <summary>
    /// Makes the control what the designer makes of a new one. The structure is that of files Excel's designer wrote; sizes, colors and choices are those of
    /// controls a program added in Excel (<c>Controls.Add("Forms.TextBox.1")</c>), which was asked for all their properties. Two differ: the caption, which such a
    /// control does not have, and the size of a toggle button, there 36 by 40 points, which here is that of a button.
    /// </summary>
    void Begin(string name)
    {
        var captioned = false;
        switch (Kind)
        {
            case VbaControlKind.Label:
                (Data["Size"], captioned) = (Points(72, 18), true);
                Site!["BitFlags"] = 0x32L;
                break;
            case VbaControlKind.CommandButton:
                (Data["Size"], captioned) = (Points(72, 24), true);
                Look!["ParagraphAlign"] = 3L;
                break;
            case VbaControlKind.TextBox:
                (Data["Size"], Data["VariousPropertyBits"]) = (Points(72, 18), Editable);
                break;
            case VbaControlKind.RefEdit:
                (Data["Size"], Data["VariousPropertyBits"], Data["ShowDropButtonWhen"], Data["DropButtonStyle"]) = (Points(72, 18), Editable & ~(1L << 27), 2L, 3L);
                ClassId = RangeClass;
                break;
            case VbaControlKind.ComboBox:
                (Data["Size"], Data["VariousPropertyBits"], Data["DisplayStyle"], Data["MatchEntry"], Data["ShowDropButtonWhen"]) = (Points(72, 18), Editable, 3L, 1L, 2L);
                break;
            case VbaControlKind.ListBox:
                (Data["Size"], Data["ScrollBars"], Data["DisplayStyle"], Data["MatchEntry"]) = (Points(72, 72), 3L, 2L, 0L);
                break;
            case VbaControlKind.CheckBox or VbaControlKind.OptionButton or VbaControlKind.ToggleButton:
                (Data["Size"], captioned) = (Kind == VbaControlKind.ToggleButton ? Points(72, 24) : Points(108, 18), true);
                (Data["BackColor"], Data["ForeColor"], Data["Value"]) = (0x8000000FL, 0x80000012L, "0");
                Data["DisplayStyle"] = Kind switch { VbaControlKind.CheckBox => 4L, VbaControlKind.OptionButton => 5L, _ => 6L };
                if (Kind == VbaControlKind.ToggleButton)
                    Look!["ParagraphAlign"] = 3L;
                break;
            case VbaControlKind.ScrollBar:
                Data["Size"] = Points(12.75, 63.75);
                break;
            case VbaControlKind.SpinButton:
                Data["Size"] = Points(12.75, 25.5);
                break;
            case VbaControlKind.Image:
                Data["Size"] = Points(72, 72);
                break;
            case VbaControlKind.TabStrip:
                Data["Size"] = Points(144, 108);
                BeginTabs();
                NewTab(null);
                NewTab(null);
                break;
            case VbaControlKind.Frame:
                BeginHolder(216, 144);
                (Holder!["SpecialEffect"], captioned) = (3L, true);
                Holder.SetFont("Font", VbaControlFont.Standard, Encoding);
                Designed(0x17FF3);
                break;
            case VbaControlKind.MultiPage:
                BeginHolder(144, 108);
                Data["Size"] = Holder!.Pair("DisplayedSize");
                BeginTabs();
                Designed(0x8FFC);
                PagesRecord = new FormRecord(FormLayouts.MultiPage);
                FirstPage = new FormRecord(FormLayouts.Page);
                StripSite = new FormRecord(FormLayouts.Site) { ["ID"] = Site!.Number("ID") + 1, ["TabIndex"] = 2L, ["ClsidCacheIndex"] = (long)IndexOf(VbaControlKind.TabStrip) };
                PagesRecord["ID"] = StripSite["ID"];
                Holder["NextAvailableID"] = StripSite["ID"];
                Add(VbaControlKind.Page);
                Add(VbaControlKind.Page);
                break;
            case VbaControlKind.Page:
                BeginHolder(0, 0);
                break;
        }
        if (captioned)
            Data["Caption"] = name;
        if (IsMorph(Kind) || Kind == VbaControlKind.RefEdit)
            Data["Reserved"] = true;
        if (Look != null)
            VbaControlFont.Standard.Put(Look);
    }

    void BeginTabs()
    {
        Data["ListIndex"] = 0L;
        Data["NewVersion"] = true;
        Data["TabData"] = 0L;
    }

    internal void BeginHolder(double width, double height)
    {
        Holder!["DisplayedSize"] = Points(width, height);
        Holder["LogicalSize"] = (0, 0);
        Holder["DrawBuffer"] = 32000L;
        // It lists no classes of its own until a control needs one.
        if (Kind != VbaControlKind.Form)
        {
            Holder.Set("BooleanProperties", NoClasses, true);
            Site!["BitFlags"] = 0x40023L;
        }
    }

    /// <summary>Says that the designer's settings follow, those it writes for a frame or a multipage.</summary>
    void Designed(long bits)
    {
        Holder!.Set("BooleanProperties", HasDesign, true);
        Design = new FormRecord(FormLayouts.Design) { ["BitFlags"] = bits, ["ClickControlMode"] = 255L, ["DblClickControlMode"] = 1L };
    }

    /// <summary>Gives a new page of the multipage its tab and its place below the tabs.</summary>
    void BeginPage(VbaControl page)
    {
        // What is left beside a frame of a millimeter and below the row of tabs, measured in files with tabs in the font of new controls.
        const int Border = 53, Row = 529;
        var beside = controls.Find(c => c != page);
        page.Tab = NewTab(page.Name);
        page.Transition = new FormRecord(FormLayouts.Page);
        page.Site!["Position"] = beside?.Site!.Pair("Position") ?? (Border, Row);
        page.Extent = beside?.Extent ?? (Math.Max(0, Extent.X - 2 * Border), Math.Max(0, Extent.Y - Row - Border));
        ShowFront();
    }

    /// <summary>The page of the tab in front is the one marked as shown.</summary>
    internal void ShowFront()
    {
        if (Kind != VbaControlKind.MultiPage)
            return;
        for (var i = 0; i < controls.Count; i++)
            controls[i].Site!.Set("BitFlags", 1, i == (int)(uint)Data.Number("ListIndex"));
    }
}
