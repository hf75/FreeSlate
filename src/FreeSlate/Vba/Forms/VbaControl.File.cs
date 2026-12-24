using System.Globalization;
using System.Numerics;
using System.Text;
using FreeSlate.Opc;
using FreeSlate.Vba.Forms;
using FreeSlate.Vba.Storage;

namespace FreeSlate.Vba;

// Controls as the storage of a dialog keeps them ([MS-OFORMS] 2.1.2): what holds others is a storage with the streams "f" (itself and the places
// of its controls), "o" (the controls that hold none, one behind the other) and a storage for each that holds some; a multipage has a stream "x"
// about its pages, and keeps its tabs as a control of its own.
public partial class VbaControl
{
    /// <summary>How deep controls may stand in each other; more would be no dialog but damage. Excel was seen to load a dialog with frames 39 deep.</summary>
    const int Deepest = 40;

    const string Objects = "o", Form0 = "f", Pages = "x", ClassName = "\u0001CompObj";

    /// <summary>The bit of a site that says that the control stands in the stream of all, not in a storage of its own.</summary>
    const int Streamed = 4;

    /// <summary>The bits of a form that say that the designer's settings follow it, and that it lists no classes.</summary>
    const int HasDesign = 14, NoClasses = 15;

    /// <summary>The class of Excel's field for ranges.</summary>
    static readonly Guid RangeClass = new("00024512-0000-0000-C000-000000000046");

    /// <summary>What the dialog or the control that holds this one keeps of it: its name, its place; null for the dialog itself.</summary>
    internal FormRecord? Site;

    /// <summary>The control itself; for a multipage its tabs.</summary>
    internal FormRecord Data;

    /// <summary>How it writes its text; null where it has none, or a font of a form's.</summary>
    internal FormRecord? Look;

    /// <summary>What a control that holds others is as a form; the same as <see cref="Data"/> but for a multipage.</summary>
    internal FormRecord? Holder;

    /// <summary>The widths of a list's columns.</summary>
    internal List<FormRecord> Columns = [];

    /// <summary>The tabs of a tab strip or a multipage.</summary>
    internal List<VbaTab> TabList = [];

    /// <summary>For a multipage the site of its tabs, what the stream "x" says about it, and what stands there before the pages.</summary>
    internal FormRecord? StripSite, PagesRecord, FirstPage;

    /// <summary>For a page how it comes into view.</summary>
    internal FormRecord? Transition;

    /// <summary>For a holder of others the grid of the designer.</summary>
    internal FormRecord? Design;

    /// <summary>The classes of controls that are none of Microsoft Forms' own, as the file has them, for the controls in this one.</summary>
    internal List<byte[]> Classes = [];

    /// <summary>What the file has behind the structures of the control; all of it for one of a class nobody knows.</summary>
    internal byte[]? Raw;

    /// <summary>The storage of a holder, for what it has beside the streams known here, or that of a control nobody knows.</summary>
    CompoundStorage? storage;

    /// <summary>What a form has before the places of its controls, bytes among it that say nothing, for as many controls as it had; and what follows them.</summary>
    byte[] depths = [], tail = [];

    int depthsOf = -1;

    /// <summary>For a multipage how many pages the file has before the tabs, and for a page which one it is there: they are listed as they were made.</summary>
    int stripAt, fileOrder = int.MaxValue;

    VbaTab? tab;

    /// <summary>The tab of a page.</summary>
    internal VbaTab Tab
    {
        get => tab ??= new VbaTab(this) { Caption = Site?.Text("Name") ?? "" };
        set => tab = value;
    }

    /// <summary>The code page in which some of the texts are.</summary>
    internal Encoding Encoding => Form?.Module?.Project.Encoding ?? Encoding.Latin1;

    internal static FormLayout LayoutOf(VbaControlKind kind) => kind switch
    {
        VbaControlKind.Form or VbaControlKind.Frame or VbaControlKind.Page => FormLayouts.Form,
        VbaControlKind.Label => FormLayouts.Label,
        VbaControlKind.CommandButton => FormLayouts.CommandButton,
        VbaControlKind.Image => FormLayouts.Image,
        VbaControlKind.ScrollBar => FormLayouts.ScrollBar,
        VbaControlKind.SpinButton => FormLayouts.SpinButton,
        VbaControlKind.TabStrip or VbaControlKind.MultiPage => FormLayouts.TabStrip,
        _ => FormLayouts.Morph,
    };

    /// <summary>The kinds that are one structure: the text box and its relatives.</summary>
    static bool IsMorph(VbaControlKind kind) => kind is VbaControlKind.TextBox or VbaControlKind.ListBox or VbaControlKind.ComboBox or VbaControlKind.CheckBox or VbaControlKind.OptionButton
        or VbaControlKind.ToggleButton or VbaControlKind.RefEdit;

    internal static bool HoldsOthers(VbaControlKind kind) => kind is VbaControlKind.Form or VbaControlKind.Frame or VbaControlKind.Page or VbaControlKind.MultiPage;

    static bool HasLook(VbaControlKind kind) => IsMorph(kind) || kind is VbaControlKind.Label or VbaControlKind.CommandButton or VbaControlKind.TabStrip or VbaControlKind.MultiPage;

    static VbaControlKind KindOf(long index) => index switch
    {
        7 => VbaControlKind.Page,
        12 => VbaControlKind.Image,
        14 => VbaControlKind.Frame,
        16 => VbaControlKind.SpinButton,
        17 => VbaControlKind.CommandButton,
        18 => VbaControlKind.TabStrip,
        21 => VbaControlKind.Label,
        23 => VbaControlKind.TextBox,
        24 => VbaControlKind.ListBox,
        25 => VbaControlKind.ComboBox,
        26 => VbaControlKind.CheckBox,
        27 => VbaControlKind.OptionButton,
        28 => VbaControlKind.ToggleButton,
        47 => VbaControlKind.ScrollBar,
        57 => VbaControlKind.MultiPage,
        _ => VbaControlKind.Other,
    };

    static int IndexOf(VbaControlKind kind) => kind switch
    {
        VbaControlKind.Page => 7,
        VbaControlKind.Image => 12,
        VbaControlKind.Frame => 14,
        VbaControlKind.SpinButton => 16,
        VbaControlKind.CommandButton => 17,
        VbaControlKind.TabStrip => 18,
        VbaControlKind.Label => 21,
        VbaControlKind.TextBox => 23,
        VbaControlKind.ListBox => 24,
        VbaControlKind.ComboBox => 25,
        VbaControlKind.CheckBox => 26,
        VbaControlKind.OptionButton => 27,
        VbaControlKind.ToggleButton => 28,
        VbaControlKind.ScrollBar => 47,
        VbaControlKind.MultiPage => 57,
        _ => 0x7FFF,
    };

    /// <summary>The kind a control of the text box's relatives says it is of.</summary>
    static VbaControlKind Styled(FormRecord data) => data.Number("DisplayStyle") switch
    {
        2 => VbaControlKind.ListBox,
        3 or 7 => VbaControlKind.ComboBox,
        4 => VbaControlKind.CheckBox,
        5 => VbaControlKind.OptionButton,
        6 => VbaControlKind.ToggleButton,
        _ => VbaControlKind.TextBox,
    };

    /// <summary>Reads a dialog, a frame or a page with all that is in it.</summary>
    internal void ReadHolder(CompoundStorage from, int depth)
    {
        if (depth > Deepest)
            throw new InvalidDataException("The controls of a dialog stand deeper in each other than they can.");
        storage = from;
        var input = new VbaBytes(from.Stream(Form0) ?? throw new InvalidDataException("A dialog has a holder of controls without its form."));
        Holder = FormRecord.Read(FormLayouts.Form, input);
        if (Kind != VbaControlKind.MultiPage)
            Data = Holder;
        if (!Holder.Bit("BooleanProperties", NoClasses))
        {
            for (var left = input.Word(); left > 0; left--)
            {
                var at = input.At;
                input.Next(2);
                input.Next(input.Word());
                Classes.Add(input.From(at));
            }
        }
        var (count, _) = (input.Long(), input.Long());
        if (count > input.Left / 8)
            throw new InvalidDataException("A dialog says it has more controls than fit its form.");
        var start = input.At;
        for (var told = 0u; told < count;)
        {
            var kind = input.Next(2)[1];
            told += kind < 0x80 ? 1u : kind & 0x7Fu;
            if (kind >= 0x80)
                input.Next(1);
        }
        while ((input.At - start) % 4 != 0)
            input.Next(1);
        (depths, depthsOf) = (input.From(start), (int)count);
        var sites = new List<FormRecord>();
        for (var i = 0; i < count; i++)
            sites.Add(FormRecord.Read(FormLayouts.Site, input));
        if (Holder.Bit("BooleanProperties", HasDesign))
            Design = FormRecord.Read(FormLayouts.Design, input);
        tail = input.Rest().ToArray();

        var objects = new VbaBytes(from.Stream(Objects) ?? []);
        foreach (var site in sites)
        {
            var index = site.Number("ClsidCacheIndex");
            if (site.Bit("BitFlags", Streamed))
            {
                var bytes = objects.Next((uint)site.Number("ObjectStreamSize")).ToArray();
                if (Kind == VbaControlKind.MultiPage && index == 18 && StripSite == null)
                {
                    (StripSite, stripAt) = (site, controls.Count);
                    ReadOwn(new VbaBytes(bytes));
                    continue;
                }
                var (kind, id) = KindOf(index, bytes);
                if (HoldsOthers(kind))
                    throw new InvalidDataException($"A dialog has a {kind} without a storage.");
                var control = new VbaControl(kind, this) { Site = site, ClassId = id };
                if (kind == VbaControlKind.Other)
                    control.Raw = bytes;
                else
                    control.ReadOwn(new VbaBytes(bytes));
                controls.Add(control);
            }
            else
            {
                var name = StorageOf(site.Number("ID"));
                var inner = from.Storage(name) ?? throw new InvalidDataException($"The storage {name} of a dialog is missing.");
                var (kind, id) = KindOf(index, null);
                if (!HoldsOthers(kind))
                    controls.Add(new VbaControl(VbaControlKind.Other, this) { Site = site, ClassId = id, storage = inner });
                else
                {
                    var control = new VbaControl(kind, this) { Site = site, fileOrder = controls.Count };
                    control.ReadHolder(inner, depth + 1);
                    controls.Add(control);
                }
            }
        }
        if (Kind != VbaControlKind.MultiPage)
            return;
        if (StripSite == null || controls.Exists(c => c.Kind != VbaControlKind.Page))
            throw new InvalidDataException("A multipage of a dialog has no tabs, or something else than pages.");
        ReadPages(from.Stream(Pages) ?? throw new InvalidDataException("A multipage of a dialog says nothing about its pages."));
    }

    /// <summary>What the number of a site's class means; from 0x8000 on it is one of the classes the form lists.</summary>
    (VbaControlKind Kind, Guid Class) KindOf(long index, byte[]? bytes)
    {
        if (index == 15 && bytes != null)
            return (Styled(FormRecord.Read(FormLayouts.Morph, new VbaBytes(bytes))), Guid.Empty);
        if (index < 0x8000 || index - 0x8000 >= Classes.Count)
            return (KindOf(index), Guid.Empty);
        // The identifiers stand at the end: the class first, then those of its events and its interface where there are any.
        var entry = Classes[(int)index - 0x8000];
        var mask = entry.Length >= 8 ? BitConverter.ToUInt32(entry, 4) : 0;
        var at = entry.Length - 16 * BitOperations.PopCount(mask & 0b1011);
        var id = (mask & 1) != 0 && at >= 8 ? new Guid(entry.AsSpan(at, 16)) : Guid.Empty;
        return (id == RangeClass ? VbaControlKind.RefEdit : VbaControlKind.Other, id);
    }

    static string StorageOf(long id) => "i" + id.ToString("00", CultureInfo.InvariantCulture);

    /// <summary>Reads a control that holds no others.</summary>
    internal void ReadOwn(VbaBytes input)
    {
        Data = FormRecord.Read(LayoutOf(Kind), input);
        if (HasLook(Kind))
            Look = FormRecord.Read(FormLayouts.TextLook, input);
        if (IsMorph(Kind))
        {
            for (var left = Data.Number("ColumnInfoCount"); left > 0; left--)
                Columns.Add(FormRecord.Read(FormLayouts.Column, input));
        }
        if (Kind is VbaControlKind.TabStrip or VbaControlKind.MultiPage)
        {
            var flags = new List<uint>();
            for (var left = Data.Number("TabData"); left > 0; left--)
                flags.Add(input.Long());
            MakeTabs(flags);
        }
        Raw = input.Left > 0 ? input.Rest().ToArray() : null;
    }

    /// <summary>Makes the tabs of the lists of their texts, and of the numbers that say which of them are shown and which can be used.</summary>
    void MakeTabs(List<uint> flags)
    {
        var (captions, tips, names, tags, keys) = (Data["Items"] as string[] ?? [], Data["TipStrings"] as string[] ?? [], Data["Names"] as string[] ?? [], Data["Tags"] as string[] ?? [], Data["Accelerators"] as string[] ?? []);
        for (var i = 0; i < captions.Length; i++)
            TabList.Add(new VbaTab(this) { Caption = captions[i], ControlTipText = At(tips, i), Name = At(names, i), Tag = At(tags, i), Accelerator = At(keys, i) });
        for (var i = 0; i < Math.Min(flags.Count, TabList.Count); i++)
            (TabList[i].Visible, TabList[i].Enabled) = ((flags[i] & 1) != 0, (flags[i] & 2) != 0);
        static string At(string[] texts, int at) => at < texts.Length ? texts[at] : "";
    }

    /// <summary>Reads what a multipage keeps of its pages, and puts them into the order of its tabs.</summary>
    void ReadPages(byte[] stream)
    {
        var input = new VbaBytes(stream);
        FirstPage = FormRecord.Read(FormLayouts.Page, input);
        var transitions = controls.Select(_ => FormRecord.Read(FormLayouts.Page, input)).ToList();
        PagesRecord = FormRecord.Read(FormLayouts.MultiPage, input);
        var ordered = new List<VbaControl>();
        foreach (var transition in transitions)
        {
            var id = input.Left >= 4 ? input.Long() : 0;
            var page = controls.Find(c => c.Site!.Number("ID") == id && !ordered.Contains(c)) ?? controls.Find(c => !ordered.Contains(c))!;
            page.Transition = transition;
            if (ordered.Count < TabList.Count)
                page.Tab = TabList[ordered.Count];
            ordered.Add(page);
        }
        controls.Clear();
        controls.AddRange(ordered);
    }

    // ---------------------------------------------------------------- writing

    /// <summary>The control as bytes, for the stream of its holder or a file of its own.</summary>
    internal byte[] WriteOwn()
    {
        if (Kind == VbaControlKind.Other)
            return Raw ?? [];
        var output = new VbaRecords();
        // Tabs that came with the file are left as they stand there while nobody changed them.
        if (Kind is VbaControlKind.TabStrip or VbaControlKind.MultiPage)
            PutTabs();
        if (IsMorph(Kind))
            Data["ColumnInfoCount"] = (long)Columns.Count;
        output.Bytes(Data.ToArray());
        if (Look != null)
            output.Bytes(Look.ToArray());
        foreach (var column in Columns)
            output.Bytes(column.ToArray());
        if (Kind is VbaControlKind.TabStrip or VbaControlKind.MultiPage)
        {
            foreach (var tab in TabList.Take((int)Data.Number("TabData")))
                output.Long((tab.Visible ? 1u : 0) | (tab.Enabled ? 2u : 0));
        }
        if (Raw != null)
            output.Bytes(Raw);
        return output.ToArray();
    }

    /// <summary>What the file has of the tabs: a list of each of their texts, those no tab has left out unless the file had them.</summary>
    void PutTabs()
    {
        Put("Items", t => t.Caption, always: true);
        Put("TipStrings", t => t.ControlTipText);
        Put("Names", t => t.Name);
        Put("Tags", t => t.Tag);
        Put("Accelerators", t => t.Accelerator);
        if (Data["TabData"] != null || TabList.Exists(t => !t.Visible || !t.Enabled))
            Data["TabData"] = (long)TabList.Count;
        Data["TabsAllocated"] = Math.Max(Data.Number("TabsAllocated"), TabList.Count);

        void Put(string name, Func<VbaTab, string> text, bool always = false)
        {
            if (TabList.Count > 0 && (always || Data[name] != null || TabList.Exists(t => text(t).Length > 0)))
                Data[name] = TabList.Select(text).ToArray();
            else
                Data[name] = null;
        }
    }

    /// <summary>The storage of a dialog, a frame, a page or a multipage.</summary>
    internal CompoundStorage WriteHolder(string name)
    {
        var output = storage?.As(name) ?? Empty(name);
        foreach (var inner in output.Storages.Select(s => s.Name).ToList())
            output.Remove(inner);
        var (sites, objects) = (new VbaRecords(), new VbaRecords());
        // The pages of a multipage are listed in the order they were made, not in that of the tabs, and the tabs among them.
        var listed = Kind == VbaControlKind.MultiPage ? [.. controls.OrderBy(c => c.fileOrder)] : controls;
        for (var i = 0; i <= listed.Count; i++)
        {
            if (Kind == VbaControlKind.MultiPage && i == Math.Min(stripAt, listed.Count))
                Put(StripSite!, WriteOwn());
            if (i == listed.Count)
                break;
            var control = listed[i];
            if (HoldsOthers(control.Kind))
                output.Add(control.WriteHolder(StorageOf(control.Site!.Number("ID"))));
            else if (control.storage is { } kept)
                output.Add(kept.As(StorageOf(control.Site!.Number("ID"))));
            else
            {
                Put(control.Site!, control.WriteOwn());
                continue;
            }
            sites.Bytes(control.Site.ToArray());
        }
        void Put(FormRecord site, byte[] bytes)
        {
            site["ObjectStreamSize"] = (long)bytes.Length;
            objects.Bytes(bytes);
            sites.Bytes(site.ToArray());
        }

        var form = new VbaRecords();
        form.Bytes(Holder!.ToArray());
        if (!Holder.Bit("BooleanProperties", NoClasses))
        {
            form.Word(Classes.Count);
            foreach (var entry in Classes)
                form.Bytes(entry);
        }
        var count = controls.Count + (Kind == VbaControlKind.MultiPage ? 1 : 0);
        if (count != depthsOf)
        {
            // How deep each stands, always 0, and that it is a control: once for as many as follow each other.
            var kinds = new VbaRecords();
            for (var left = count; left > 0;)
            {
                var some = Math.Min(left, 127);
                kinds.Bytes(some > 1 ? [0, (byte)(0x80 | some), 1] : [0, 1]);
                left -= some;
            }
            kinds.Align(4);
            (depths, depthsOf) = (kinds.ToArray(), count);
        }
        var all = sites.ToArray();
        form.Long((uint)count);
        form.Long((uint)(depths.Length + all.Length));
        form.Bytes(depths);
        form.Bytes(all);
        if (Design != null)
            form.Bytes(Design.ToArray());
        form.Bytes(tail);
        output.Set(Form0, form.ToArray());
        output.Set(Objects, objects.ToArray());
        if (Kind == VbaControlKind.MultiPage)
        {
            var pages = new VbaRecords();
            pages.Bytes((FirstPage ??= new FormRecord(FormLayouts.Page)).ToArray());
            foreach (var page in controls)
                pages.Bytes((page.Transition ??= new FormRecord(FormLayouts.Page)).ToArray());
            PagesRecord!["PageCount"] = (long)controls.Count;
            pages.Bytes(PagesRecord.ToArray());
            foreach (var page in controls)
                pages.Long((uint)page.Site!.Number("ID"));
            output.Set(Pages, pages.ToArray());
        }
        return output;
    }

    /// <summary>The storage of a new holder: its class, and the stream in which every embedded object says what it is ([MS-OLEDS] 2.3.8).</summary>
    CompoundStorage Empty(string name)
    {
        var (id, kind, program) = Kind switch
        {
            VbaControlKind.Frame => (new Guid("6E182020-F460-11CE-9BCD-00AA00608E01"), "Microsoft Forms 2.0 Frame", "Forms.Frame.1"),
            VbaControlKind.MultiPage => (new Guid("46E31370-3F7A-11CE-BED6-00AA00611080"), "Microsoft Forms 2.0 Form", "Forms.MultiPage.1"),
            VbaControlKind.Page => (new Guid("C62A69F0-16DC-11CE-9E98-00AA00574A4F"), "Microsoft Forms 2.0 Form", "Forms.Form.1"),
            _ => (Guid.Empty, "Microsoft Forms 2.0 Form", ""),
        };
        var said = new VbaRecords();
        said.Bytes([0x01, 0x00, 0xFE, 0xFF, 0x03, 0x0A, 0x00, 0x00, 0xFF, 0xFF, 0xFF, 0xFF]);
        said.Bytes(id.ToByteArray());
        said.Counted(Encoding.Latin1.GetBytes(kind + "\0"));
        said.Counted(Encoding.Latin1.GetBytes("Embedded Object\0"));
        said.Counted(program.Length > 0 ? Encoding.Latin1.GetBytes(program + "\0") : []);
        said.Long(0x71B239F4);
        said.Bytes(new byte[12]);
        var made = new CompoundStorage(name) { ClassId = id };
        made.Set(ClassName, said.ToArray());
        return made;
    }
}
