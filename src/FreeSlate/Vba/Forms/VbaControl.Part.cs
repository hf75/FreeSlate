using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Vba.Forms;
using FreeSlate.Vba.Storage;

namespace FreeSlate.Vba;

// Controls outside of dialogs: on a sheet, a page of a document, a slide. Each has a part of its own (xl/activeX/activeX1.xml), which names its class and has its
// properties as texts ("persistPropertyBag"), or names a second part with what the stream of a dialog has of a control ([MS-OFORMS] 2.1.1): behind the
// class ("persistStream", "persistStreamInit"), or as the stream "contents" of a storage ("persistStorage"). Excel is not asked whether it reads what is written here:
// it shows such controls only where the user allowed them.
public partial class VbaControl
{
    static readonly XNamespace Ax = "http://schemas.microsoft.com/office/2006/activeX", Links = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    const string Contents = "contents";

    /// <summary>The classes the controls of Microsoft Forms are registered as.</summary>
    internal static readonly (VbaControlKind Kind, Guid Id)[] FormsClasses =
    [
        (VbaControlKind.TextBox, new("8BD21D10-EC42-11CE-9E0D-00AA006002F3")), (VbaControlKind.ListBox, new("8BD21D20-EC42-11CE-9E0D-00AA006002F3")),
        (VbaControlKind.ComboBox, new("8BD21D30-EC42-11CE-9E0D-00AA006002F3")), (VbaControlKind.CheckBox, new("8BD21D40-EC42-11CE-9E0D-00AA006002F3")),
        (VbaControlKind.OptionButton, new("8BD21D50-EC42-11CE-9E0D-00AA006002F3")), (VbaControlKind.ToggleButton, new("8BD21D60-EC42-11CE-9E0D-00AA006002F3")),
        (VbaControlKind.CommandButton, new("D7053240-CE69-11CD-A777-00DD01143C57")), (VbaControlKind.Image, new("4C599241-6926-101B-9992-00000B65C6F9")),
        (VbaControlKind.Label, new("978C9E23-D4B0-11CE-BF2D-00AA003F40D0")), (VbaControlKind.ScrollBar, new("DFD181E0-5E2F-11CE-A449-00AA004A803D")),
        (VbaControlKind.SpinButton, new("79176FB0-B7F2-11CE-97EF-00AA006D2776")), (VbaControlKind.TabStrip, new("EAE50EB0-4A62-11CE-BED6-00AA00611080")),
        (VbaControlKind.MultiPage, new("46E31370-3F7A-11CE-BED6-00AA00611080")), (VbaControlKind.Frame, new("6E182020-F460-11CE-9BCD-00AA00608E01")),
    ];

    /// <summary>Whether it stands outside of a dialog. What a dialog keeps of its controls (their names and places, Tag, ControlTipText, Visible) is there the matter of the sheet, and it has no such properties.</summary>
    internal bool IsAlone { get; private init; }

    /// <summary>A new control outside of dialogs, as the designer of dialogs makes one, that shows its name where it has a caption.</summary>
    internal static VbaControl NewPart(VbaControlKind kind, string name)
    {
        var control = new VbaControl(kind, null) { ClassId = Array.Find(FormsClasses, c => c.Kind == kind).Id, IsAlone = true, Site = new FormRecord(FormLayouts.Site) };
        control.Begin(name);
        return control;
    }

    // ---------------------------------------------------------------- reading

    /// <summary>Reads the control of a part of a package.</summary>
    /// <exception cref="InvalidDataException">It is damaged.</exception>
    internal static VbaControl FromPart(OpcPackage package, string part) => FromPart(package.ReadXml(part).Root!, id => LinkedPart(package, part, id));

    /// <summary>The bytes of the part a relationship of another part leads to; null where there is none.</summary>
    internal static byte[]? LinkedPart(OpcPackage package, string part, string id) =>
        package.Relationship(part, id) is { External: false } link && package.Exists(link.Target) ? package.ReadBytes(link.Target) : null;

    /// <summary>Reads a control from the root of its part.</summary>
    /// <param name="root">The element that names its class.</param>
    /// <param name="linked">The bytes of a part by the number of the relationship that leads to it; null where there is none.</param>
    /// <returns>The control; one of <see cref="VbaControlKind.Other"/> where its class is none of Microsoft Forms.</returns>
    /// <exception cref="InvalidDataException">It is damaged.</exception>
    internal static VbaControl FromPart(XElement root, Func<string, byte[]?> linked)
    {
        if (root.Name != Ax + "ocx" || !Guid.TryParse(Told(root, "classid"), out var id))
            throw new InvalidDataException("The part of a control does not say what the control is.");
        var known = Array.FindIndex(FormsClasses, c => c.Id == id);
        var control = new VbaControl(known < 0 ? VbaControlKind.Other : FormsClasses[known].Kind, null) { ClassId = id, IsAlone = true, Site = new FormRecord(FormLayouts.Site) };
        var how = Told(root, "persistence");
        if (how == "persistPropertyBag")
        {
            if (known >= 0)
                control.ReadBag(root, linked);
            return control;
        }
        var bytes = (string?)root.Attribute(Links + "id") is { } link ? linked(link) : null;
        if (known < 0)
            control.Raw = bytes;
        else if (bytes == null)
            throw new InvalidDataException("The part with the properties of a control is missing.");
        else if (how == "persistStorage")
        {
            control.storage = CompoundStorage.Read(bytes);
            if (HoldsOthers(control.Kind))
                control.ReadHolder(control.storage, 1);
            else
                control.ReadOwn(new VbaBytes(control.storage.Stream(Contents) ?? throw new InvalidDataException("The storage of a control has none of its properties.")));
        }
        else if (HoldsOthers(control.Kind) || bytes.Length < 16 || new Guid(bytes.AsSpan(0, 16)) != id)
            throw new InvalidDataException("The properties of a control are those of another one.");
        else
            control.ReadOwn(new VbaBytes(bytes, 16));
        return control;
    }

    /// <summary>An attribute; the namespace is that of the element, or none.</summary>
    static string? Told(XElement element, string name) => (string?)element.Attribute(Ax + name) ?? (string?)element.Attribute(name);

    // ---------------------------------------------------------------- writing

    /// <summary>
    /// Puts the control back into the part it came from, in the way it was kept there. What is as it was is left as it stands.
    /// </summary>
    /// <param name="root">The element <see cref="FromPart(XElement, Func{string, byte[]})"/> read it from.</param>
    /// <param name="linked">The bytes of a part by the number of the relationship that leads to it.</param>
    /// <param name="add">Adds a part with a picture and a relationship to it, whose number it gives.</param>
    /// <returns>The bytes of the second part; null where the root has all of it.</returns>
    internal byte[]? ToPart(XElement root, Func<string, byte[]?> linked, Func<byte[], string> add)
    {
        if (Kind == VbaControlKind.Other)
            return Raw;
        switch (Told(root, "persistence"))
        {
            case "persistPropertyBag":
                WriteBag(root, linked, add);
                return null;
            case "persistStorage":
                var written = HoldsOthers(Kind) ? WriteHolder(storage!.Name) : storage!.As(storage.Name);
                if (!HoldsOthers(Kind))
                    written.Set(Contents, WriteOwn());
                return written.Same(storage) && (string?)root.Attribute(Links + "id") is { } link ? linked(link) : written.ToArray();
            default:
                return ToStream();
        }
    }

    /// <summary>The control as a file has one that stands alone and holds no others: its class, and the stream of its properties.</summary>
    internal byte[] ToStream() => [.. ClassId.ToByteArray(), .. WriteOwn()];

    // ---------------------------------------------------------------- properties as texts

    /// <summary>What such a list calls the values that the structures of a stream call otherwise ([MS-OFORMS] 2.5 and the example in 3.6).</summary>
    static readonly (string Field, string Name)[] Bagged = [("ColumnInfoCount", "cColumnInfo"), ("Accelerators", "Accelerator"), ("Style", "TabStyle")];

    const string TabStates = "TabState", Widths = "Width";

    /// <summary>What a list leaves out: the structures have it, and nobody knows for what.</summary>
    const string Unsaid = "Reserved";

    static string NameOf(Forms.FormField field) => Array.Find(Bagged, b => b.Field == field.Name).Name ?? field.Name;

    /// <summary>Whether a structure has the value to say no: what it says of a control without it is yes.</summary>
    static bool Denies(string field) => field is "TakeFocusOnClick" or "Tooltips";

    /// <summary>Whether a number is that of a sign.</summary>
    static bool IsSign(string field) => field is "Accelerator" or "PasswordChar";

    static XElement? Entry(XElement root, string name) => root.Elements(Ax + "ocxPr").FirstOrDefault(p => string.Equals(Told(p, "name"), name, StringComparison.OrdinalIgnoreCase));

    void ReadBag(XElement root, Func<string, byte[]?> linked)
    {
        foreach (var record in Look == null ? [Data] : new[] { Data, Look })
        {
            foreach (var field in record.Layout.Fields)
                Take(record, field, Entry(root, NameOf(field)), linked);
        }
        if (IsMorph(Kind))
        {
            // What the list leaves out: as a stream without it Excel refuses the whole .xls file the control stands in (measured).
            Data[Unsaid] = true;
            foreach (var width in List(Entry(root, Widths)).Take((int)Data.Number("ColumnInfoCount")))
                Columns.Add(new FormRecord(FormLayouts.Column) { ["Width"] = Number(width) });
        }
        if (Kind == VbaControlKind.TabStrip)
            MakeTabs([.. List(Entry(root, TabStates)).Select(s => (uint)(Number(s) ?? 3))]);
    }

    /// <summary>Gives a structure the value an entry has as text; none where there is no entry, or none that says anything.</summary>
    static void Take(FormRecord record, Forms.FormField field, XElement? entry, Func<string, byte[]?> linked)
    {
        var text = entry == null ? null : Told(entry, "value");
        switch (field.Type)
        {
            case FormType.Thing:
                record.SetPicture(field.Name, (string?)entry?.Element(Ax + "picture")?.Attribute(Links + "id") is { } link ? linked(link) : null);
                break;
            case FormType.Flag:
                record[field.Name] = text != null && text.Trim() != "0" != Denies(field.Name) ? true : null;
                break;
            case FormType.Texts:
                record[field.Name] = text == null ? null : List(entry).ToArray();
                break;
            case FormType.Text:
                record[field.Name] = text;
                break;
            case FormType.Pair:
                var both = List(entry).Select(Number).ToList();
                record[field.Name] = both is [{ } x, { } y] ? ((int)x, (int)y) : null;
                break;
            default:
                var number = text is { Length: 1 } && IsSign(field.Name) ? text[0] : text == null ? null : Number(text);
                record[field.Name] = field.Type switch { FormType.Byte => number & byte.MaxValue, FormType.Word => number & ushort.MaxValue, _ => number };
                break;
        }
    }

    /// <summary>The numbers are those without a sign of 32 bits.</summary>
    static long? Number(string text) =>
        long.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var number) && number is >= int.MinValue and <= uint.MaxValue ? (uint)number : null;

    /// <summary>The values of a list, each of which ends in a semicolon, the last one sometimes in none.</summary>
    static IEnumerable<string> List(XElement? entry)
    {
        var text = entry == null ? "" : Told(entry, "value") ?? "";
        return text.Length == 0 ? [] : (text[^1] == ';' ? text[..^1] : text).Split(';');
    }

    /// <summary>Puts into the list what differs from what it says, and leaves the rest of it as it is, also what is unknown here.</summary>
    void WriteBag(XElement root, Func<string, byte[]?> linked, Func<byte[], string> add)
    {
        if (Kind == VbaControlKind.TabStrip)
            PutTabs();
        if (IsMorph(Kind))
            Data["ColumnInfoCount"] = (long)Columns.Count;
        XElement? before = null;
        foreach (var record in Look == null ? [Data] : new[] { Data, Look })
        {
            foreach (var field in record.Layout.Fields)
            {
                if (field.Name == Unsaid)
                    continue;
                var entry = Entry(root, NameOf(field));
                var said = new FormRecord(record.Layout);
                Take(said, field, entry, linked);
                if (!FormRecord.Same(said[field.Name], record[field.Name]))
                    entry = Put(NameOf(field), entry, field.Type == FormType.Thing || record[field.Name] == null ? null : TextOf(record, field), field.Type == FormType.Thing ? record.Picture(field.Name) : null);
                before = entry ?? before;
            }
        }
        if (IsMorph(Kind))
            PutList(Widths, Columns.Select(c => c.Number("Width").ToString(CultureInfo.InvariantCulture)), List(Entry(root, Widths)).Take(Columns.Count), "");
        if (Kind == VbaControlKind.TabStrip)
            PutList(TabStates, TabList.Take((int)Data.Number("TabData")).Select(t => ((t.Visible ? 1 : 0) | (t.Enabled ? 2 : 0)).ToString(CultureInfo.InvariantCulture)), List(Entry(root, TabStates)), "3");

        void PutList(string name, IEnumerable<string> values, IEnumerable<string> there, string usual)
        {
            var (wanted, had) = (values.ToList(), there.ToList());
            if (!wanted.SequenceEqual(had) && (had.Count > 0 || wanted.Exists(v => v != usual)))
                Put(name, Entry(root, name), wanted.Count == 0 ? null : string.Join(';', wanted), null);
        }

        // An entry anew stands behind the one before it in the order of the structure.
        XElement? Put(string name, XElement? entry, string? text, byte[]? picture)
        {
            if (text == null && picture == null)
            {
                entry?.Remove();
                return null;
            }
            if (entry == null)
            {
                entry = new XElement(Ax + "ocxPr", new XAttribute(Ax + "name", name));
                if (before != null)
                    before.AddAfterSelf(entry);
                else
                    root.AddFirst(entry);
            }
            entry.RemoveNodes();
            if (picture != null)
                entry.Add(new XElement(Ax + "picture", new XAttribute(Links + "id", add(picture))));
            else
                entry.SetAttributeValue(entry.Attribute("value") is { } plain ? plain.Name : Ax + "value", text);
            return entry;
        }
    }

    static string TextOf(FormRecord record, Forms.FormField field) => record[field.Name] switch
    {
        true => Denies(field.Name) ? "0" : "-1",
        long number => number.ToString(CultureInfo.InvariantCulture),
        (int x, int y) => string.Create(CultureInfo.InvariantCulture, $"{(uint)x};{(uint)y}"),
        string[] texts => string.Concat(texts.Select(t => t + ";")),
        var text => (string)text!,
    };
}
