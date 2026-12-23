using System.Xml.Linq;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    // Form controls and what else a sheet has in the older markup.
    sealed partial class SheetArt
    {
        /// <summary>What Excel takes an object for (ot of [MS-XLS] 2.5.143 FtCmo).</summary>
        const int Button = 0x07, Picture = 0x08, CheckBox = 0x0B, OptionButton = 0x0C, EditBox = 0x0D, Label = 0x0E, Dialog = 0x0F, Spinner = 0x10, ScrollBar = 0x11, ListBox = 0x12, GroupBox = 0x13, DropDown = 0x14;

        /// <summary>The form that holds a control: what it shows is not the format's to say.</summary>
        const int HostForm = 201, PictureForm = 75;

        /// <summary>An object of the older markup.</summary>
        /// <param name="Shape">Its shape.</param>
        /// <param name="Part">The part with the shape.</param>
        sealed record OldObject(VmlShape Shape, string Part)
        {
            /// <summary>What the sheet says of it: which part has its settings or its content.</summary>
            public XElement? Element { get; set; }

            public bool IsWritten { get; set; }
        }

        /// <summary>The objects the older markup draws, by the numbers of their shapes, in its order.</summary>
        readonly Dictionary<int, OldObject> olds = [];

        /// <summary>The group whose shapes are being written, by its own number; 0 outside of all.</summary>
        int around;

        /// <summary>The frames of the sheet, and its option buttons with the records that say which one comes next.</summary>
        readonly List<(int Group, Spot Place)> frames = [];
        readonly List<(int Group, Spot Place, int Object, byte[] Records)> options = [];

        /// <summary>Reads the controls and embedded objects of the sheet.</summary>
        /// <param name="old">The part with their shapes; null for a sheet without one.</param>
        /// <param name="lists">What the sheet says of them: its controls, its embedded objects.</param>
        public void Old(string? old, params XElement?[] lists)
        {
            if (old == null)
                return;
            foreach (var shape in OldShapes(old))
            {
                if (HereOf(shape) is > 0 and var here)
                    reserved.Add(here);
                if (shape.Group is { } group && HereOf(group) is > 0 and var around)
                    reserved.Add(around);
                if (shape.Kind is not (null or "Note") && NumberOf(shape.Name) is { } number)
                    olds.TryAdd(number, new OldObject(shape, old));
            }
            // An element stands twice, with what newer versions say of it first.
            foreach (var element in lists.SelectMany(l => l?.Descendants() ?? []).Where(e => e.Name.LocalName is "control" or "oleObject"))
            {
                if (Whole(element, "shapeId") is { } number && olds.TryGetValue(number, out var found))
                    found.Element ??= element;
            }
        }

        /// <summary>The number a shape of the older markup has on its sheet; 0 for one that has none.</summary>
        static int HereOf(VmlShape shape) => (NumberOf(shape.Name) ?? 0) % DrawingStore.Cluster;

        /// <summary>The number in the name of a shape of the older markup (_x0000_s1025).</summary>
        static int? NumberOf(string? name) => name?.LastIndexOf('s') is >= 0 and var at ? Index(name[(at + 1)..]) : null;

        /// <summary>
        /// The object a shape of the drawing stands for (a14:compatExt), which is in the drawing for its place and order; null
        /// for a shape of its own.
        /// </summary>
        OldObject? StandsFor(XElement element) =>
            olds.Count > 0 && Facts(element)?.Descendants().FirstOrDefault(e => e.Name.LocalName is "compatExt" or "cameraTool") is { } stands && NumberOf(Text(stands, "spid")) is { } number
                && olds.TryGetValue(number, out var old) && !old.IsWritten ? old : null;

        /// <summary>The objects no shape of the drawing stands for, as files of Excel 2007 have them, and what ties option buttons together.</summary>
        public void Controls()
        {
            foreach (var old in olds.Values)
            {
                if (old.IsWritten || Full)
                    continue;
                var outer = old.Shape;
                while (outer.Group is { } group)
                    outer = group;
                if (PlaceOf(outer) is not { } place)
                    continue;
                if (outer != old.Shape)
                    OldGroup(outer, place, 0);
                else
                    Object(old, place, null);
            }
            Rings();
        }

        /// <summary>A group of the older markup with its shapes.</summary>
        void OldGroup(VmlShape group, in Spot place, int depth)
        {
            static int Whole(double value) => (int)Math.Round(Math.Clamp(value, -1e9, 1e9), MidpointRounding.AwayFromZero);
            static Spot Inside(in (double Left, double Top, double Width, double Height) box) => Spot.Of(Whole(box.Left), Whole(box.Top), Whole(box.Left + box.Width), Whole(box.Top + box.Height));
            var id = NewShape(HereOf(group));
            var here = objects;
            var at = Open(SheetArt.Group);
            var properties = new ShapeProperties().Set(Rotation, 0);
            group.Set(properties, _ => 0);
            properties.Text(Name, NameOf(group) ?? $"Group {here}");
            var frame = Inside(group.Frame);
            Add(id, 0, IsGroup, properties, place, Known(0, 0x6011, o => o.U16(6).U16(2).U16(0)), frame: (frame.Left, frame.Top, frame.Right, frame.Bottom));
            var outside = around;
            around = id;
            foreach (var member in group.Members)
            {
                if (Full || member.Inner is not { } inner)
                    continue;
                if (member.Members.Count > 0)
                {
                    if (depth < Deepest)
                        OldGroup(member, Inside(inner), depth + 1);
                }
                else if (NumberOf(member.Name) is { } number && olds.TryGetValue(number, out var old) && !old.IsWritten)
                    Object(old, Inside(inner), null);
            }
            around = outside;
            Close(at);
        }

        /// <summary>An object of the older markup at its place.</summary>
        /// <param name="stand">The shape of the drawing that stands for it.</param>
        void Object(OldObject old, in Spot place, XElement? stand)
        {
            old.IsWritten = true;
            var shape = old.Shape;
            var kind = shape.Kind switch
            {
                "Button" => Button, "Checkbox" => CheckBox, "Radio" => OptionButton, "Edit" => EditBox, "Label" => Label, "Dialog" => Dialog, "Spin" => Spinner, "Scroll" => ScrollBar, "List" => ListBox,
                "GBox" => GroupBox, "Drop" => DropDown, "Pict" => Picture, "Text" => 6, "Oval" => 3, "Line" or "LineA" => 1, "Rect" or "RectA" => 2, _ => 30,
            };
            var properties = new ShapeProperties();
            shape.Set(properties, id => Named(old.Part, id));
            var id = NewShape(HereOf(shape));
            var given = Text(old.Element, "name") ?? Text(Facts(stand), "name");
            if (NameOf(shape) is { } name)
                properties.Text(Name, name);
            // One that is called otherwise than by its number says so, whatever the older markup does.
            else if (given is { Length: > 0 } && Usual(kind) is { } usual && given != FormattableString.Invariant($"{usual} {objects}"))
                properties.Text(Name, Cut(given, 255));
            var (across, down) = shape.Flipped;
            var flags = Typed | (across ? FlippedH : 0) | (down ? FlippedV : 0);
            var macro = shape.Fact("FmlaMacro") ?? Text(old.Element?.Elements().FirstOrDefault(), "macro") ?? Text(stand, "macro");
            if (kind == Picture)
            {
                Embedded(old, properties, id, flags, place, macro);
                return;
            }
            var settings = new ControlSettings(sheet.Part != null && RelationshipId(old.Element) is { } link && owner.book.Package.Relationship(sheet.Part, link) is { External: false } relationship
                ? owner.Root(relationship.Target) : null, shape);
            byte[]? words = null;
            if (kind is Button or CheckBox or OptionButton or EditBox or Label or Dialog or GroupBox or 6)
            {
                properties.Set(0x80, id);
                words = WordsOf(shape, settings, kind is CheckBox or OptionButton or GroupBox ? 0 : Letter(shape, "Accel"), stand);
            }
            var spot = place;
            var known = Known(kind, shape.Marks, o => About(o, kind, settings, shape, spot, macro), ends: kind is not (ListBox or DropDown));
            if (kind == GroupBox)
            {
                // A frame shows the cells behind it, whatever the markup says of its color (measured).
                properties.Marks(FillMarks, 0x0010_0000).Marks(0x1FF, 0x0008_0008);
                frames.Add((around, place));
            }
            else if (kind == OptionButton)
                options.Add((around, place, objects, known));
            Add(id, shape.Form is > 0 and var form ? form : HostForm, flags, properties, place, known, words);
        }

        /// <summary>What Excel calls a control by its number, in English in every language; null for other objects.</summary>
        static string? Usual(int kind) => kind switch
        {
            Button => "Button", CheckBox => "Check Box", OptionButton => "Option Button", EditBox => "Edit Box", Label => "Label", Spinner => "Spinner", ScrollBar => "Scroll Bar", ListBox => "List Box",
            GroupBox => "Group Box", DropDown => "Drop Down", _ => null,
        };

        /// <summary>The record of a control's text.</summary>
        /// <param name="key">The letter that reaches the control with the keyboard, for a kind that has it nowhere else.</param>
        /// <param name="stand">The shape of the drawing that stands for it, whose text goes before that of the older markup (measured with a file where they differ).</param>
        byte[] WordsOf(VmlShape shape, ControlSettings settings, int key, XElement? stand)
        {
            const int IsLocked = 0x200;
            var output = new BiffWriter();
            var (text, fonts, marks, turned) = ("", new List<(int Start, int Font)>(), shape.Alignment, shape.Turned);
            if (ShapeWords.Read(Child(stand, "txBody"), Child(stand, "style"), owner.styles, Colors) is { Text.Length: <= LongestNote } newer)
            {
                (text, fonts) = (newer.Text, [.. newer.Fonts]);
                (marks, turned) = (newer.Lies.Marks | marks & IsLocked, newer.Lies.Turned);
            }
            else
            {
                foreach (var (words, font) in shape.Lines ?? [])
                {
                    if (text.Length >= LongestNote)
                        break;
                    fonts.Add((text.Length, owner.styles.Font(font)));
                    text += words;
                }
                text = Cut(text, LongestNote);
            }
            // What a button does in a dialog.
            var role = (shape.Is("Default") ? 1 : 0) | (shape.Is("Help") ? 2 : 0) | (shape.Is("Cancel") ? 4 : 0) | (shape.Is("Dismiss") ? 8 : 0);
            const int Hidden = 0x8000;
            var link = settings.Text("fmlaTxbx") ?? shape.Fact("FmlaTxbx");
            ShapeWords.Write(output, text, fonts, marks | (settings.Flag("passwordEdit", "SecretEdit") ? Hidden : 0), turned, link is { Length: > 0 } ? owner.ObjectFormula(link, index) : null, role, key);
            return output.ToArray();
        }

        /// <summary>The character of a key a control answers to; the file has its code.</summary>
        static int Letter(VmlShape shape, string name) => Index(shape.Fact(name)) is <= char.MaxValue and var code ? code : 0;

        /// <summary>
        /// What belongs to a kind of control: how it scrolls, whether it is chosen, the cells it is linked with and takes its
        /// entries from ([MS-XLS] 2.4.181 and the structures it names), each in the order Excel writes them.
        /// </summary>
        void About(BiffWriter output, int kind, ControlSettings settings, VmlShape shape, in Spot place, string? macro)
        {
            void Formula(int about, string name)
            {
                if (settings.Text(name) is { Length: > 0 } text && owner.ObjectFormula(text, index) is { } formula)
                {
                    output.U16(about);
                    ShapeWords.ObjectFormula(output, formula);
                }
            }
            var flat = settings.Flag("noThreeD") ? 1 : 0;
            // On sheets, not in dialogs, the marks of buttons have another bit (measured).
            var chooses = flat | (sheet.Kind == SheetKind.Dialog ? 0 : 2);
            var key = Letter(shape, "Accel");
            switch (kind)
            {
                case CheckBox or OptionButton:
                    var chosen = settings.Text("checked") switch { "Checked" or "1" => 1, "Mixed" or "2" => 2, _ => 0 };
                    output.U16(0x0A).U16(12).U16(chosen).U32(0).U16(key).U16(0).U16(chooses);
                    if (kind == OptionButton)
                        output.U16(0x0B).U16(6).U32(0).U16(settings.Flag("firstButton") ? 1 : 0);
                    Macro(output, macro);
                    Formula(0x14, "fmlaLink");
                    output.U16(0x12).U16(8).U16(chosen).U16(key).U16(0).U16(chooses);
                    if (kind == OptionButton)
                        output.U16(0x11).U16(4).U16(0).U16(settings.Flag("firstButton") ? 1 : 0);
                    break;
                case Spinner or ScrollBar:
                    Scrolls(settings.Number("val", 0), settings.Number("min", 0), settings.Number("max", 100), settings.Number("inc", 1), settings.Number("page", 10), settings.Flag("horiz"), settings.Number("dx", 16),
                        settings.Flag("noThreeD"));
                    Macro(output, macro);
                    Formula(0x0E, "fmlaLink");
                    break;
                case ListBox or DropDown:
                    List(kind == DropDown, place);
                    break;
                case GroupBox:
                    Macro(output, macro);
                    output.U16(0x0F).U16(6).U16(key).U16(0).U16(flat);
                    break;
                case EditBox:
                    Macro(output, macro);
                    var takes = settings.Text("editVal", "VTEdit")?.ToLowerInvariant() switch { "integer" => 1, "number" => 2, "reference" => 3, "formula" => 4, _ => 0 };
                    output.U16(0x10).U16(8).U16(takes).U16(settings.Flag("multiLine") ? 1 : 0).U16(settings.Flag("verticalBar", "VScroll") ? 1 : 0).U16(0);
                    break;
                default:
                    Macro(output, macro);
                    break;
            }

            void Scrolls(int value, int least, int most, int step, int leap, bool across, int width, bool isFlat) =>
                output.U16(0x0C).U16(0x14).U32(0).U16(Math.Clamp(value, least, Math.Max(least, most))).U16(least).U16(most).U16(step).U16(leap).U16(across ? 1 : 0).U16(width).U16(isFlat ? 9 : 1);

            // A list: how far it scrolls, its cells and entries, what is chosen. Its lines are 13 pixels high (measured).
            void List(bool drops, in Spot place)
            {
                const int Line = 13, Bar = 16, Fewest = 10;
                var own = settings.Items.Select(i => Cut(i, 255)).ToList();
                var cells = owner.ObjectFormula(settings.Text("fmlaRange"), index);
                var count = Math.Min(own.Count > 0 ? own.Count : RowsOf(settings.Text("fmlaRange"), cells), short.MaxValue);
                var shown = drops ? Fewest : (int)(HeightOf(place) / Line);
                Scrolls(settings.Number("val", 0), 0, drops && count == 0 ? 100 : Math.Max(0, count - shown), 1, shown, false, Bar, false);
                Macro(output, macro);
                Formula(0x0E, "fmlaLink");
                var several = settings.Text("seltype", "SelType")?.ToLowerInvariant() switch { "multi" => 1, "extended" or "extend" => 2, _ => 0 };
                const int HasItems = 0x02, IsFlat = 0x08;
                var isFlat = settings.Flag("noThreeD", "NoThreeD2") || settings.Flag("noThreeD2");
                // How many bytes a record has left behind the count tells whoever reads the list where it goes on.
                output.U16(0x13).U16(output.Room - 2);
                ShapeWords.ObjectFormula(output, cells);
                output.U16(count).U16(Math.Min(settings.Number("sel", 0), count)).U16((own.Count > 0 ? HasItems : 0) | (isFlat ? IsFlat : 0) | several << 4).U16(0);
                if (drops)
                    output.U16(settings.Text("dropStyle")?.ToLowerInvariant() switch { "comboedit" => 1, "simple" => 2, _ => 0 }).U16(settings.Number("dropLines", 8)).U16(settings.Number("widthMin", 0)).U32(0);
                foreach (var item in own.Take(count))
                {
                    if (output.Room < 3 + item.Length * 2)
                        output.Next();
                    output.Text(item);
                }
                if (several == 0)
                    return;
                var picked = (settings.Text("multiSel") ?? "").Split(',').Select(Index).ToHashSet();
                for (var i = 1; i <= count; i++)
                {
                    if (output.Room == 0)
                        output.Next();
                    output.U8(picked.Contains(i) ? 1 : 0);
                }
            }
        }

        /// <summary>How many entries a list takes from cells: their rows, also where a name stands for them; 0 where the formula is of another kind.</summary>
        int RowsOf(string? text, FormulaTokens? cells)
        {
            if (cells is not { Parsed: [var kind, ..] tokens })
                return 0;
            int At(int place) => place + 2 <= tokens.Length ? System.Buffers.Binary.BinaryPrimitives.ReadUInt16LittleEndian(tokens.AsSpan(place)) : 0;
            const int Name = 0x23;
            switch (kind & 0x1F | 0x20)
            {
                case 0x24 or 0x3A:
                    return 1;
                case 0x25:
                    return At(3) - At(1) + 1;
                case 0x3B:
                    return At(5) - At(3) + 1;
                case Name when owner.book.Names.Where(n => string.Equals(n.Name, text, StringComparison.OrdinalIgnoreCase) && (n.Sheet == null || n.Sheet == sheet)).OrderBy(n => n.Sheet == null).FirstOrDefault() is { } name:
                    // A name that stands for another one is not followed.
                    return owner.ObjectFormula(name.Formula, index) is { Parsed: [var next, ..] } named && (next & 0x1F | 0x20) != Name ? RowsOf(null, named) : 0;
                default:
                    return 0;
            }
        }

        /// <summary>How high a place is on the screen, in pixels.</summary>
        double HeightOf(in Spot place) => place.Inner ? (place.Bottom - place.Top) / EmuPerPixel
            : Between(place.Top, 0, place.Bottom, 0, Rows, High) / EmuPerPixel + (place.BottomPart * Height(place.Bottom) - place.TopPart * Height(place.Top)) / 256;

        /// <summary>
        /// Ties the option buttons that belong together into a ring, each with the number of the next. Those wholly inside a
        /// frame belong together, of frames in one another the inner one's, and all others of the sheet (measured).
        /// </summary>
        void Rings()
        {
            static (long Left, long Top, long Right, long Bottom) Box(in Spot place) =>
                (place.Left * 1024L + place.LeftPart, place.Top * 256L + place.TopPart, place.Right * 1024L + place.RightPart, place.Bottom * 256L + place.BottomPart);
            static bool Holds(in Spot outer, in Spot inner)
            {
                var (a, b) = (Box(outer), Box(inner));
                return a.Left <= b.Left && a.Top <= b.Top && a.Right >= b.Right && a.Bottom >= b.Bottom;
            }
            int FrameOf(int group, Spot place)
            {
                var found = -1;
                for (var i = 0; i < frames.Count; i++)
                {
                    if (frames[i].Group == group && Holds(frames[i].Place, place) && (found < 0 || !frames[found].Place.Equals(frames[i].Place) && Holds(frames[found].Place, frames[i].Place)))
                        found = i;
                }
                return found;
            }
            // The number of the next button and whether this is the first stand before the end of the record; the first says so once more, behind what is chosen.
            const int Next = 8, First = 6, FirstToo = 50;
            static bool IsFirst(byte[] records) => records[^First] != 0;
            foreach (var ring in options.GroupBy(o => FrameOf(o.Group, o.Place)))
            {
                var buttons = ring.ToList();
                if (!buttons.Exists(b => IsFirst(b.Records)))
                    buttons[0].Records[^First] = buttons[0].Records[FirstToo] = 1;
                for (var i = 0; i < buttons.Count; i++)
                    System.Buffers.Binary.BinaryPrimitives.WriteUInt16LittleEndian(buttons[i].Records.AsSpan(buttons[i].Records.Length - Next), (ushort)buttons[(i + 1) % buttons.Count].Object);
            }
        }
    }

    /// <summary>
    /// What a form control is set to: as a part of its own says it (formControlPr, [MS-XLSX] 2.6.41), else as the older markup
    /// does, which has other words for some of it.
    /// </summary>
    sealed class ControlSettings(XElement? own, VmlShape shape)
    {
        static string Old(string name) => char.ToUpperInvariant(name[0]) + name[1..];

        public string? Text(string name, string? old = null) => own != null ? BookWriter.Text(own, name) : shape.Fact(old ?? Old(name));

        public bool Flag(string name, string? old = null) => own != null ? BookWriter.Flag(own, name) : shape.Is(old ?? Old(name));

        /// <summary>A whole number as far as the format counts.</summary>
        public int Number(string name, int usual) =>
            double.TryParse(Text(name), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var value) && double.IsFinite(value) ? (int)Math.Clamp(value, 0, 30_000) : usual;

        /// <summary>The entries a list has of its own.</summary>
        public IEnumerable<string> Items => own != null ? Child(own, "itemLst")?.Elements().Select(e => BookWriter.Text(e, "val") ?? "") ?? [] : Children(shape.Client, "ListItem").Select(e => e.Value);
    }
}
