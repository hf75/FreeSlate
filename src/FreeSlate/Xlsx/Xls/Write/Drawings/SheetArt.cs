using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Xlsx.Painting;

namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    /// <summary>
    /// The drawing of a sheet ([MS-ODRAW] 2.2.13, [MS-XLS] 2.1.7.20.6 OBJECTS): a tree of containers of Office Art, one for
    /// each shape, cut into records where Excel's own records stand between them: behind each shape what Excel knows of it
    /// (Obj), behind that the start of its text and the text (TxO). The lengths of the containers count the whole tree
    /// without those records. Notes come first, then the buttons of filters, then the objects in the order they lie.
    /// </summary>
    sealed partial class SheetArt(BookWriter owner, Worksheet sheet, int index, DrawingStore store)
    {
        const ushort Drawing = 0xF002, Group = 0xF003, Shape = 0xF004, Rules = 0xF005, DrawingFacts = 0xF008, GroupFrame = 0xF009, ShapeFacts = 0xF00A,
            TextPlace = 0xF00D, ChildPlace = 0xF00F, CellPlace = 0xF010, ObjectPlace = 0xF011, Connection = 0xF012;

        /// <summary>What a shape is, as the marks beside its number.</summary>
        const int IsGroup = 0x001, IsChild = 0x002, IsPatriarch = 0x004, IsObject = 0x010, HasMaster = 0x020, FlippedH = 0x040, FlippedV = 0x080, IsConnector = 0x100, Placed = 0x200, Typed = 0x800;

        /// <summary>The most objects a sheet has here; Excel numbers them with two bytes.</summary>
        const int Most = 60_000;

        /// <summary>The tree, without the records between its parts.</summary>
        readonly BiffWriter art = new();

        /// <summary>Where the tree is cut, and the records that stand there.</summary>
        readonly List<(int At, byte[] Records)> cuts = [];

        /// <summary>The drawing's number among the workbook's, from one; 0 until it has a shape.</summary>
        int number;

        /// <summary>How many shapes the drawing has, the last one's number, and how many numbers its cluster has left.</summary>
        int count, last, left;
        int whole, facts, tree;

        /// <summary>The objects Excel numbers on the sheet.</summary>
        int objects;

        /// <summary>The numbers of shapes by those they have in the drawing's part, which connectors name.</summary>
        readonly Dictionary<string, int> known = [];

        /// <summary>The connectors that hold on to shapes: the shapes and sites at their ends.</summary>
        readonly List<(int Connector, string? Start, int StartSite, string? End, int EndSite)> connections = [];

        SheetDevice? device;

        /// <summary>The sheet as the screen shows it, whose columns and rows the places of shapes count in.</summary>
        SheetDevice Screen => device ??= new ScreenDevice(sheet, 100, 96);

        ColorContext Colors => owner.Colors;

        bool Full => objects >= Most;

        // ------------------------------------------------------------------------------------------------------------
        // The tree

        /// <summary>Begins a container and gives where its length stands.</summary>
        int Open(ushort type, int instance = 0)
        {
            art.U16(instance << 4 | 0xF).U16(type).I32(0);
            return art.Length - 4;
        }

        void Close(int at) => art.PutI32(at, art.Length - at - 4);

        /// <summary>The number of a new shape: 1,024 of a cluster, and clusters no other drawing has.</summary>
        int NewShape()
        {
            if (number == 0)
            {
                number = store.Drawing();
                whole = Open(Drawing);
                art.U16(number << 4).U16(DrawingFacts).I32(8).Zeros(8);
                facts = art.Length - 8;
                tree = Open(Group);
                // The shape all others stand in, which is none itself.
                var at = Open(Shape);
                art.U16(1).U16(GroupFrame).I32(16).Zeros(16);
                art.U16(2).U16(ShapeFacts).I32(8).I32(Next()).I32(IsGroup | IsPatriarch);
                Close(at);
            }
            return Next();
        }

        int Next()
        {
            if (left == 0)
                (last, left) = (store.Numbers(number), DrawingStore.Cluster);
            left--;
            count++;
            store.Use(number, ++last);
            return last;
        }

        /// <summary>A shape of the tree with the records that follow it.</summary>
        /// <param name="id">Its number.</param>
        /// <param name="form">The number of its form.</param>
        /// <param name="flags">What it is beside that it has a place.</param>
        /// <param name="place">Its place.</param>
        /// <param name="records">What Excel knows of it.</param>
        /// <param name="words">Its text; null for a shape without one.</param>
        /// <param name="frame">For a group the coordinates its shapes count in.</param>
        void Add(int id, int form, int flags, ShapeProperties properties, in Spot place, byte[] records, byte[]? words = null, (int Left, int Top, int Right, int Bottom)? frame = null)
        {
            var at = Open(Shape);
            if (frame is { } inner)
                art.U16(1).U16(GroupFrame).I32(16).I32(inner.Left).I32(inner.Top).I32(inner.Right).I32(inner.Bottom);
            art.U16(form << 4 | 2).U16(ShapeFacts).I32(8).I32(id).I32(flags | Placed | (place.Inner ? IsChild : 0));
            properties.Write(art);
            place.Write(art);
            art.U16(0).U16(ObjectPlace).I32(0);
            cuts.Add((art.Length, records));
            if (words != null)
            {
                art.U16(0).U16(TextPlace).I32(0);
                cuts.Add((art.Length, words));
            }
            Close(at);
        }

        // ------------------------------------------------------------------------------------------------------------
        // Records

        /// <summary>The whole tree, of a drawing that has a shape.</summary>
        ReadOnlySpan<byte> Finish()
        {
            Close(tree);
            Connections();
            Close(whole);
            art.PutI32(facts, count);
            art.PutI32(facts + 4, last);
            return art.Written;
        }

        /// <summary>Writes the drawing's records, if the sheet has a shape.</summary>
        public void Write(BiffWriter output)
        {
            if (number == 0)
                return;
            var bytes = Finish();
            var at = 0;
            foreach (var (end, records) in cuts)
            {
                Part(output, bytes[at..end], at);
                output.Append(records);
                at = end;
            }
            if (at < bytes.Length)
                Part(output, bytes[at..], at);
        }

        /// <summary>
        /// A part of the tree. What goes beyond the length of one record counts as the continuation of the drawing, across
        /// the records between: Excel writes it so, and reads it so.
        /// </summary>
        static void Part(BiffWriter output, ReadOnlySpan<byte> bytes, int before) =>
            output.Begin(before > 0 && before + bytes.Length > BiffWriter.Largest ? Rt.Continue : Rt.MsoDrawing).Bytes(bytes).End();

        /// <summary>The rules of the connectors ([MS-ODRAW] 2.2.36): which shapes and which of their sites they hold on to.</summary>
        void Connections()
        {
            const int None = -1;
            var rules = connections.Select(c => (c.Connector, Start: c.Start == null ? 0 : known.GetValueOrDefault(c.Start), c.StartSite, End: c.End == null ? 0 : known.GetValueOrDefault(c.End), c.EndSite))
                .Where(c => c.Start != 0 || c.End != 0).ToList();
            if (rules.Count == 0)
                return;
            var at = Open(Rules, rules.Count);
            for (var i = 0; i < rules.Count; i++)
            {
                var (connector, start, startSite, end, endSite) = rules[i];
                art.U16(1).U16(Connection).I32(24).I32(i + 1).I32(start).I32(end).I32(connector).I32(start == 0 ? None : startSite).I32(end == 0 ? None : endSite);
            }
            Close(at);
        }

        /// <summary>What Excel knows of an object ([MS-XLS] 2.4.181 Obj): its kind and number, then what belongs to its kind.</summary>
        /// <param name="kind">The kind (ot).</param>
        /// <param name="flags">Whether it is locked and printed, and how it is painted.</param>
        /// <param name="more">Writes what belongs to the kind.</param>
        /// <param name="ends">Whether an end follows; behind a list there is none.</param>
        byte[] Known(int kind, int flags, Action<BiffWriter>? more = null, bool ends = true)
        {
            var output = new BiffWriter();
            output.Begin(Rt.Obj).U16(0x15).U16(0x12).U16(kind).U16(++objects).U16(flags).Zeros(12);
            more?.Invoke(output);
            if (ends)
                output.U32(0);
            output.End();
            return output.ToArray();
        }
    }

    // ----------------------------------------------------------------------------------------------------------------
    // Places

    /// <summary>
    /// The place of a shape: the cells its corners lie in with how far into them, in 1,024ths of a column's width and 256ths
    /// of a row's height; or its rectangle in the coordinates of the group it belongs to.
    /// </summary>
    /// <param name="Inner">Whether the shape belongs to a group.</param>
    /// <param name="Moving">0 for a shape that moves and grows with its cells, 2 for one that only moves, 3 for one that stays.</param>
    readonly record struct Spot(bool Inner, int Moving, int Left, int LeftPart, int Top, int TopPart, int Right, int RightPart, int Bottom, int BottomPart)
    {
        public static Spot Of(int left, int top, int right, int bottom) => new(true, 0, left, 0, top, 0, right, 0, bottom, 0);

        public void Write(BiffWriter output)
        {
            const ushort ChildPlace = 0xF00F, CellPlace = 0xF010;
            if (Inner)
                output.U16(0).U16(ChildPlace).I32(16).I32(Left).I32(Top).I32(Right).I32(Bottom);
            else
                output.U16(0).U16(CellPlace).I32(18).U16(Moving).U16(Left).U16(LeftPart).U16(Top).U16(TopPart).U16(Right).U16(RightPart).U16(Bottom).U16(BottomPart);
        }
    }
}
