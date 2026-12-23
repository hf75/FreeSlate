using System.Buffers.Binary;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// A record of a chart with the records that say more of the same: those between the Begin and the End that follow it
/// ([MS-XLS] 2.1.7.20.1). Numbers past the end of a record too short for them are zero.
/// </summary>
sealed class ChartNode(int type, byte[] data)
{
    public const int Units = 0x1001, Chart = 0x1002, Series = 0x1003, DataFormat = 0x1006, LineFormat = 0x1007, MarkerFormat = 0x1009, AreaFormat = 0x100A,
        PieFormat = 0x100B, AttachedLabel = 0x100C, SeriesText = 0x100D, ChartFormat = 0x1014, Legend = 0x1015, Bar = 0x1017, Line = 0x1018, Pie = 0x1019,
        Area = 0x101A, Scatter = 0x101B, CrtLine = 0x101C, Axis = 0x101D, Tick = 0x101E, ValueRange = 0x101F, CatSerRange = 0x1020, AxisLine = 0x1021,
        DefaultText = 0x1024, Text = 0x1025, FontX = 0x1026, ObjectLink = 0x1027, Frame = 0x1032, PlotArea = 0x1035, Chart3d = 0x103A, PicF = 0x103C,
        DropBar = 0x103D, Radar = 0x103E, Surf = 0x103F, RadarArea = 0x1040, AxisParent = 0x1041, LegendException = 0x1043, ShtProps = 0x1044,
        SerToCrt = 0x1045, SerParent = 0x104A, SerAuxTrend = 0x104B, IFmt = 0x104E, Pos = 0x104F, AlRuns = 0x1050, Brai = 0x1051, SerAuxErrBar = 0x105B,
        SerFmt = 0x105D, Chart3DBarShape = 0x105F, BopPop = 0x1061, AxcExt = 0x1062, Dat = 0x1063, SiIndex = 0x1065, GelFrame = 0x1066, BopPopCustom = 0x1067,
        CatLab = 0x0856, YMult = 0x0857, DataLabExtContents = 0x086B, CrtLayout12 = 0x089D, CrtMlFrt = 0x089E, ShapePropsStream = 0x08A4, TextPropsStream = 0x08A5,
        RichTextStream = 0x08A6, CrtLayout12A = 0x08A7;

    const int Begin = 0x1033, End = 0x1034, StartBlock = 0x0852, EndObject = 0x0855;

    /// <summary>How deep records are followed into each other; the format goes seven deep.</summary>
    const int Deepest = 24;

    public readonly int Type = type;
    public readonly byte[] Data = data;
    public readonly List<ChartNode> Nodes = [];

    public int U8(int at) => at < Data.Length ? Data[at] : 0;
    public int U16(int at) => at + 2 <= Data.Length ? BinaryPrimitives.ReadUInt16LittleEndian(Data.AsSpan(at)) : 0;
    public int I16(int at) => (short)U16(at);
    public int I32(int at) => at + 4 <= Data.Length ? BinaryPrimitives.ReadInt32LittleEndian(Data.AsSpan(at)) : 0;
    public double Real(int at) => at + 8 <= Data.Length ? BinaryPrimitives.ReadDoubleLittleEndian(Data.AsSpan(at)) : 0;
    public bool Bit(int at, int bit) => (U16(at) >> bit & 1) != 0;

    public ChartNode? First(int type) => Nodes.Find(n => n.Type == type);
    public IEnumerable<ChartNode> All(int type) => Nodes.Where(n => n.Type == type);

    /// <summary>The record right behind the one a test holds for: a line's look behind what says which line it is.</summary>
    public ChartNode? Behind(int type, Func<ChartNode, bool> test)
    {
        var at = Nodes.FindIndex(n => n.Type == type && test(n));
        return at >= 0 && at + 1 < Nodes.Count ? Nodes[at + 1] : null;
    }

    /// <summary>The records of a chart in their order as a tree under a node of its own.</summary>
    public static ChartNode Tree(IEnumerable<(int Type, byte[] Data)> records)
    {
        var root = new ChartNode(0, []);
        var open = new Stack<ChartNode>();
        open.Push(root);
        var beyond = 0;
        foreach (var (type, data) in records)
        {
            var holder = open.Peek();
            switch (type)
            {
                case Begin when open.Count >= Deepest || holder.Nodes.Count == 0:
                    beyond++;
                    break;
                case Begin:
                    open.Push(holder.Nodes[^1]);
                    break;
                case End when beyond > 0:
                    beyond--;
                    break;
                case End:
                    if (open.Count > 1)
                        open.Pop();
                    break;
                // The brackets newer versions put around their own records say nothing more.
                case >= StartBlock and <= EndObject:
                    break;
                default:
                    if (beyond == 0)
                        holder.Nodes.Add(new ChartNode(type, data));
                    break;
            }
        }
        return root;
    }
}
