namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// A fill that is more than one color of the palette ([MS-XLS] 2.4.126 GelFrame): the properties of fills of Office Art,
/// always all of them, colors by red, green and blue with a mark of their own, or by their number in the palette.
/// </summary>
sealed class ChartFill
{
    public const int Kind = 0x180, Color = 0x181, Opacity = 0x182, Back = 0x183, BackOpacity = 0x184, Angle = 0x18B, Focus = 0x18C, Left = 0x18D, Top = 0x18E, Right = 0x18F, Bottom = 0x190;

    const int First = 0x180, Last = 0x19C, Marks = 0x1BF, PictureId = 0x186, NameId = 0x187, StopsId = 0x197;

    /// <summary>The marks of a property whose value is the length of what stands behind the table.</summary>
    const int Data = 0xC000;
    const uint One = 0x10000, Direct = 0x0200_0000, Numbered = 0x0800_0000;

    readonly uint[] values = new uint[Last - First + 1];

    /// <summary>The properties of the table of later versions, which say here that nothing more is known of the colors.</summary>
    static readonly (int Id, uint Value, bool Data)[] Later =
    [
        (0x19E, 0xFFFFFFFF, false), (0x19F, 0xFFFFFFFF, false), (0x1A0, 0x20000000, false), (0x1A1, 0, true), (0x1A2, 0xFFFFFFFF, false), (0x1A3, 0xFFFFFFFF, false),
        (0x1A4, 0x20000000, false), (0x1A5, 0, true), (0x1A6, 0xFFFFFFFF, false), (0x1A7, 0xFFFFFFFF, false),
    ];

    byte[] picture = [], stops = [];

    /// <summary>The marks of the table of later versions: whether the fill turns with its shape.</summary>
    uint later = 0x0060_0000;

    public ChartFill()
    {
        this[Color] = Direct | 0xFFFFFF;
        this[Opacity] = One;
        this[Back] = Direct | 0xFFFFFF;
        this[BackOpacity] = One;
        this[0x185] = 0x1000_00F4;
        this[Last] = 0x4000_0003;
    }

    /// <summary>A property by its number.</summary>
    public uint this[int id]
    {
        get => values[id - First];
        set => values[id - First] = value;
    }

    /// <summary>Whether the fill is a picture, which says in a record of its own how it lies.</summary>
    public bool IsPicture { get; private set; }

    /// <summary>A color by red, green and blue, as the properties hold it.</summary>
    public static uint Exact(uint rgb) => Direct | (rgb & 0xFF) << 16 | rgb & 0xFF00 | rgb >> 16 & 0xFF;

    /// <summary>A color by its number in the palette.</summary>
    public static uint Of(int index) => Numbered | (uint)index;

    /// <summary>The picture of a pattern or the picture itself, as the record of a store of pictures.</summary>
    /// <param name="shown">Whether it is a picture and no pattern.</param>
    public void Picture(byte[] record, bool shown)
    {
        picture = record;
        this[PictureId] = (uint)record.Length;
        IsPicture = shown;
        if (shown)
            later |= 0x0060;
    }

    public void Turns() => later |= 0x0020;

    /// <summary>The colors of a gradient with their places.</summary>
    public void Stops(IReadOnlyList<(uint Color, uint Place)> list)
    {
        var output = new BiffWriter().U16(list.Count).U16(list.Count).U16(8);
        foreach (var (color, place) in list)
            output.U32(color).U32(place);
        stops = output.ToArray();
        this[StopsId] = (uint)stops.Length;
    }

    static bool IsData(int id) => id is PictureId or NameId or StopsId;

    /// <summary>The two tables of properties.</summary>
    public byte[] ToArray()
    {
        const ushort Table = 0xF00B, LaterTable = 0xF122;
        const uint Usual = 0x001F_001C;
        var output = new BiffWriter();
        output.U16((values.Length + 1) << 4 | 3).U16(Table).I32((values.Length + 1) * 6 + picture.Length + stops.Length);
        for (var id = First; id <= Last; id++)
            output.U16(id | (IsData(id) ? Data : 0)).U32(this[id]);
        output.U16(Marks).U32(Usual).Bytes(picture).Bytes(stops);
        output.U16((Later.Length + 1) << 4 | 3).U16(LaterTable).I32((Later.Length + 1) * 6);
        foreach (var (id, value, data) in Later)
            output.U16(id | (data ? Data : 0)).U32(value);
        return output.U16(Marks).U32(later).ToArray();
    }

    /// <summary>
    /// What the sum over a part's old records takes of the fill: each property with its number, a picture by the number it
    /// has among pictures and colors with their places as they are, without how long they are.
    /// </summary>
    public void Sum(BiffWriter output)
    {
        const int IdAt = 8, IdLength = 16, ListHead = 6;
        for (var id = First; id <= Last; id++)
        {
            output.I32(id);
            if (id == PictureId && picture.Length >= IdAt + IdLength)
                output.Bytes(picture.AsSpan(IdAt, IdLength));
            else if (id == StopsId && stops.Length > ListHead)
                output.Bytes(stops.AsSpan(ListHead));
            else
                output.U32(this[id]);
        }
        foreach (var (id, value, _) in Later)
            output.I32(id).U32(value);
        // It is filled, its shape is, and not only its rectangle.
        output.I32(0x1BB).I32(1).I32(0x1BD).I32(1).I32(0x1BE).I32(0);
    }
}
