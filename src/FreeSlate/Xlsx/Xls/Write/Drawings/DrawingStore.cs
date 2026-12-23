namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// What the drawings of a workbook share ([MS-ODRAW] 2.2.12 OfficeArtDggContainer): the pictures, each once, and which
/// drawing gave out which numbers of shapes, 1,024 at a time. The pictures of headers and footers have a store of their own.
/// </summary>
sealed class DrawingStore
{
    /// <summary>The shapes one cluster of numbers has room for.</summary>
    public const int Cluster = 1024;

    readonly List<(int Drawing, int Used)> clusters = [];
    int drawings, shapes;

    public PictureStore Pictures { get; } = new();

    public bool IsEmpty => drawings == 0 && Pictures.Count == 0;

    /// <summary>The number of a new drawing, from one.</summary>
    public int Drawing() => ++drawings;

    /// <summary>Gives a drawing 1,024 more numbers for its shapes: the first of them.</summary>
    public int Numbers(int drawing)
    {
        clusters.Add((drawing, 0));
        return clusters.Count * Cluster;
    }

    /// <summary>Takes note that a shape of a drawing has a number.</summary>
    public void Use(int drawing, int number)
    {
        clusters[number / Cluster - 1] = (drawing, Math.Max(clusters[number / Cluster - 1].Used, number % Cluster + 1));
        shapes++;
    }

    /// <summary>The container, with what shapes have that say nothing of it and the four colors of the drawing menus.</summary>
    public byte[] ToArray(ShapeProperties usual, ReadOnlySpan<int> menu)
    {
        const ushort Group = 0xF000, Facts = 0xF006, MenuColors = 0xF11E;
        var art = new BiffWriter();
        art.U16(0xF).U16(Group).I32(0);
        // The numbers of shapes that are given out.
        var most = clusters.Count == 0 ? Cluster : clusters.Count * Cluster + clusters[^1].Used;
        art.U16(0).U16(Facts).I32(16 + clusters.Count * 8).I32(most).I32(clusters.Count + 1).I32(shapes).I32(drawings);
        foreach (var (drawing, used) in clusters)
            art.I32(drawing).I32(used);
        Pictures.Write(art);
        usual.Write(art);
        art.U16(menu.Length << 4).U16(MenuColors).I32(menu.Length * 4);
        foreach (var color in menu)
            art.I32(color);
        art.PutI32(4, art.Length - 8);
        return art.ToArray();
    }
}
