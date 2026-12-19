namespace FreeSlate;

/// <summary>Logical progression in a displayed reference area, in the
/// units of that area. Physical coordinates increase right and down.</summary>
public readonly record struct PdfWritingMode
{
    readonly string? mode;

    public PdfWritingMode(string name)
    {
        if (!Valid(name,true)) throw new ArgumentOutOfRangeException(nameof(name));
        mode = name;
    }

    internal static bool Valid(string mode,bool modern) =>
        mode is "LrTb" or "RlTb" or "TbRl" || modern && mode is "TbLr" or "LrBt" or "RlBt" or "BtRl" or "BtLr";

    public string Name => mode ?? "LrTb";
    public bool Vertical => Name[0] is 'T' or 'B';
    public string Before => Edge(Name[2]);
    public string After => Edge(Name[3]);
    public string Start => Edge(Name[0]);
    public string End => Edge(Name[1]);

    static string Edge(char value) => char.ToUpperInvariant(value) switch
    {
        'L' => "Left", 'R' => "Right", 'T' => "Top", _ => "Bottom"
    };

    public double InlineSize(PdfViewBox area) => Vertical ? area.Height : area.Width;
    public double BlockSize(PdfViewBox area) => Vertical ? area.Width : area.Height;

    /// <summary>Place an extent relative to the logical start and before
    /// edges. A negative offset can place content outside the area.</summary>
    public PdfViewBox Rectangle(PdfViewBox area,double start,double before,double inlineSize,double blockSize)
    {
        if (!area.Valid || inlineSize < 0 || blockSize < 0 || !double.IsFinite(start+before+inlineSize+blockSize))
            throw new ArgumentOutOfRangeException(nameof(area));
        double i = Name[0] is 'R' or 'B' ? InlineSize(area)-start-inlineSize : start;
        double b = Name[2] is 'R' or 'B' ? BlockSize(area)-before-blockSize : before;
        return Vertical ? new(area.Left+b,area.Top+i,blockSize,inlineSize) :
            new(area.Left+i,area.Top+b,inlineSize,blockSize);
    }
}
