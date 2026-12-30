using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Printing;

/// <summary>
/// What the style a condition gives its cells says of what a workbook's formats have no words for, in a file of another program:
/// the room around a text, how wide the lines are, whether the cells print. Null stands for what it says nothing of; a line it
/// names without a pen takes that of the cell away.
/// </summary>
sealed record SaidLook
{
    public double? Left { get; init; }
    public double? Top { get; init; }
    public double? Right { get; init; }
    public double? Bottom { get; init; }
    public double? Indent { get; init; }
    public HorizontalAlignment? Horizontal { get; init; }
    public bool? AtBottom { get; init; }
    public SaidEdge? Edge { get; init; }
    public bool? Printed { get; init; }

    /// <summary>The lines it names.</summary>
    public BorderSides Lines { get; init; }

    public SaidBorder Border { get; init; }

    /// <summary>The room of a cell with what the style says over it. An indent is on the side the text is aligned to, and none where it is aligned to neither.</summary>
    /// <param name="room">The room by the cell's own format.</param>
    /// <param name="was">How that aligns the text.</param>
    public SaidRoom Over(SaidRoom room, HorizontalAlignment was)
    {
        var now = Horizontal ?? was;
        var indent = now is HorizontalAlignment.Left or HorizontalAlignment.Right ? Indent ?? room.Indent : 0;
        return new SaidRoom((Left ?? room.Left - (was == HorizontalAlignment.Left ? room.Indent : 0)) + (now == HorizontalAlignment.Left ? indent : 0), Top ?? room.Top,
            (Right ?? room.Right - (was == HorizontalAlignment.Right ? room.Indent : 0)) + (now == HorizontalAlignment.Right ? indent : 0), Bottom ?? room.Bottom)
        {
            AtBottom = AtBottom ?? room.AtBottom, Indent = indent, Edge = Edge ?? room.Edge, Unprinted = Printed is { } printed ? !printed : room.Unprinted,
        };
    }

    /// <summary>The lines around a cell with those the style names in their place.</summary>
    public SaidBorder Over(SaidBorder border)
    {
        bool Names(BorderSides side) => (Lines & side) != 0;
        return new(Names(BorderSides.Left) ? Border.Left : border.Left, Names(BorderSides.Right) ? Border.Right : border.Right, Names(BorderSides.Top) ? Border.Top : border.Top,
            Names(BorderSides.Bottom) ? Border.Bottom : border.Bottom, Names(BorderSides.DiagonalUp | BorderSides.DiagonalDown) ? Border.Diagonal : border.Diagonal);
    }
}
