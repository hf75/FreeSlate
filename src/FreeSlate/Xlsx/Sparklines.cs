using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx;

/// <summary>What a sparkline draws of its values.</summary>
public enum SparklineType
{
    /// <summary>A line through them.</summary>
    Line,
    /// <summary>A column for each, as high as its value.</summary>
    Column,
    /// <summary>A column for each, all of one height: up for values above zero, down for those below.</summary>
    WinLoss,
}

/// <summary>What an empty cell among a sparkline's values shows.</summary>
public enum SparklineBlanks
{
    /// <summary>A gap.</summary>
    Gap,
    /// <summary>The value zero.</summary>
    Zero,
    /// <summary>Nothing: the line goes on from the value before to the one after.</summary>
    Connect,
}

/// <summary>What gives an end of a sparkline's value axis its value.</summary>
public enum SparklineScale
{
    /// <summary>The sparkline's own lowest or highest value.</summary>
    Own,
    /// <summary>The lowest or highest value of all sparklines of its group, so that they can be compared.</summary>
    Group,
    /// <summary>A value given.</summary>
    Custom,
}

/// <summary>An end of the value axis of a group's sparklines; a number stands for itself.</summary>
/// <param name="Scale">What gives the end its value.</param>
/// <param name="Value">The value, of an end that is given one.</param>
public readonly record struct SparklineBound(SparklineScale Scale, double Value = 0)
{
    public static SparklineBound Own => default;
    public static SparklineBound Group => new(SparklineScale.Group);
    public static implicit operator SparklineBound(double value) => new(SparklineScale.Custom, value);
}

/// <summary>What the sparklines of a group are, what they point out, and in which colors.</summary>
public sealed record SparklineLook
{
    static readonly StyleColor Red = StyleColor.FromRgb(0xD00000);

    public SparklineType Type { get; init; }

    /// <summary>How thick a line is, in points.</summary>
    public double LineWeight { get; init; } = 0.75;

    /// <summary>Whether a line marks each of its values.</summary>
    public bool Markers { get; init; }

    /// <summary>Whether the highest value is pointed out in its color; likewise the lowest, the first, the last, and those below zero.</summary>
    public bool High { get; init; }
    public bool Low { get; init; }
    public bool First { get; init; }
    public bool Last { get; init; }
    public bool Negative { get; init; }

    /// <summary>Whether a line is drawn at zero.</summary>
    public bool Axis { get; init; }

    /// <summary>Whether values of hidden rows and columns are drawn.</summary>
    public bool ShowHidden { get; init; }

    /// <summary>Whether the first value stands at the right.</summary>
    public bool RightToLeft { get; init; }

    public SparklineBlanks Blanks { get; init; }

    /// <summary>The ends of the value axis.</summary>
    public SparklineBound Min { get; init; }
    public SparklineBound Max { get; init; }

    /// <summary>The cells of the dates the values are of (A8:E8), which place them by their days; null for values side by side.</summary>
    public string? Dates { get; init; }

    /// <summary>The colors; what has none is not drawn. Those of a new look are what Excel begins with.</summary>
    public StyleColor? Color { get; init; } = StyleColor.FromRgb(0x376092);
    public StyleColor? NegativeColor { get; init; } = Red;
    public StyleColor? AxisColor { get; init; } = StyleColor.FromRgb(0);
    public StyleColor? MarkerColor { get; init; } = Red;
    public StyleColor? FirstColor { get; init; } = Red;
    public StyleColor? LastColor { get; init; } = Red;
    public StyleColor? HighColor { get; init; } = Red;
    public StyleColor? LowColor { get; init; } = Red;
}

/// <summary>A sparkline: the cell it is drawn in, and the cells of its values as its sheet's file names them (Sheet1!A1:E1); null where they are gone.</summary>
public readonly record struct Sparkline(CellRef Cell, string? Source);

/// <summary>Sparklines that share a look, as <see cref="Worksheet.SparklineGroups"/> tells them.</summary>
public sealed record SparklineGroup(SparklineLook Look, IReadOnlyList<Sparkline> Sparklines);
