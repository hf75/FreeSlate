using FreeSlate.Vba;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// Where the looks an object of a macro speaks of are said: one place for a shape or a piece of a chart, several for a ShapeRange or for letters that look different. What is read of several is the same of
/// all, or the value that says "of several sorts"; what is set goes to all.
/// </summary>
/// <param name="book">The workbook.</param>
/// <param name="find">The places as they are now; letters are cut out of their runs where they are about to be changed.</param>
sealed class LookPlaces(Workbook book, Func<bool, IReadOnlyList<FormatPlace>> find)
{
    /// <summary>What a piece of a chart is drawn with where nobody gave it a fill or a line; null for what tells nothing of the kind.</summary>
    public Func<AutomaticLook>? Automatic { get; init; }

    /// <summary>Where the look is said that this one takes over where it says nothing: that of the series, for a point.</summary>
    public FormatPlace? Beneath { get; init; }

    /// <summary>The look the chart gives by itself, where nothing is said of the fill.</summary>
    public AutomaticLook? FillOf(FormatPlace place) => Automatic != null && Dml.Fill(place.Properties) == null && Dml.Fill(Beneath?.Properties) == null ? Automatic() : null;

    /// <summary>The same for the line.</summary>
    public AutomaticLook? LineOf(FormatPlace place) => Automatic != null && Dml.Fill(place.Properties?.Element(Dml.A + "ln")) == null && Dml.Fill(Beneath?.Properties?.Element(Dml.A + "ln")) == null ? Automatic() : null;

    public LookPlaces(FormatPlace place) : this(place.Book, _ => [place])
    {
    }

    public Workbook Book => book;

    public IReadOnlyList<FormatPlace> Find(bool changes) => find(changes);
}

/// <summary>
/// What Excel tells of a piece of a chart that is drawn as the chart's style has it: its fill and its line are automatic, their colors those one sees (measured: vbaexcel3/11, 12).
/// </summary>
/// <param name="Fill">The color of the fill; null where it has none of its own, as a line of a chart.</param>
/// <param name="Line">The color of the line; null for none.</param>
/// <param name="Weight">How wide the line is, in points.</param>
readonly record struct AutomaticLook(int? Fill, int? Line, double Weight = 1);

/// <summary>A fill, a line, a color: an object that tells and changes looks at some places, as part of the shape, the text or the chart they are of.</summary>
abstract class LookPart(VbaObject owner, LookPlaces places) : BookPart(places.Book)
{
    /// <summary>What Excel gives for a number, a choice and a color of which there are several.</summary>
    public const int MixedChoice = -2, MixedColor = int.MinValue;

    public static readonly VbaValue MixedNumber = (float)int.MinValue;

    /// <summary>What several things have alike, or the value that says they differ.</summary>
    public static VbaValue Common<TPlace>(IEnumerable<TPlace> all, Func<TPlace, VbaValue> read, VbaValue mixed)
    {
        VbaValue? told = null;
        foreach (var one in all)
        {
            var next = read(one);
            if (told is { } before && (before.Kind != next.Kind || (before.IsText ? before.ToText() != next.ToText() : before.ToDouble() != next.ToDouble())))
                return mixed;
            told = next;
        }
        return told ?? mixed;
    }

    protected VbaObject Owner => owner;

    public LookPlaces Places => places;

    public override VbaObject? Parent => owner;

    /// <summary>Whether it is the look of a note's box, which stands in the old drawing of a sheet and has less than other shapes.</summary>
    protected bool IsOfNote => places.Find(false) is [{ IsNote: true }, ..];

    /// <summary>A number of the old objects as the box of a note tells it, which has them of the kind Double (measured: vbaexcel3/30, Chosen).</summary>
    protected VbaValue Counted(VbaValue told) => IsOfNote ? told.ToDouble() : told;

    /// <summary>What is the same at all places.</summary>
    /// <param name="read">Reads it at one.</param>
    /// <param name="mixed">What is told where it differs, or where there is no place at all.</param>
    protected VbaValue Told(Func<FormatPlace, VbaValue> read, VbaValue mixed)
    {
        var found = places.Find(false);
        if (found.Count == 0)
            return mixed;
        var first = read(found[0]);
        for (var i = 1; i < found.Count; i++)
        {
            var other = read(found[i]);
            if (other.Kind != first.Kind || other.ToDouble() != first.ToDouble())
                return mixed;
        }
        return first;
    }

    /// <summary>A number, as a Single.</summary>
    protected VbaValue Number(Func<FormatPlace, double?> read) => Told(p => read(p) is { } value ? (float)value : MixedNumber, MixedNumber);

    protected VbaValue Choice(Func<FormatPlace, int> read) => Told(p => read(p), MixedChoice);

    protected VbaValue Tri(Func<FormatPlace, bool?> read) => Told(p => read(p) is { } value ? value ? -1 : 0 : MixedChoice, MixedChoice);

    protected void Each(Action<FormatPlace> change)
    {
        foreach (var place in places.Find(true))
            change(place);
    }

    /// <summary>A number within limits.</summary>
    protected static double Within(VbaValue value, double least, double most) => value.ToDouble() is var number && number >= least && number <= most ? number : throw DrawingErrors.Bad();

    protected static int Whole(VbaValue value, int least, int most) => value.ToInt32() is var number && number >= least && number <= most ? number : throw DrawingErrors.Bad();

    /// <summary>What a value of the kind MsoTriState means for something that is on or off.</summary>
    public static bool Flag(VbaValue value) => value.Kind == VbaKind.Boolean ? value.ToBoolean() : value.ToInt32() switch { 0 => false, -1 or 1 => true, _ => throw DrawingErrors.Bad() };
}

/// <summary>The errors Office's drawing parts raise; a macro that calls a member of an object without its type learns them by the numbers of VBA (5, 70, 440).</summary>
static class DrawingErrors
{
    /// <summary>The value, the name or the kind of the object is none the member can take.</summary>
    public static VbaException Bad() => new(-2147024809, "The specified value is out of range.");

    /// <summary>What was asked for cannot be done with the object.</summary>
    public static VbaException Denied() => new(-2147024891, "Access is denied.");

    /// <summary>The object has no such value now.</summary>
    public static VbaException Failed() => new(-2147467259, "Method failed.");

    /// <summary>A chart of prices needs other series than there are.</summary>
    public static VbaException Unpriced(ChartKind kind) => new(kind switch { ChartKind.StockHighLowClose => -1328086642, ChartKind.StockOpenHighLowClose => -1328086640, ChartKind.StockVolumeHighLowClose => -1328086641, _ => -1328086639 },
        "To create this stock chart, arrange the data on your sheet in the order its parts have.");

    /// <summary>A series cannot be of that kind, or stand on those axes, beside the others of its chart.</summary>
    public static VbaException Uncombined() => new(-1328086636, "Some chart types cannot be combined with other chart types. Select a different chart type.");
}
