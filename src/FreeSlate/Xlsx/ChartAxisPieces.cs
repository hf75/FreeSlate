using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Charts;

namespace FreeSlate.Xlsx;

using static Charts.ChartXml;

/// <summary>What the categories of an axis are taken for.</summary>
public enum AxisKind
{
    /// <summary>Dates where the cells hold dates, else words.</summary>
    Automatic,
    /// <summary>Each beside the one before, whatever it says.</summary>
    Categories,
    /// <summary>Days, months or years, as far apart as they are.</summary>
    Dates,
}

/// <summary>What the units of an axis of dates are counted in.</summary>
public enum AxisTimeUnit
{
    Days,
    Months,
    Years,
}

/// <summary>To which side of their places the labels of an axis run where they take several lines.</summary>
public enum LabelAlignment
{
    Center,
    Left,
    Right,
}

public sealed partial class ChartAxis
{
    static readonly string[] TimeUnits = ["days", "months", "years"];

    void Categorical()
    {
        if (Extended || Element.Name.LocalName is not ("catAx" or "dateAx"))
            throw new InvalidOperationException("Only the axis of the categories has this setting.");
    }

    /// <summary>What the categories are taken for: dates lie as far apart as they are, words each beside the one before.</summary>
    public AxisKind Kind
    {
        get => Extended || chart.Says(Element, "auto") ? AxisKind.Automatic : ShowsDates ? AxisKind.Dates : AxisKind.Categories;
        set
        {
            Categorical();
            if (value == Kind)
                return;
            chart.Change(() =>
            {
                var dates = value == AxisKind.Dates || value == AxisKind.Automatic && Dated() == true;
                ChartCaches.Turn(Element, dates, Fitting);
                Set(Element, "auto", value == AxisKind.Automatic, Axis);
            });
        }
    }

    /// <summary>Whether the cells of the categories hold dates; null where none name them, and for the rays of a net, which are words.</summary>
    bool? Dated() => chart.Kind is not (>= ChartKind.Radar and <= ChartKind.RadarFilled) && Names is { } cells ? cells.AreDates : null;

    /// <summary>The cells that name the points of the first series.</summary>
    ChartCells? Names => chart.Series.FirstOrDefault()?.Categories is { } named ? ChartCells.Of(chart.Sheet, named)?.Read(!chart.ShowsHiddenCells) : null;

    /// <summary>What dates in those cells are counted by.</summary>
    AxisTimeUnit Fitting => Names is { } cells ? ChartCaches.UnitOf(cells) : AxisTimeUnit.Days;

    void Dates()
    {
        if (Extended || !ShowsDates)
            throw new InvalidOperationException("Only an axis of dates counts in days, months or years.");
        Settle();
    }

    /// <summary>The unit the points of an axis of dates stand apart by; null for the smallest their dates need.</summary>
    public AxisTimeUnit? BaseUnit
    {
        get => Array.IndexOf(TimeUnits, Val(Element, "baseTimeUnit")) is >= 0 and var unit ? (AxisTimeUnit)unit : null;
        set
        {
            Dates();
            chart.Change(() => Set(Element, "baseTimeUnit", value is { } unit ? TimeUnits[(int)unit] : null, Axis));
        }
    }

    /// <summary>What the units of an axis of dates are counted in: <see cref="MajorUnit"/> 2 and months is a mark every other month.</summary>
    public AxisTimeUnit MajorTimeUnit { get => Counted("majorTimeUnit"); set => Counted("majorTimeUnit", value); }

    public AxisTimeUnit MinorTimeUnit { get => Counted("minorTimeUnit"); set => Counted("minorTimeUnit", value); }

    /// <summary>What was said of them; null for what the axis finds fit, its own unit.</summary>
    internal AxisTimeUnit? SaidTimeUnit(bool major) => Array.IndexOf(TimeUnits, Val(Element, major ? "majorTimeUnit" : "minorTimeUnit")) is >= 0 and var unit ? (AxisTimeUnit)unit : null;

    AxisTimeUnit Counted(string name) => (AxisTimeUnit)Math.Max(0, Array.IndexOf(TimeUnits, Val(Element, name)));

    void Counted(string name, AxisTimeUnit unit)
    {
        Dates();
        chart.Change(() => Set(Element, name, TimeUnits[(int)unit], Axis));
    }

    /// <summary>How far the labels stand from the axis, in percent of what is usual: 0 to 1000.</summary>
    public int LabelOffset
    {
        get => (int)(Number(Element, "lblOffset") ?? 100);
        set
        {
            Categorical();
            if (value is < 0 or > 1000)
                throw new ArgumentOutOfRangeException(nameof(value), value, "Labels stand 0 to 1000 percent of the usual distance away.");
            chart.Change(() => Set(Element, "lblOffset", value.ToString(CultureInfo.InvariantCulture), Axis));
        }
    }

    /// <summary>To which side labels of several lines run.</summary>
    public LabelAlignment LabelAlignment
    {
        get => Val(Element, "lblAlgn") switch { "l" => LabelAlignment.Left, "r" => LabelAlignment.Right, _ => LabelAlignment.Center };
        set
        {
            Categorical();
            chart.Change(() => Set(Element, "lblAlgn", value switch { LabelAlignment.Left => "l", LabelAlignment.Right => "r", _ => "ctr" }, Axis));
        }
    }

    /// <summary>Whether categories of several lines of cells are drawn on so many levels, not as one label.</summary>
    public bool ShowsLevels
    {
        get => !Extended && !chart.Says(Element, "noMultiLvlLbl");
        set
        {
            Categorical();
            chart.Change(() => Set(Element, "noMultiLvlLbl", !value, Axis));
        }
    }

    /// <summary>Where the axis' title begins; null where the chart lays it out itself.</summary>
    public ChartPlace? TitlePlace
    {
        get => Chart.PlaceOf(Element.Element(C + "title"));
        set => Change("place for the titles", () => Chart.SetPlace(TitleElement(), Chart.Checked(value, false), Charts.ChartXml.Title));
    }

    static readonly string[] UnitPieces = ["layout", "tx", "spPr", "txPr", "extLst"];

    XElement UnitText() => UnitElement?.Element(Element.Name.Namespace + (Extended ? "unitsLabel" : "dispUnitsLbl")) ?? throw new InvalidOperationException("The axis does not name its unit.");

    /// <summary>The words somebody put at the axis in place of the name of its unit; null for this one.</summary>
    public string? DisplayUnitWords
    {
        get => Chart.WordsOf(UnitText());
        set
        {
            chart.Classic("words of one's own for a unit");
            chart.Change(() => Chart.SetWords(UnitText(), value, UnitPieces));
        }
    }

    /// <summary>How the letters of the word look that names the axis' unit.</summary>
    public ChartText DisplayUnitText => new(UnitText, c => chart.Change(c), UnitPieces);

    public ShapeLook DisplayUnitLook => new(UnitText, "spPr", c => chart.Change(c), 9525, UnitPieces);
}
