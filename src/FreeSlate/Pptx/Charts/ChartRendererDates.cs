using FreeSlate.Text;

namespace FreeSlate.Pptx.Charts;

/// <summary>The labels of axes of dates (see <see cref="DateAxis"/>).</summary>
public sealed partial class ChartRenderer
{
    /// <summary>Tells an axis which dates it counts, if its categories are some.</summary>
    void TakeDates(AxisLayout layout, ChartSeries? named)
    {
        if (layout.Groups.Select(g => g.TimeUnit).FirstOrDefault(u => u != null) is not { } counted || named?.CategoryNumbers.FirstOrDefault() is not { } first)
            return;
        var unit = DateAxis.Named(counted);
        layout.Dates = Calendars[layout.Axis.Id] = new DateAxis(DateTime.FromOADate(first + (model.Date1904 ? ChartModel.From1904 : 0)), layout.Categories, unit)
        {
            Said = DateAxis.Read(layout.Axis.Element, "major", unit),
            SaidMinor = DateAxis.Read(layout.Axis.Element, "minor", unit),
        };
        layout.WidestDate = NumberFormat.Format(DateAxis.Widest, layout.Axis.OwnFormat ?? named.CategoryFormatCode, culture);
    }

    /// <summary>Fits the names of categories in space, where a rule for dates or names of a single level does so; else false.</summary>
    bool FitNames3D(AxisLayout layout, double length, double most, bool? below = null)
    {
        if (layout.Dates != null)
            FitDates(layout, length, most, below);
        else if (NamesAt(layout))
            FitNames(layout, length, most, below);
        else
            return false;
        return true;
    }

    /// <summary>
    /// Finds which dates stand at an axis and how: as close as they have room for a line of letters and a fifth of one, or for the
    /// widest word of the first of them if that is narrower. Below columns they are level where that word has room for itself and
    /// a fifth more, and are then broken into lines where they are wider; else they are turned by 45° or 90°. The first counts
    /// whatever the others are, so that they may run into one another (measured in Excel on 5,400 axes of 4 to 9,000 days, with
    /// eleven formats and letters of 8 to 18 pt, on 2,000 of months and years and 970 with labels turned or steps said by hand;
    /// the same in PowerPoint and Word: docx/local/da-*, pptx/local/da-*, xlsx/print/c-dates).
    /// </summary>
    /// <param name="length">The length of the axis before the labels take room at its ends.</param>
    /// <param name="most">How far the labels may reach from the axis without their gap.</param>
    /// <param name="below">Whether they stand below or above the axis, not beside it; null where its direction says it.</param>
    void FitDates(AxisLayout layout, double length, double most, bool? below = null)
    {
        var (dates, style, line, across) = (layout.Dates!, layout.Style, LineHeight(layout.Style), below ?? layout.Axis.Horizontal);
        if (!Classic)
            most = double.MaxValue;
        var (first, word) = (Width(layout.Names[0], style), Word(layout.Names[0], style));
        var hand = HandTurn(layout);
        var angle = Math.Abs(hand ?? 0) * Math.PI / 180;
        // The shares of a label's width that lead away from the axis and along it.
        var (away, along) = across ? (Math.Abs(Math.Sin(angle)), Math.Abs(Math.Cos(angle))) : (Math.Abs(Math.Cos(angle)), Math.Abs(Math.Sin(angle)));
        if (dates.Said == null)
        {
            var apart = 1.2 * (hand == null && across ? Math.Min(word, line) : away < 1e-6 ? word : Math.Min(line / away, first * along + line * away));
            dates.Major = dates.Fitting(length, Word(layout.WidestDate, style) * along + line * away, apart, slanted: away > 1e-6 && along > 1e-6);
        }
        layout.Rotation = hand ?? (across ? dates.Turn(length, 1.2 * word, 1.2 * TurnedNeed([layout.Names[0]], style, Math.Sqrt(0.5), Math.Sqrt(0.5), most)) : 0);
        (away, along) = across && hand == null && layout.Rotation != 0 ? layout.Rotation == -90 ? (1, 0) : (Math.Sqrt(0.5), Math.Sqrt(0.5)) : (away, along);

        var shown = dates.Places(dates.Major, layout.Categories - 1).ToHashSet();
        var room = length / shown.Count;
        layout.Cut.Clear();
        layout.Labels = layout.Names.Select((name, i) =>
        {
            if (!shown.Contains(i))
                return "";
            // A level one stays whole where one of its words has no room.
            var (limit, lines) = away >= 1e-6 ? ((most - line * along) / away, along < 1e-6 ? LabelRows(style, room) : 1)
                : Word(name, style) <= room ? (room, LabelRows(style, most)) : (double.MaxValue, 1);
            var (label, cut) = Broken(name, style, Math.Max(1, limit), (int)Math.Clamp(lines, 1, 1000));
            if (cut)
                layout.Cut.Add(i);
            return label;
        }).ToList();
        layout.MaxLabelWidth = shown.Max(i => LabelWidth(layout, i));
        if (Classic)
            layout.NameStep = 1;
    }

    /// <summary>
    /// The lines and marks of an axis without labels: at every single one of the units its labels would tell, however close they are
    /// (measured on 11 axes of 20 to 8,000 days: xlsx/print/c-dates).
    /// </summary>
    static void FitBareDates(AxisLayout layout, double length) =>
        layout.Dates!.Major = new(1, layout.Dates.Telling(length, layout.Axis.Horizontal ? Word(layout.WidestDate, layout.Style) : LineHeight(layout.Style)));

    /// <summary>The width of the widest word of a name.</summary>
    static double Word(string name, TextStyle style) => name.Split(' ', '\n').Max(word => Width(word, style));
}
