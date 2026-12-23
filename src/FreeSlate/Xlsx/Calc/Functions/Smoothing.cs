using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Calc;

// Forecasts by exponential smoothing with an additive error, an additive trend and additive seasons, the model
// Microsoft names for these functions (AAA). The recurrences are the published ones; how Excel finds the step of the
// times (Timeline), where it begins, which parameters it tries and how it judges them (SmoothingModel) and how it finds
// the length of the seasons (SeasonFinder) was taken apart from its answers to some 25,000 small series.
static partial class Functions
{
    /// <summary>The longest season Excel takes: the hours of a leap year (measured: 8784 is taken, 8785 is #NUM!).</summary>
    internal const int LongestSeason = 8784;

    static void RegisterSmoothing()
    {
        Set("FORECAST.ETS", static (ref Args a) =>
        {
            var target = a.Number(0);
            if (!Smooth(ref a, 1, 3, 4, out var timeline, out var model))
                return a.Failure;
            var steps = timeline.StepsTo(target);
            return timeline.Reaches(steps) ? Final(model.Forecast(steps)) : Value.BadNumber;
        });
        Set("FORECAST.ETS.CONFINT", static (ref Args a) =>
        {
            var target = a.Number(0);
            var confidence = a.Has(3) ? a.Number(3) : 0.95;
            // A share no interval has is judged with the other choices, before the points are counted (measured: 1 with a single point is #NUM!, not #DIV/0!).
            if (!Smooth(ref a, 1, 4, 5, out var timeline, out var model, confidence >= 0 && confidence < 1))
                return a.Failure;
            // No interval for the last point itself nor a whole step and more before it; between the last two points there is none to see
            // (measured: #NUM! for 0, -1 and -1.25 steps, 0 for -0.25 and -0.75).
            var steps = timeline.StepsTo(target);
            if (steps == 0 || steps <= -1 || !timeline.Reaches(steps))
                return Value.BadNumber;
            return steps < 0 || confidence == 0 ? Value.Of(0) : Final(SpecialMath.NormalQuantile((1 + confidence) / 2) * model.Deviation(steps));
        });
        Set("FORECAST.ETS.SEASONALITY", static (ref Args a) =>
            ReadTimeline(ref a, 0, 2, out var timeline) ? Value.Of(SeasonFinder.Find(timeline.Values)) : a.Failure);
        Set("FORECAST.ETS.STAT", static (ref Args a) =>
        {
            var statistic = a.Number(2);
            if (!Smooth(ref a, 0, 3, 4, out var timeline, out var model))
                return a.Failure;
            return statistic switch
            {
                1 => Value.Of(model.Alpha),
                2 => Value.Of(model.Beta),
                3 => Value.Of(model.Gamma),
                4 => Final(model.ScaledError),
                5 => Final(model.PercentageError),
                6 => Final(model.AbsoluteError),
                7 => Final(model.SquareError),
                8 => Final(timeline.Step),
                _ => Value.BadNumber,
            };
        });
    }

    /// <summary>The values and times from an argument on, the length of the season given or found, and the model fitted to them.</summary>
    static bool Smooth(ref Args a, int values, int season, int completion, out Timeline timeline, out SmoothingModel model, bool allowed = true)
    {
        (timeline, model) = (null!, null!);
        // Left out or left empty, the season is found; 1 asks for the same, 0 is no season.
        var length = a.Has(season) ? a.Number(season) : 1;
        if (!ReadTimeline(ref a, values, completion, out timeline, length, allowed))
            return false;
        model = new SmoothingModel(timeline.Values, length == 1 ? SeasonFinder.Find(timeline.Values) : (int)length);
        return true;
    }

    /// <summary>
    /// The values and their times as numbers at equal steps. Every argument is read before any is judged, the counts
    /// are held against each other before the choices (measured: with a text for the season #VALUE! comes before the
    /// #N/A of the counts, that before the #NUM! of a season of -1, and that before an error among the values and the
    /// #DIV/0! of no points at all).
    /// </summary>
    static bool ReadTimeline(ref Args a, int values, int completion, out Timeline timeline, double season = 1, bool allowed = true)
    {
        timeline = null!;
        var (fill, join) = (a.Has(completion) ? a.Number(completion) : 1, a.Has(completion + 1) ? a.Number(completion + 1) : 1);
        for (var i = values; i < values + 2; i++)
        {
            if (a[i].IsError)
                a.Fail(a[i]);
            else if (!a.Has(i))
                a.Fail(Value.BadValue);
        }
        if (a.Failed)
            return false;
        if (!a.E.ToArray(a[values], out var ys, out var failure) || !a.E.ToArray(a[values + 1], out var ts, out failure))
            return !a.Fail(failure).IsError;
        if (ys.Count != ts.Count)
            return !a.Fail(Value.NA).IsError;
        if (!allowed || season != Math.Floor(season) || season is < 0 or > LongestSeason || fill is not (0 or 1) || join != Math.Floor(join) || join is < 1 or > 7)
            return !a.Fail(Value.BadNumber).IsError;
        // A pair with a text, a logical value or an empty cell on either side counts for nothing, headings too.
        var (y, t) = (new List<double>(), new List<double>());
        for (long i = 0; i < ys.Count; i++)
        {
            var p = ys.At(i);
            var q = ts.At(i);
            if (p.IsError || q.IsError)
                return !a.Fail(p.IsError ? p : q).IsError;
            if (!p.IsNumber || !q.IsNumber)
                continue;
            y.Add(p.Number);
            t.Add(q.Number);
        }
        if (y.Count < 2)
            return !a.Fail(Value.DivisionByZero).IsError;
        if (Timeline.Read([.. y], [.. t], fill == 1, (int)join) is not { } read)
            return !a.Fail(Value.BadNumber).IsError;
        timeline = read;
        return true;
    }
}
