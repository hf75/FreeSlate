namespace FreeSlate.Xlsx.Calc;

/// <summary>
/// Values at times brought to equal steps, as the forecasts work on them: sorted by time, what falls on one step joined,
/// what is missing filled in. The step is found from the distances of the times the way Excel finds it.
/// </summary>
sealed class Timeline
{
    /// <summary>How much of the steps may be without a value (measured: 3 of 10 are filled in, 4 of 13 make #NUM!).</summary>
    const double MostMissing = 0.3;

    /// <summary>How far from a whole step a time may lie and still be taken for it (measured: .0009999 of a step is, .0010001 is not).</summary>
    const double Nearly = 1e-3;

    readonly double last;

    /// <summary>How many calendar months a step is, 0 for steps of one length.</summary>
    readonly int months;

    /// <summary>The day of the last time, whose number in the month every step of months begins with.</summary>
    readonly DateTime anchor;

    Timeline(double[] values, double step, double last, int months, DateTime anchor)
    {
        Values = values;
        Step = step;
        this.last = last;
        this.months = months;
        this.anchor = anchor;
    }

    /// <summary>The values, one for each step.</summary>
    public double[] Values { get; }

    /// <summary>The length of a step as Excel tells it: for months the most frequent one, though it counts by the calendar.</summary>
    public double Step { get; }

    /// <summary>
    /// The timeline of values and their times in any order; null where Excel finds none (#NUM!): where all times are
    /// one, no distance prevails or too much is missing.
    /// </summary>
    /// <param name="join">How values of one time are joined: 1 their average, 2 and 3 their number, 4 the highest, 5 the median, 6 the lowest, 7 their sum.</param>
    public static Timeline? Read(double[] values, double[] times, bool interpolate, int join)
    {
        var order = new int[times.Length];
        for (var i = 0; i < order.Length; i++)
            order[i] = i;
        Array.Sort(order, (i, j) => times[i] != times[j] ? times[i].CompareTo(times[j]) : i.CompareTo(j));
        var distances = new List<double>(order.Length - 1);
        for (var i = 1; i < order.Length; i++)
        {
            if (times[order[i]] > times[order[i - 1]])
                distances.Add(times[order[i]] - times[order[i - 1]]);
        }
        if (distances.Count == 0 || FindStep(distances) is not { } step)
            return null;
        var last = times[order[^1]];
        var months = Months(step, last, distances);
        var anchor = months > 0 ? Day(last) : default;
        var timeline = new Timeline([], step, last, months, anchor);
        // The steps are counted back from the last time, a time between two belonging to the later one from its middle on.
        var places = new int[order.Length];
        var count = 0;
        for (var i = 0; i < order.Length; i++)
        {
            var back = Math.Ceiling(-timeline.Exact(times[order[i]]) - 0.5);
            // More steps than could be filled in: no need to look further.
            if (!(back < 4.0 * order.Length))
                return null;
            places[i] = (int)Math.Max(back, 0);
            if (i == 0 || places[i] != places[i - 1])
                count++;
        }
        var length = places[0] + 1;
        if (length - count > MostMissing * length)
            return null;
        var filled = new double[length];
        var before = -1;
        for (int i = 0, next; i < order.Length; i = next)
        {
            next = i + 1;
            while (next < order.Length && places[next] == places[i])
                next++;
            var together = new double[next - i];
            for (var k = i; k < next; k++)
                together[k - i] = values[order[k]];
            var at = length - 1 - places[i];
            filled[at] = Joined(together, join);
            // What is missing lies on the line between its neighbours, or is 0.
            for (var k = before + 1; interpolate && k < at; k++)
                filled[k] = filled[before] + (filled[at] - filled[before]) * (k - before) / (at - before);
            before = at;
        }
        return new Timeline(filled, step, last, months, anchor);
    }

    static double Joined(double[] values, int join)
    {
        if (join is 2 or 3)
            return values.Length;
        if (values.Length == 1)
            return values[0];
        if (join == 5)
        {
            Array.Sort(values);
            return values.Length % 2 == 1 ? values[values.Length / 2] : (values[values.Length / 2 - 1] + values[values.Length / 2]) / 2;
        }
        var result = values[0];
        for (var i = 1; i < values.Length; i++)
            result = join switch { 4 => Math.Max(result, values[i]), 6 => Math.Min(result, values[i]), _ => result + values[i] };
        return join == 1 ? result / values.Length : result;
    }

    /// <summary>
    /// The step behind the distances of the times; null where there is none. Excel sorts them into bins from the smallest
    /// up, each 4 % of the smallest wide at most. A bin that holds more than 85 % of them, or all but one, decides; else
    /// the bin around whose lower edge most distances lie within a tenth of it, of several such the fullest, of these the
    /// lowest. The step is the bin's distance where all of it are one, else its lower edge. Where no more than half of the
    /// distances lie near it there is none. (Held against some 2,300 timelines, of which 2 are different.)
    /// </summary>
    static double? FindStep(List<double> distances)
    {
        var (least, most) = (double.MaxValue, 0.0);
        foreach (var distance in distances)
            (least, most) = (Math.Min(least, distance), Math.Max(most, distance));
        var spread = most - least;
        if (spread == 0)
            return least;
        var bins = Math.Floor(spread / least / 0.04) + 1;
        if (!double.IsFinite(bins))
            return null;
        var width = spread / bins;
        // The bins that hold any, by their numbers, with how many and the first of them in time.
        var held = new SortedDictionary<double, (int Count, double First, bool Same)>();
        foreach (var distance in distances)
        {
            var bin = Math.Floor((distance - least) / width);
            held[bin] = held.TryGetValue(bin, out var had)
                ? (had.Count + 1, had.First, had.Same && Math.Abs(distance - had.First) <= 1e-6 * had.First)
                : (1, distance, true);
        }
        double Edge(double bin) => least + width * bin;
        double StepOf(double bin) => held.TryGetValue(bin, out var own) && own.Same ? own.First : Edge(bin);
        foreach (var (bin, own) in held)
        {
            if (own.Count > 0.85 * distances.Count || own.Count >= distances.Count - 1 && distances.Count > 2)
                return StepOf(bin);
        }
        var numbers = held.Keys.ToArray();
        var before = new int[numbers.Length + 1];
        for (var i = 0; i < numbers.Length; i++)
            before[i + 1] = before[i] + held[numbers[i]].Count;
        // How many distances lie in bins whose edge is within a tenth of a bin's; with a spread under 12 % all do.
        int Near(double bin)
        {
            if (bins <= 3)
                return distances.Count;
            var edge = Edge(bin);
            var (first, end) = (0, numbers.Length);
            while (first < numbers.Length && Math.Abs(Edge(numbers[first]) - edge) > 0.1 * edge && Edge(numbers[first]) < edge)
                first++;
            while (end > first && Math.Abs(Edge(numbers[end - 1]) - edge) > 0.1 * edge)
                end--;
            return before[end] - before[first];
        }
        // An empty bin may win too. The number grows from bin to bin only where a further one comes near, so those are the ones to look at.
        var (best, near, full) = (0.0, -1, 0);
        void Look(double bin)
        {
            if (bin < 0 || bin > bins)
                return;
            var (n, own) = (Near(bin), held.TryGetValue(bin, out var h) ? h.Count : 0);
            if (n > near || n == near && (own > full || own == full && bin < best))
                (best, near, full) = (bin, n, own);
        }
        foreach (var bin in numbers)
        {
            Look(bin);
            var enters = Math.Ceiling((Edge(bin) / 1.1 - least) / width);
            Look(enters - 1);
            Look(enters);
            Look(enters + 1);
        }
        return near > 0.5 * distances.Count ? StepOf(best) : null;
    }

    /// <summary>
    /// How many calendar months a step of days is where the times go by the calendar, 0 where they do not: a step of the
    /// length of a month, a quarter, half a year or whole years, and times that all have one day of the month (31 days
    /// from 1 July to 1 August and to 1 September are months) or distances that vary as the lengths of months do.
    /// Measured: 30 and 31 days mixed are months, 31 and 32 or 28 and 29 are days, as are 61, 122 or 153; which mixtures
    /// with 28 days count is known less exactly.
    /// </summary>
    static int Months(double step, double last, List<double> distances)
    {
        if (last is not (> -600000 and < 2900000))
            return 0;
        var years = Math.Round(step / 365.25);
        // The shortest and longest that has to be among the distances where they are no fixed length.
        var (months, shortest, longest) = step switch
        {
            >= 28 and < 31.5 => (1, 29, 31),
            >= 89.5 and < 92.5 => (3, 90, 92),
            >= 179 and < 185 => (6, 181, 185),
            _ when years is >= 1 and <= 100 && step - years * 365.25 is var off && (years == 1 ? off is > -3.5 and < 2 : off is > -5 and < 3.8) => ((int)years * 12, 0.0, double.MaxValue),
            _ => (0, 0, 0),
        };
        if (months == 0)
            return 0;
        // Back from the last time: whether every distance leads to the same day of an earlier month, and how many fit.
        var (time, sameDay) = (last, true);
        var (day, atEnd) = (Day(last).Day, IsMonthEnd(last));
        var (within, shorter) = (false, 0);
        for (var i = distances.Count - 1; i >= 0; i--)
        {
            time -= distances[i];
            sameDay &= time > -600000 && (Day(time).Day == day || atEnd && IsMonthEnd(time));
            within |= distances[i] >= shortest && distances[i] < longest;
            if (distances[i] < shortest)
                shorter++;
        }
        if (sameDay)
            return months;
        var even = distances.TrueForAll(d => Math.Abs(d - step) <= 1e-5 * step);
        return !even && within && 4 * shorter < distances.Count && step >= shortest ? months : 0;
    }

    /// <summary>The day of a number, counted from 30 December 1899 on.</summary>
    static DateTime Day(double time) => new DateTime(1899, 12, 30).AddDays(Math.Floor(time));

    static bool IsMonthEnd(double time) => Day(time).AddDays(1).Day == 1;

    /// <summary>The time a number of steps of months after the last one: its day's number in the month, counted on into the next where the month is shorter.</summary>
    double TimeAfter(int steps)
    {
        var month = anchor.Year * 12 + anchor.Month - 1 + steps * months;
        return (new DateTime(month / 12, month % 12 + 1, 1) - new DateTime(1899, 12, 30)).TotalDays + anchor.Day - 1 + (last - Math.Floor(last));
    }

    double Exact(double time)
    {
        if (months == 0)
            return (time - last) / Step;
        // Whole steps, and what is left in parts of the step it lies in.
        if (!(Math.Abs(time - last) < 2900000) || time is < -600000 or > 2900000)
            return (time - last) / Step;
        var steps = (int)Math.Floor((time - last) / (30.436875 * months)) - 1;
        while (TimeAfter(steps + 1) <= time)
            steps++;
        while (TimeAfter(steps) > time)
            steps--;
        var begin = TimeAfter(steps);
        return steps + (time - begin) / (TimeAfter(steps + 1) - begin);
    }

    /// <summary>The time of a step, counted from the last one: less than 0 for those before it.</summary>
    public double TimeOf(int steps) => months > 0 ? TimeAfter(steps) : last + steps * Step;

    /// <summary>How many steps a time lies behind the last one, less than 0 for one before it; one that is nearly a whole number of steps away is that.</summary>
    public double StepsTo(double time)
    {
        var steps = Exact(time);
        var whole = Math.Round(steps);
        return Math.Abs(steps - whole) < Nearly ? whole : steps;
    }

    /// <summary>Whether a forecast can be asked for so many steps behind the last time: no further back than less than one step before the first one, and no further ahead than can be counted.</summary>
    public bool Reaches(double steps) => steps > -Values.Length && steps < int.MaxValue;
}
