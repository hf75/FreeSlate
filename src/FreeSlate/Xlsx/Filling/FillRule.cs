using System.Text;

namespace FreeSlate.Xlsx.Filling;

/// <summary>A step of a rule: what it adds to the text it makes of a row.</summary>
abstract class RuleStep
{
    /// <summary>Adds the step's text for a row; false where the row has nothing like it.</summary>
    public abstract bool Add(SourceText[] row, StringBuilder into);
}

/// <summary>The same text for every row.</summary>
sealed class ConstantStep(string text) : RuleStep
{
    public string Text { get; } = text;

    public override bool Add(SourceText[] row, StringBuilder into)
    {
        into.Append(Text);
        return true;
    }

    public override string ToString() => $"\"{Text}\"";
}

/// <summary>
/// A part of a column's text. Every way to name its two ends that fits the examples is kept, the most natural first: where a row has no
/// second comma, the next way is tried, as Excel does.
/// </summary>
sealed class PartStep(int column, LetterCase letters, List<(Place Place, double Cost)> starts, List<(Place Place, double Cost)> ends, Weights weights) : RuleStep
{
    public override bool Add(SourceText[] row, StringBuilder into)
    {
        var source = row[column];
        var (best, from, to) = (double.MaxValue, 0, 0);
        foreach (var (first, cost) in starts)
        {
            if (cost - weights.MostGain >= best)
                break;
            var start = first.In(source);
            if (start < 0)
                continue;
            foreach (var (last, more) in ends)
            {
                if (cost + more - weights.MostGain >= best)
                    break;
                var end = last.In(source, start);
                if (end < start || cost + more - weights.Gain(first, last) is var sum && sum >= best)
                    continue;
                (best, from, to) = (sum, start, end);
            }
        }
        if (best == double.MaxValue)
            return false;
        into.Append(LetterCases.Change(source.Text, letters), from, to - from);
        return true;
    }

    public override string ToString() => $"part({column}, {letters}, {string.Join(" | ", starts.Take(4).Select(s => s.Place))} .. {string.Join(" | ", ends.Take(4).Select(s => s.Place))})";
}

/// <summary>All runs of a kind in a column's text one after the other, each with a text behind it ("J.S."); or all but the last ("J. P. " before the last name).</summary>
sealed class ListStep(int column, LetterCase letters, RunKind kind, string behind, bool reversed, bool butLast) : RuleStep
{
    public override bool Add(SourceText[] row, StringBuilder into)
    {
        var source = row[column];
        var runs = source.Runs(kind);
        if (runs.Length == 0)
            return false;
        var text = LetterCases.Change(source.Text, letters);
        var count = runs.Length - (butLast ? 1 : 0);
        for (var i = 0; i < count; i++)
        {
            var (start, end) = runs[reversed ? count - 1 - i : i];
            into.Append(text, start, end - start).Append(behind);
        }
        return true;
    }

    public override string ToString() => $"list({column}, {letters}, {kind}, \"{behind}\"{(reversed ? ", reversed" : "")}{(butLast ? ", but the last" : "")})";
}

/// <summary>What Flash Fill has learned: steps whose texts together are the text of a row.</summary>
sealed class FillRule(List<RuleStep> steps, double cost)
{
    /// <summary>How far-fetched the rule is.</summary>
    public double Cost { get; } = cost;

    /// <summary>The longest text a cell holds.</summary>
    const int Longest = 32767;

    /// <summary>What the rule makes of a row, or null where it does not fit it.</summary>
    public string? Apply(SourceText[] row)
    {
        var text = new StringBuilder();
        foreach (var step in steps)
        {
            if (!step.Add(row, text) || text.Length > Longest)
                return null;
        }
        return text.ToString();
    }

    public override string ToString() => string.Join(" + ", steps);
}
