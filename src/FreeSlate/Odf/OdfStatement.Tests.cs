using FreeSlate.Xlsx.Databases;

namespace FreeSlate.Odf;

/// <summary>What a condition asks of one column: tests of which any or all must hold.</summary>
/// <param name="Column">The column's name.</param>
/// <param name="Tests">Each a sign (=, &lt;&gt;, &lt;, &lt;=, &gt;, &gt;=, LIKE, NOT LIKE) with a value; = with null asks for nothing, &lt;&gt; with null for anything.</param>
/// <param name="Any">Whether one of the tests is enough.</param>
sealed record OdfColumnTest(string Column, IReadOnlyList<(string Sign, object? Value)> Tests, bool Any);

// The conditions and orders a table is shown by, as far as columns can say them one by one.
sealed partial class OdfStatement
{
    /// <summary>A condition as tests of single columns that must all hold; null for one that says more than that, or can not be read.</summary>
    public static List<OdfColumnTest>? Tests(string condition)
    {
        var tests = new List<OdfColumnTest>();
        try
        {
            var parts = new List<Node>();
            void Split(Node node)
            {
                if (node is Pair { Sign: "AND" } both)
                {
                    Split(both.Left);
                    Split(both.Right);
                }
                else
                    parts.Add(node);
            }
            Split(Condition(condition));
            foreach (var part in parts)
            {
                var alternatives = new List<OdfColumnTest>();
                bool Either(Node node) => node is Pair { Sign: "OR" } either ? Either(either.Left) && Either(either.Right) : Test(node) is { } test && Add(test);
                bool Add(OdfColumnTest test)
                {
                    alternatives.Add(test);
                    return true;
                }
                if (!Either(part) || alternatives.Exists(a => a.Column != alternatives[0].Column))
                    return null;
                if (alternatives.Count > 1 && alternatives.Exists(a => a.Tests.Count > 1 && !a.Any))
                    return null;
                tests.Add(alternatives.Count == 1 ? alternatives[0] : new(alternatives[0].Column, [.. alternatives.SelectMany(a => a.Tests)], true));
            }
        }
        catch (FormatException)
        {
            return null;
        }
        // Two things said of one column stand together.
        for (var i = 0; i < tests.Count; i++)
        {
            for (var k = tests.Count - 1; k > i; k--)
            {
                if (tests[k].Column != tests[i].Column)
                    continue;
                if (tests[i].Any && tests[i].Tests.Count > 1 || tests[k].Any && tests[k].Tests.Count > 1)
                    return null;
                tests[i] = tests[i] with { Tests = [.. tests[i].Tests, .. tests[k].Tests], Any = false };
                tests.RemoveAt(k);
            }
        }
        return tests;
    }

    static OdfColumnTest? Test(Node node)
    {
        static object? Said(Node of) => of switch { Constant constant => constant.Value, Signed { Sign: "-", Of: Constant { Value: decimal number } } => -number, _ => null };
        static bool IsSaid(Node of) => of is Constant { Value: not null } or Signed { Sign: "-", Of: Constant { Value: decimal } };
        switch (node)
        {
            case Pair { Sign: "=" or "<>" or "<" or "<=" or ">" or ">=", Left: Named left } pair when IsSaid(pair.Right):
                return new(left.Name, [(pair.Sign, Said(pair.Right))], false);
            case Pair { Sign: "=" or "<>" or "<" or "<=" or ">" or ">=", Right: Named right } pair when IsSaid(pair.Left):
                return new(right.Name, [(pair.Sign switch { "<" => ">", "<=" => ">=", ">" => "<", ">=" => "<=", _ => pair.Sign }, Said(pair.Left))], false);
            case Being { What: "NULL", Of: Named empty } being:
                return new(empty.Name, [(being.Not ? "<>" : "=", null)], false);
            case Between { Of: Named between, Not: false } both when IsSaid(both.From) && IsSaid(both.To):
                return new(between.Name, [(">=", Said(both.From)), ("<=", Said(both.To))], false);
            case Among { Of: Named among, Not: false, List: { Count: > 0 } list } when list.TrueForAll(IsSaid):
                return new(among.Name, [.. list.Select(l => ("=", Said(l)))], true);
            case Like { Of: Named like, Pattern: Constant { Value: string }, Escape: null } pattern:
                return new(like.Name, [(pattern.Not ? "NOT LIKE" : "LIKE", Said(pattern.Pattern))], false);
            default:
                return null;
        }
    }

    /// <summary>What rows are ordered by, as columns; null for an order by anything else, or one that can not be read.</summary>
    public static List<(string Column, bool Descending)>? Keys(string orders)
    {
        try
        {
            var keys = Ordering(orders);
            return keys.TrueForAll(k => k.Of is Named) ? keys.ConvertAll(k => (((Named)k.Of).Name, k.Descending)) : null;
        }
        catch (FormatException)
        {
            return null;
        }
    }

    /// <summary>A name as statements have it.</summary>
    public static string NameText(string name) => '"' + name.Replace("\"", "\"\"", StringComparison.Ordinal) + '"';

    /// <summary>A value as statements have it.</summary>
    public static string ValueText(object? value) => value switch
    {
        null => "NULL",
        bool logical => logical ? "TRUE" : "FALSE",
        decimal number => number.ToString(System.Globalization.CultureInfo.InvariantCulture),
        double real => real.ToString("R", System.Globalization.CultureInfo.InvariantCulture),
        DateTime moment => moment.TimeOfDay == TimeSpan.Zero ? "{d '" + moment.ToString("yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture) + "'}" : "{ts '" + moment.ToString("yyyy-MM-dd HH:mm:ss.FFFFFF", System.Globalization.CultureInfo.InvariantCulture) + "'}",
        TimeSpan time => "{t '" + time.ToString("hh\\:mm\\:ss", System.Globalization.CultureInfo.InvariantCulture) + "'}",
        byte[] bytes => "X'" + Convert.ToHexStringLower(bytes) + "'",
        _ => "'" + ((string)value).Replace("'", "''", StringComparison.Ordinal) + "'",
    };
}
