using System.Text;
using FreeSlate.Mashup;

namespace XlsxCheck.Mashup;

/// <summary>
/// Statements of the language SQL as formulas, what Excel gets through no formula of (questions/m/qe-sql.txt has the others):
/// what the formula gives is held against what the statement says.
/// </summary>
sealed class MashupSqlSteps : SmallSteps
{
    public override string Name => "m-sql";

    public override void Run(string folder)
    {
        const string Tables = """[n = #table(type table [a = number, b = text], {{1, "x"}, {3, "y"}, {2, "x"}, {null, null}}), m = #table(type table [a = number, c = text], {{1, "q"}, {3, "r"}, {4, "s"}}), #"two words" = #table({"a b"}, {{1}})]""";

        string Written(string sql) => Value($"SqlExpression.ToExpression({MWriter.TextText(sql)}, {Tables})");

        string Of(string sql)
        {
            var written = Written(sql);
            return written.StartsWith("(environment)", StringComparison.Ordinal) ? Value($"let r = ({written})({Tables}) in Text.FromBinary(Json.FromValue(List.Combine({{{{Table.ColumnNames(r)}}, Table.ToRows(r)}})))") : written;
        }

        static string Value(string formula)
        {
            try
            {
                return ((MText)new MashupEngine().Evaluate(formula)).Text;
            }
            catch (MException error)
            {
                return $"{error.Reason}: {error.Message}";
            }
        }

        Is("having", """[["b","s"],["x",3],["y",3]]""", Of("select b, sum(a) as s from n group by b having sum(a) > 1"));
        Is("having something the query does not give", """[["b"],["x"]]""", Of("select b from n group by b having count(*) > 1"));
        Is("in order of something the query does not give", """[["b"],["x"],["y"],[null]]""", Of("select b from n group by b order by count(*) desc, b desc"));
        Is("in order of a value of the group", """[["b","s"],[null,null],["x",3],["y",3]]""", Of("select b, sum(a) as s from n group by b order by sum(a), b"));
        Is("a name of the result", """[["x"],[3],[2],[1],[null]]""", Of("select a as x from n order by x desc"));
        Is("the name before", """[["x"],[3],[2],[1],[null]]""", Of("select a as x from n order by a desc"));
        Is("between", """[["a"],[1],[2]]""", Of("select a from n where a between 1 and 2"));
        Is("not between", """[["a"],[3]]""", Of("select a from n where a not between 1 and 2"));
        Is("not in", """[["a"],[3],[null]]""", Of("select a from n where a not in (1, 2)"));
        Is("in a query", """[["a"],[1],[3]]""", Of("select a from n where a in (select a from m where c <> 's')"));
        Is("begins with", """[["b"],["x"],["x"]]""", Of("select b from n where b like 'x%'"));
        Is("like the whole", """[["b"],["y"]]""", Of("select b from n where b like 'y'"));
        Is("ends with and holds", """[["c"],["q"]]""", Of("select c from m where c like '%q' and c like '%q%'"));
        Is("other patterns", "Expression.Error: The statement is not understood: \"like\" takes a text with \"%\" at its ends only.", Of("select b from n where b like 'x_y'"));
        Is("one below the other", """[["a"],[1],[3],[2],[null],[1],[3],[4]]""", Of("select a from n union all select a from m"));
        Is("each once", """[["a"],[1],[2],[3],[4]]""", Of("select a from n where a > 0 union select a from m order by a"));
        Is("by their places", """[["a","t"],[4,"s"],[1,"x"]]""", Of("select a, c as t from m where a = 4 union all select a, b from n where a = 1"));
        Is("of different width", "Expression.Error: The statement is not understood: the queries put together have different numbers of columns.", Of("select a, b from n union select a from m"));
        Is("a query of others", """[["a"],[4]]""", Of("select t.a from (select a from n union all select a from m) as t where t.a > 3"));
        Is("each with each", "[[\"a\",\"c\"],[1,\"q\"],[1,\"r\"],[1,\"s\"]]", Of("select n.a, m.c from n cross join m where n.a = 1"));
        Is("everything and more", """[["a","b","d"],[1,"x",2],[3,"y",4],[2,"x",3],[null,null,null]]""", Of("select *, a + 1 as d from n"));
        Is("several cases", """[["k"],["one"],[null],["two"],[null]]""", Of("select case a when 1 then 'one' when 2 then 'two' end as k from n"));
        Is("nullif", """[["k"],[null],[3],[2],[null]]""", Of("select nullif(a, 1) as k from n"));
        Is("concat", """[["k"],["x-1"],["y-3"],["x-2"],[null]]""", Of("select concat(b, '-', cast(a as varchar)) as k from n"));
        Is("trim", """[["k"],["x"]]""", Of("select top (1) trim(' x ') as k from n"));
        Is("names in brackets", """[["c d"],[1]]""", Of("select [a b] as [c d] from [two words]"));
        Is("a name with an owner", """[["a"],[1],[3],[4]]""", Of("SELECT [m].[a] FROM [dbo].[m]"));
        Is("remarks", """[["a"],[1]]""", Of("select a -- one\r\nfrom n /* where a > 1 */ where a = 1"));
        Is("of all rows", """[["c","s"],[4,6]]""", Of("select count(*) as c, sum(a) as s from n"));
        Is("a value without a name", true, Of("select sum(a) from n") is var none && none.EndsWith(".1\"],[6]]", StringComparison.Ordinal));
        Is("the same each time", Written("select sum(a), a + 1 from n group by a + 1"), Written("select sum(a), a + 1 from n group by a + 1"));
        Is("signs keep what belongs together", """[["r","s","t"],[-1,1,3]]""", Of("select 1 - (3 - 1) as r, 7 % 3 * 1 as s, -(-1 - 2) as t"));
        Is("not", """[["a"],[1],[2]]""", Of("select a from n where not (a > 2 or a is null)"));

        // What is refused.
        foreach (var (what, sql) in new[]
        {
            ("nothing", ""), ("no query", "insert into n values (1)"), ("two queries", "select a from n; select a from n"), ("no end", "select 'a from n"), ("a function nobody knows", "select soundex(b) from n"),
            ("a condition that is none", "select a from n where"), ("a value of all rows in a condition", "select a from n where sum(a) > 1"), ("a column that is none of the group", "select a, b from n group by b"),
            ("a star in groups", "select * from n group by b"), ("exists", "select a from n where exists (select a from m)"), ("an outer join with more than equal columns", "select n.a from n left join m on n.a = m.a and n.a > 1"),
            ("a query without a name", "select a from (select a from n)"), ("a type nobody knows", "select cast(a as xml) as x from n"), ("a value of a value of all rows", "select sum(max(a)) as x from n"),
        })
            Is(what, true, Of(sql).StartsWith("Expression.Error: The statement is not understood: ", StringComparison.Ordinal));
        Is("a table there is none of", "Expression.Error: There is no table \"z\".", Of("select a from z"));
        foreach (var (what, sql) in new[]
        {
            ("brackets without end", $"select {new string('(', 100_000)}1"), ("signs without end", $"select {new StringBuilder().Insert(0, "- ", 100_000)}1"), ("a chain without end", $"select 1{new StringBuilder().Insert(0, " + 1", 100_000)}"),
            ("not without end", $"select a from n where {new StringBuilder().Insert(0, "not ", 100_000)}a = 1"), ("queries within queries", $"select a from {new StringBuilder().Insert(0, "(select a from ", 10_000)}n"),
        })
            Is(what, "Expression.Error: The statement is not understood: too much lies within each other.", Written(sql));

        // The firewall's keys are nobody's here.
        Is("the keys of the firewall end the run", "Formula.Firewall: \"Section1/A\" is no part of a query that was taken apart.", Value("try Value.Firewall(\"Section1/A\") otherwise \"a\""));
    }
}
