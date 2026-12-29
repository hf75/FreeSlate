using System.Text;

namespace FreeSlate.Odf;

// The names a statement has in it, without working it out.
sealed partial class OdfStatement
{
    /// <summary>The names in a statement: those in quotation marks as they stand, others and all words in capitals.</summary>
    public static HashSet<string> Names(string statement)
    {
        try
        {
            return [.. Pieces(statement).Where(p => p.Kind is PieceKind.Name or PieceKind.Word).Select(p => p.Text)];
        }
        catch (FormatException)
        {
            return [];
        }
    }

    /// <summary>Whether a statement has parts LibreOffice makes something of before a database sees them: braces, parameters.</summary>
    public static bool IsPeculiar(string statement)
    {
        try
        {
            return Pieces(statement).Exists(p => p.Kind == PieceKind.Parameter || p is { Kind: PieceKind.Sign, Text: "{" or "?" });
        }
        catch (FormatException)
        {
            return true;
        }
    }

    /// <summary>A statement, a condition or an order with other names for some of the tables it names; the same text where it names none of them.</summary>
    /// <param name="called">What a table of a name is called now; null for one that keeps its name.</param>
    public static string Renamed(string statement, Func<string, string?> called)
    {
        List<Piece> pieces;
        try
        {
            pieces = Pieces(statement);
        }
        catch (FormatException)
        {
            return statement;
        }
        bool IsName(int i) => i >= 0 && i < pieces.Count && (pieces[i].Kind == PieceKind.Name || pieces[i].Kind == PieceKind.Word && !IsKeyword(pieces[i].Text));
        bool IsPoint(int i) => i >= 0 && i < pieces.Count && pieces[i] is { Kind: PieceKind.Sign, Text: "." };
        // Tables stand behind FROM and JOIN, and behind a comma after these, each with another name of its own perhaps; brackets begin such a list anew.
        var (tables, others, within) = (new List<int>(), new HashSet<string>(StringComparer.Ordinal), new Stack<(bool Asks, bool Lists, bool Wants)>());
        var (asks, lists, wants) = (false, false, false);
        for (var i = 0; i < pieces.Count; i++)
        {
            var piece = pieces[i];
            if (piece.Kind == PieceKind.Sign)
            {
                switch (piece.Text)
                {
                    case "(":
                        within.Push((asks, lists, wants));
                        (asks, lists) = (wants, wants);
                        break;
                    case ")" when within.Count > 0:
                        (asks, lists, wants) = within.Pop();
                        // What stood in the brackets was the table.
                        if (wants)
                            (wants, i) = (false, Other(i));
                        break;
                    case ",":
                        wants = lists;
                        break;
                }
                continue;
            }
            if (wants && IsName(i))
            {
                while (IsPoint(i + 1) && IsName(i + 2))
                    i += 2;
                tables.Add(i);
                wants = false;
                i = Other(i);
                continue;
            }
            if (piece.Kind != PieceKind.Word)
                continue;
            switch (piece.Text)
            {
                case "SELECT":
                    (asks, lists, wants) = (true, false, false);
                    break;
                case "FROM" when asks && !(i > 0 && pieces[i - 1] is { Kind: PieceKind.Word, Text: "DISTINCT" }):
                case "JOIN" when asks:
                    (lists, wants) = (true, true);
                    break;
                case "WHERE" or "GROUP" or "HAVING" or "ORDER" or "UNION" or "EXCEPT" or "MINUS" or "INTERSECT" or "ON" or "LIMIT":
                    // After the condition of a join a comma goes on with the list.
                    (lists, wants) = (piece.Text == "ON" && lists, false);
                    break;
            }
        }
        // The other name a table has in the statement, with AS or without.
        int Other(int i)
        {
            var at = i + 1 < pieces.Count && pieces[i + 1] is { Kind: PieceKind.Word, Text: "AS" } ? i + 2 : i + 1;
            if (!IsName(at))
                return i;
            others.Add(pieces[at].Text);
            return at;
        }
        var changes = tables.Where(t => called(pieces[t].Text) != null).ToHashSet();
        for (var i = 0; i < pieces.Count; i++)
        {
            // Before a point a table is named by its own name where it has no other.
            if (IsName(i) && IsPoint(i + 1) && !others.Contains(pieces[i].Text) && called(pieces[i].Text) != null)
                changes.Add(i);
        }
        if (changes.Count == 0)
            return statement;
        var (made, from) = (new StringBuilder(), 0);
        foreach (var i in changes.Order())
        {
            made.Append(statement, from, pieces[i].Place - from).Append(NameText(called(pieces[i].Text)!));
            from = pieces[i].End;
        }
        return made.Append(statement, from, statement.Length - from).ToString();
    }

    /// <summary>The words that stand behind a table and are no other name of it.</summary>
    static bool IsKeyword(string word) => word is "AS" or "ON" or "USING" or "JOIN" or "INNER" or "LEFT" or "RIGHT" or "FULL" or "OUTER" or "CROSS" or "NATURAL" or "WHERE" or "GROUP" or "HAVING" or "ORDER" or "UNION" or "EXCEPT"
        or "MINUS" or "INTERSECT" or "LIMIT" or "OFFSET" or "FETCH" or "ROWS" or "FOR" or "SELECT" or "FROM" or "OJ" or "PLAN" or "WITH" or "AND" or "OR" or "NOT" or "LATERAL";
}
