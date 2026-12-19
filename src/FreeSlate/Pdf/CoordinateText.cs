using System.Globalization;
using System.Text;

namespace FreeSlate.Pdf;

// The PDF entries accept geographic or projected CRS descriptions. Check
// their enclosing WKT1 and WKT2 grammar without resolving authority names,
// opening grids or running any coordinate transformations named in the file.
sealed class CoordinateText(string text)
{
    int position, remaining = 100_000;
    readonly HashSet<string> children = new(StringComparer.Ordinal);

    int? rootEpsg;
    public static bool Matches(byte[] source,bool projected,out int? authority)
    {
        authority=null;
        if (source.Length > 1_048_576) throw new NotSupportedException("PDF coordinate description size limit.");
        if (source.Length == 0 || !source.All(c => c is 9 or 10 or 13 or >= 32 and < 127)) return false;
        var parser = new CoordinateText(Encoding.ASCII.GetString(source));
        string root = parser.Identifier();
        if (!parser.Group(0) || parser.Next() != '\0') return false;
        authority=parser.rootEpsg;
        var keys = parser.children;
        bool basis = keys.Overlaps(["DATUM","GEODETICDATUM","ENSEMBLE"]);
        bool units = keys.Overlaps(["ANGLEUNIT","UNIT"]);
        bool baseCrs = keys.Overlaps(["BASEGEOGCRS","BASEGEODCRS","BASEGEOGRAPHICCRS","BASEGEODETICCRS"]);
        bool axes = keys.Contains("CS");
        return projected ? root switch
        {
            "PROJCS" => keys.Contains("GEOGCS") && keys.Contains("PROJECTION") && keys.Contains("UNIT"),
            "PROJCRS" or "PROJECTEDCRS" => baseCrs && keys.Overlaps(["CONVERSION","DERIVINGCONVERSION"]) && axes,
            _ => false
        } : root switch
        {
            "GEOGCS" => basis && units,
            "GEOGCRS" or "GEOGRAPHICCRS" or "GEODCRS" or "GEODETICCRS" => basis && axes,
            _ => false
        };
    }

    // Only the root ID (WKT2) or AUTHORITY (WKT1) identifies the complete
    // coordinate system. Nested IDs often identify an ellipsoid or a unit.
    bool Authority(int first,int last)
    {
        var group=text.AsSpan(first,last-first);
        int comma=group.IndexOf(',');
        if (comma<0 || !group[..comma].Trim().Equals("\"EPSG\"",StringComparison.OrdinalIgnoreCase)) return true;
        var code=group[(comma+1)..];
        int next=code.IndexOf(',');
        if (next>=0) code=code[..next];
        code=code.Trim();
        if (code is ['"', .., '"']) code=code[1..^1];
        if (!int.TryParse(code,NumberStyles.None,CultureInfo.InvariantCulture,out int id) || id<1 ||
            rootEpsg!=null && rootEpsg!=id) return false;
        rootEpsg=id;
        return true;
    }

    char Next()
    {
        while (position < text.Length && char.IsWhiteSpace(text[position])) position++;
        return position < text.Length ? text[position] : '\0';
    }

    string Identifier()
    {
        if (!char.IsAsciiLetter(Next())) return "";
        int start = position++;
        while (position < text.Length && (char.IsAsciiLetterOrDigit(text[position]) || text[position]=='_')) position++;
        return text[start..position].ToUpperInvariant();
    }

    bool Group(int depth)
    {
        if (depth > 48 || --remaining < 0) throw new NotSupportedException("PDF coordinate description complexity limit.");
        if (Next() is not ('[' or '(')) return false;
        char end = text[position++] == '[' ? ']' : ')';
        if (depth == 0 && Next() != '"') return false;
        while (true)
        {
            if (--remaining < 0) throw new NotSupportedException("PDF coordinate description complexity limit.");
            char first = Next();
            if (first == '"')
            {
                position++;
                while (true)
                {
                    if (position == text.Length) return false;
                    if (text[position++] != '"') continue;
                    if (position == text.Length || text[position] != '"') break;
                    position++;
                }
            }
            else if (char.IsAsciiLetter(first))
            {
                string key = Identifier();
                if (Next() is '[' or '(')
                {
                    if (depth == 0) children.Add(key);
                    int start=position+1;
                    if (!Group(depth+1)) return false;
                    if (depth==0 && key is "AUTHORITY" or "ID" && !Authority(start,position-1)) return false;
                }
                else if (depth == 0) return false;
            }
            else
            {
                int start = position;
                while (position < text.Length && text[position] is not (',' or ')' or ']') &&
                    !char.IsWhiteSpace(text[position])) position++;
                if (position == start) return false;
                var raw = text.AsSpan(start,position-start);
                if ((!double.TryParse(raw,NumberStyles.Float,CultureInfo.InvariantCulture,out double n) ||
                    !double.IsFinite(n)) && !DateTimeOffset.TryParse(raw,CultureInfo.InvariantCulture,
                        DateTimeStyles.None,out _)) return false;
            }
            char separator = Next();
            if (separator == end) { position++; return true; }
            if (separator != ',') return false;
            position++;
        }
    }
}
