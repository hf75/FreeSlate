using System.Globalization;
using System.Text;

namespace FreeSlate.Mashup;

/// <summary>
/// Points, lines and areas, on the earth (<c>Geography</c>) or on a plane (<c>Geometry</c>), as records and as the texts
/// databases write for them: POINT(1.5 -2), POLYGON((0 0, 1 0, 1 1, 0 0)).
/// </summary>
static class GeographyLibrary
{
    /// <summary>What a point on the earth and one on a plane call their numbers, how far these may be from 0, and the system of coordinates that is left out where shapes are read and made.</summary>
    sealed record Space(string Across, string Up, int Usual, double MostAcross, double MostUp);

    // The limits are those SQL Server documents for longitude and latitude.
    static readonly Space Earth = new("Longitude", "Latitude", 4326, 15069, 90), Plane = new("X", "Y", 0, double.PositiveInfinity, double.PositiveInfinity);

    public static void Add(LibraryBuilder to)
    {
        foreach (var (group, space, names, shape) in new[] { ("Geography", Earth, "longitude, latitude", "[Kind = text, optional SRID = number, ...]"), ("Geometry", Plane, "x, y", "[Kind = text, ...]") })
        {
            to.Function(group + "Point.From",
                $"({names.Replace(",", " as Double.Type,")} as Double.Type, optional z as nullable number, optional m as nullable number, optional srid as nullable Int32.Type) as [Kind = text, {space.Across} = number, {space.Up} = number, optional Z = number, optional M = number, optional SRID = number]",
                c => Point(space, [.. c.Arguments[..4], Told(c[4], space)]));
            to.Function(group + ".FromWellKnownText", $"(input as nullable text) as nullable {shape}", c => c[0] is MText text ? new ShapeReader(text, space).Read() : MNull.Value);
            to.Function(group + ".ToWellKnownText", $"(input as nullable {shape}, optional omitSRID as nullable logical) as nullable text",
                c => c[0] is MRecord shape ? MText.Of(Written(shape, space, c.Logical(1))) : MNull.Value);
        }
    }

    /// <summary>A point: two numbers, then a height, a measure and the system of coordinates where they are told.</summary>
    static MRecord Point(Space space, params ReadOnlySpan<MValue> numbers)
    {
        var fields = new List<(string, MReference)> { ("Kind", MText.Of("POINT")), (space.Across, numbers[0]), (space.Up, numbers[1]) };
        for (var i = 2; i < numbers.Length; i++)
        {
            if (!numbers[i].IsNull)
                fields.Add((i switch { 2 => "Z", 3 => "M", _ => "SRID" }, numbers[i]));
        }
        return new MRecord([.. fields]);
    }

    /// <summary>Which field holds the parts of a shape, and what these are where the text does not name them; null for one of any kind.</summary>
    static (string Field, string? Part)? PartsOf(string kind) => kind switch
    {
        "LINESTRING" => ("Points", "POINT"),
        "POLYGON" => ("Rings", "LINESTRING"),
        "MULTIPOINT" => ("Components", "POINT"),
        "MULTILINESTRING" => ("Components", "LINESTRING"),
        "MULTIPOLYGON" => ("Components", "POLYGON"),
        "GEOMETRYCOLLECTION" => ("Components", null),
        _ => null,
    };

    /// <summary>How deep shapes may lie in one another.</summary>
    const int Deepest = 100;

    /// <summary>A system of coordinates where it is not the usual one.</summary>
    static MValue Told(MValue system, Space space) => system is MNumber number && number.Double == space.Usual ? MNull.Value : system;

    /// <summary>Reads a shape from its text.</summary>
    sealed class ShapeReader(MText source, Space space)
    {
        readonly string text = source.Text;
        int at;

        /// <summary>The system of coordinates, which every point is told and the whole shape.</summary>
        MValue system = MNull.Value;

        public MRecord Read()
        {
            if (Word() is { } first && first.Equals("SRID", StringComparison.OrdinalIgnoreCase))
            {
                Take('=');
                system = Told(Number(), space);
                Take(';');
            }
            else
                at = 0;
            // What stands behind the shape is not looked at (measured).
            return Shape(Word() ?? throw Wrong(), 0, true);
        }

        MException Wrong() => MException.Format("The text describes no point, line or area.", source);

        void Blanks()
        {
            while (at < text.Length && char.IsWhiteSpace(text[at]))
                at++;
        }

        bool Next(char c)
        {
            Blanks();
            if (at >= text.Length || text[at] != c)
                return false;
            at++;
            return true;
        }

        void Take(char c)
        {
            if (!Next(c))
                throw Wrong();
        }

        string? Word()
        {
            Blanks();
            var start = at;
            while (at < text.Length && char.IsAsciiLetter(text[at]))
                at++;
            return at > start ? text[start..at] : null;
        }

        MValue Number()
        {
            Blanks();
            var start = at;
            while (at < text.Length && (char.IsAsciiDigit(text[at]) || text[at] is '.' or 'e' or 'E' || text[at] is '+' or '-' && (at == start ? text[at] == '-' : text[at - 1] is 'e' or 'E')))
                at++;
            return double.TryParse(text.AsSpan(start, at - start), NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? MNumber.Of(number) : throw Wrong();
        }

        /// <summary>A shape behind the word for its kind.</summary>
        MRecord Shape(string word, int depth, bool outermost = false)
        {
            if (depth > Deepest)
                throw Wrong();
            var kind = word.ToUpperInvariant();
            if (kind == "FULLGLOBE" && space == Earth)
                return Made(kind, null, []);
            var place = at;
            var empty = Word() is { } next && next.Equals("EMPTY", StringComparison.OrdinalIgnoreCase);
            if (!empty)
                at = place;
            if (kind == "POINT")
            {
                if (empty)
                    return Point(space, MNumber.Of(double.NaN), MNumber.Of(double.NaN), MNull.Value, MNull.Value, system);
                Take('(');
                var point = Numbers();
                Take(')');
                return point;
            }
            var (field, part) = PartsOf(kind) ?? throw Wrong();
            var parts = new List<MRecord>();
            if (!empty)
            {
                Take('(');
                do
                {
                    // The points of a line stand there without brackets of their own, those of other shapes have some.
                    if (kind == "LINESTRING")
                        parts.Add(Numbers());
                    else
                        parts.Add(Shape(part ?? Word() ?? throw Wrong(), depth + 1));
                }
                while (Next(','));
                Take(')');
                if (kind == "LINESTRING" && parts.Count < 2 || kind == "POLYGON" && !parts.TrueForAll(IsRing))
                    throw Wrong();
            }
            return Made(kind, field, parts);

            // The outline of an area has four points or more and ends where it begins.
            bool IsRing(MRecord line)
            {
                var points = ((MList)line["Points"]).ToArray();
                return points is [MRecord one, .., MRecord last] && points.Length >= 4 && MOperators.Equal(one[1].Value, last[1].Value) && MOperators.Equal(one[2].Value, last[2].Value);
            }

            MRecord Made(string kind, string? field, List<MRecord> parts)
            {
                var fields = new List<(string, MReference)> { ("Kind", MText.Of(kind)) };
                if (field != null)
                    fields.Add((field, MList.Of([.. parts])));
                if (outermost && system is MNumber)
                    fields.Add(("SRID", system));
                return new MRecord([.. fields]);
            }
        }

        /// <summary>The numbers of a point.</summary>
        MRecord Numbers()
        {
            Span<MValue> numbers = [MNull.Value, MNull.Value, MNull.Value, MNull.Value, system];
            for (var i = 0; i < 4; i++)
            {
                Blanks();
                if (i >= 2 && (at >= text.Length || text[at] is ',' or ')'))
                    break;
                var place = at;
                if (i >= 2 && Word() is { } word && word.Equals("NULL", StringComparison.OrdinalIgnoreCase))
                    continue;
                at = place;
                numbers[i] = Number();
            }
            return Math.Abs(((MNumber)numbers[0]).Double) <= space.MostAcross && Math.Abs(((MNumber)numbers[1]).Double) <= space.MostUp ? Point(space, numbers) : throw Wrong();
        }
    }

    static MException NoShape(MRecord shape) => MException.Format("The record describes no point, line or area.", shape);

    static string Written(MRecord shape, Space space, bool omitSystem)
    {
        var text = new StringBuilder();
        if (!omitSystem && shape.Find("SRID") is MNumber system)
            text.Append("SRID=").Append(MWriter.NumberText(system)).Append(';');
        return Write(text, shape, space, true, 0) ? text.ToString() : throw NoShape(shape);
    }

    /// <summary>Writes a shape; false for a record that is none.</summary>
    static bool Write(StringBuilder text, MRecord shape, Space space, bool named, int depth)
    {
        if (depth > Deepest || shape.Find("Kind") is not MText word)
            return false;
        var kind = word.Text.ToUpperInvariant();
        if (kind == "FULLGLOBE" && space == Earth)
        {
            text.Append(kind);
            return true;
        }
        if (kind == "POINT")
        {
            if (shape.Find(space.Across) is not MNumber across || shape.Find(space.Up) is not MNumber up)
                return false;
            var empty = double.IsNaN(across.Double) && double.IsNaN(up.Double);
            text.Append(named ? empty ? "POINT EMPTY" : "POINT(" : "");
            if (empty)
                return true;
            text.Append(MWriter.NumberText(across)).Append(' ').Append(MWriter.NumberText(up));
            var (height, measure) = (shape.Find("Z") as MNumber, shape.Find("M") as MNumber);
            if (height != null || measure != null)
                text.Append(' ').Append(height == null ? "null" : MWriter.NumberText(height));
            if (measure != null)
                text.Append(' ').Append(MWriter.NumberText(measure));
            text.Append(named ? ")" : "");
            return true;
        }
        if (PartsOf(kind) is not var (field, part) || shape.Find(field) is not MList parts)
            return false;
        text.Append(named ? kind : "");
        var first = true;
        foreach (var item in parts.Values)
        {
            text.Append(first ? "(" : ", ");
            var brackets = kind == "MULTIPOINT";
            text.Append(brackets ? "(" : "");
            if (item is not MRecord inner || !Write(text, inner, space, part == null, depth + 1))
                return false;
            text.Append(brackets ? ")" : "");
            first = false;
        }
        text.Append(first ? " EMPTY" : ")");
        return true;
    }
}
