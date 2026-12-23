using System.Globalization;
using FreeSlate.Xlsx.Model.Dax;

namespace FreeSlate.Xlsx.Model.Mdx;

// What stands behind members, levels, hierarchies and sets: x.Children, x.Lag(1), x.Name.
sealed partial class Evaluator
{
    delegate Vector Property(Evaluator e, Vector of, Node?[]? arguments, Place[] at);

    static readonly Dictionary<string, Property> Properties = Behind();

    static Dictionary<string, Property> Behind()
    {
        var all = new Dictionary<string, Property>(StringComparer.OrdinalIgnoreCase);

        // ---- Sets of members
        Set("Members", (e, of, _) => of.Member != null || of.Tuple != null || of.IsValue ? throw NotOf("Members") : e.MembersOf(of, false));
        Set("AllMembers", (e, of, _) => of.Member != null || of.Tuple != null || of.IsValue ? throw NotOf("AllMembers") : e.MembersOf(of, true));
        Set("Children", (_, of, at) => ToMember(of, at) is { } member ? TupleSet.Of(member.Hierarchy, member.Children) : TupleSet.Empty);
        Set("Siblings", (_, of, at) => ToMember(of, at) is { } member ? TupleSet.Of(member.Hierarchy, Siblings(member)) : TupleSet.Empty);

        // ---- Members
        all["CurrentMember"] = (_, of, _, at) => Each(at, false, [of], (i, a) => Result.Of(at[i].Cell.Current(ToHierarchy(a[0]))));
        Member("DefaultMember", (e, of, _) => ToHierarchy(of) is { IsMeasures: false } hierarchy ? hierarchy.All : e.cube.NoMeasure);
        Member("Parent", (_, of, at) => ToMember(of, at)?.Parent);
        Member("FirstChild", (_, of, at) => ToMember(of, at) is { } member && member.Children is { Length: > 0 } children ? children[0] : null);
        Member("LastChild", (_, of, at) => ToMember(of, at) is { } member && member.Children is { Length: > 0 } children ? children[^1] : null);
        Member("FirstSibling", (_, of, at) => ToMember(of, at) is { } member ? Siblings(member)[0] : null);
        Member("LastSibling", (_, of, at) => ToMember(of, at) is { } member ? Siblings(member)[^1] : null);
        Member("NextMember", (_, of, at) => Beside(ToMember(of, at), 1));
        Member("PrevMember", (_, of, at) => Beside(ToMember(of, at), -1));
        Member("DataMember", (_, of, at) => ToMember(of, at));
        Member("UnknownMember", (_, of, at) => ToMember(of, at) is { Hierarchy: { IsMeasures: false } hierarchy } && hierarchy.At(hierarchy.Levels.Length - 1) is [.., var last] && last.Value.IsBlank ? last.Above(1) : null);
        Moving("Lag", -1);
        Moving("Lead", 1);

        // ---- Levels and hierarchies
        all["Level"] = (_, of, _, at) => Each(at, true, [of], (i, a) => ToMember(a[0], at[i]) is { } member ? Result.Of(member.Level) : Result.None);
        all["Hierarchy"] = (_, of, _, at) => Each(at, true, [of], (_, a) => Result.Of(ToHierarchy(a[0])));
        // The dimension of a member, a level or a hierarchy is called like the hierarchy (measured).
        all["Dimension"] = (_, of, _, at) => of.IsFixed && of[0].Dimension != null ? of : Each(at, true, [of], (_, a) => Result.Of(ToHierarchy(a[0])));
        all["Levels"] = (e, of, arguments, at) =>
        {
            var hierarchy = ToHierarchy(of[0]);
            if (arguments is not [{ } which])
                return Vector.Same(Result.Of(hierarchy.Levels));
            return Each(at, true, [e.Values(which, at)], (_, a) =>
            {
                var level = a[0].Value.Kind == ModelValue.TextKind ? Array.Find(hierarchy.Levels, l => Cube.Same(l.Name, a[0].Value.Text)) : e.ToCount(a[0]) is >= 0 and var depth && depth < hierarchy.Levels.Length ? hierarchy.Levels[depth] : null;
                return level == null ? throw new MdxException($"The hierarchy {hierarchy.UniqueName} has no such level.") : Result.Of(level);
            });
        };
        all["Ordinal"] = (_, of, _, at) => Each(at, true, [of], (_, a) => Result.Of(ModelValue.Of((long)(a[0].Level ?? throw NotOf("Ordinal")).Depth)));

        // ---- What they are called
        Text("Name", (e, of, at) => NameOf(of, at));
        Text("UniqueName", (e, of, at) => UniqueNameOf(of, at));
        Text("Member_Unique_Name", (e, of, at) => ToMember(of, at)?.UniqueName);
        Text("Member_Name", (e, of, at) => ToMember(of, at)?.Name);
        Text("Member_Caption", (e, of, at) => ToMember(of, at)?.Caption);
        Text("Caption", (e, of, at) => ToMember(of, at)?.Caption);
        Text("Member_Key", (e, of, at) => ToMember(of, at) is { } member ? Notation.KeyProperty(member) : null);
        all["Member_Value"] = (_, of, _, at) => Each(at, true, [of], (i, a) => ToMember(a[0], at[i]) is { } member ? Result.Of(Notation.Value(member)) : Result.Blank);
        all["MemberValue"] = all["Member_Value"];
        all["Properties"] = (e, of, arguments, at) =>
        {
            if (arguments is not [{ } name, ..] || arguments.Length > 2 || arguments.Length == 2 && Word(arguments, 1) != "TYPED")
                throw new MdxException("Properties needs the name of a property.");
            return Each(at, true, [of, e.Values(name, at)], (i, a) =>
            {
                var member = ToMember(a[0], at[i]);
                var property = Notation.Property(a[1].Value.Kind == ModelValue.TextKind ? a[1].Value.Text : "") ?? throw new MdxException($"There is no property {a[1].Value}.");
                if (member == null)
                    return Result.Blank;
                return Result.Of(arguments.Length == 2 && property is MemberProperty.Value or MemberProperty.Key or MemberProperty.KeyOfFirst ? Notation.Value(member) : ModelValue.Of(Notation.Text(member, property)));
            });
        };

        // ---- Sets and tuples
        all["Count"] = (e, of, arguments, at) => arguments is { Length: > 0 } ? throw NotOf("Count") : Each(at, true, [of], (i, a) => Result.Of(ModelValue.Of((long)e.CountOf(a[0], at[i]))));
        all["Item"] = Item;
        all["Value"] = (e, of, _, at) => e.Values(of, at);
        all["Current"] = (_, _, _, _) => throw new MdxException("Current needs the name of a set before it.");
        all["CurrentOrdinal"] = all["Current"];
        return all;

        void Set(string name, Func<Evaluator, Result, Place, TupleSet> make) => all[name] = (e, of, arguments, at) =>
        {
            var set = Each(at, true, [of], (i, a) => Result.Of(e.Shown(make(e, a[0], at[i]))));
            // [set].Members(0) counts in the set.
            return arguments == null ? set : Item(e, set, arguments, at);
        };

        void Member(string name, Func<Evaluator, Result, Place, Member?> make) => all[name] = (e, of, arguments, at) =>
            arguments is { Length: > 0 } ? throw NotOf(name) : Each(at, true, [of], (i, a) => Result.Of(make(e, a[0], at[i])));

        void Moving(string name, int direction) => all[name] = (e, of, arguments, at) => arguments is not [{ } by] ? throw NotOf(name)
            : Each(at, true, [of, e.Values(by, at)], (i, a) => Result.Of(Beside(ToMember(a[0], at[i]), (long)direction * e.ToCount(a[1]))));

        void Text(string name, Func<Evaluator, Result, Place, string?> make) => all[name] = (e, of, arguments, at) =>
            arguments is { Length: > 0 } ? throw NotOf(name) : Each(at, true, [of], (i, a) => make(e, a[0], at[i]) is { } text ? Result.Of(ModelValue.Of(text)) : Result.Blank);
    }

    static MdxException NotOf(string name) => new($"{name} cannot stand here.");

    /// <summary>x.Item(2) and x(2): the member of a tuple or the tuple of a set by its number, counted from 0, or by the unique names of its members.</summary>
    static Vector Item(Evaluator e, Vector of, Node?[]? arguments, Place[] at)
    {
        if (arguments is not { Length: > 0 } || Array.IndexOf(arguments, null) >= 0)
            throw new MdxException("Item needs a number or a name.");
        return Each(at, true, [of, .. arguments.Select(a => e.Values(a!, at))], (i, a) =>
        {
            if (a[0].Level != null || a[0].Dimension != null || a[0].IsValue && !a[0].IsBlank)
                throw NotOf("Item");
            var number = a.Length == 2 && a[1].Value.Kind != ModelValue.TextKind ? e.ToCount(a[1]) : -1;
            if (a[0].Set is not { } set)
            {
                // Of a member it is the member itself, whatever the number (measured); of a tuple the member there.
                if (a[0].Tuple is not { } tuple)
                    return number == 0 ? Result.Of(ToMember(a[0], at[i])) : number > 0 ? Result.None : throw NotOf("Item");
                return number < 0 ? throw NotOf("Item") : number < tuple.Length ? Result.Of(tuple[number]) : Result.None;
            }
            if (number < 0 && a[1].Value.Kind == ModelValue.TextKind)
            {
                for (var t = 0; t < set.Count && number < 0; t++)
                {
                    var tuple = set[t];
                    var fits = tuple.Length == a.Length - 1 || a.Length == 2;
                    for (var m = 0; fits && m < a.Length - 1; m++)
                        fits = Cube.Same(a.Length == 2 && tuple.Length > 1 ? UniqueNameOf(tuple) : tuple[m].UniqueName, a[m + 1].Value.Text);
                    if (fits)
                        number = t;
                }
            }
            if (number < 0 || number >= set.Count)
                return Result.None;
            return set.Width == 1 ? Result.Of(set[number][0]) : Result.Of(set[number].ToArray());
        });
    }

    /// <summary>The members of a hierarchy or a level, and behind them those of the query where these are wanted.</summary>
    TupleSet MembersOf(in Result of, bool withCalculated)
    {
        var level = of.Level;
        var hierarchy = ToHierarchy(of);
        var members = level == null ? hierarchy.Members : level.Members;
        // The measures of a model are all calculated, and those Members leaves out (measured: {}).
        if (!withCalculated)
            return TupleSet.Of(hierarchy, hierarchy.IsMeasures ? [] : members);
        return TupleSet.Of(hierarchy, [.. members, .. calculated.Where(m => m.Hierarchy == hierarchy && (level == null || hierarchy.IsMeasures || m.Depth == level.Depth))]);
    }

    int CountOf(in Result of, in Place at)
    {
        if (of.Levels is { } levels)
            return levels.Length;
        if (of.Set is { } set)
            return set.Count;
        if (of.Level is { } level)
            return level.Members.Length;
        if (of.IsValue && !of.IsBlank)
            throw NotOf("Count");
        return ToTuple(of, at)?.Length ?? 0;
    }

    /// <summary>The members with the same parent, itself among them.</summary>
    static ReadOnlySpan<Member> Siblings(Member member)
    {
        if (member.Hierarchy.IsMeasures)
            return member.Hierarchy.Members is { Length: > 0 } all && Array.IndexOf(all, member) >= 0 ? all : new[] { member };
        return member.Parent == null || member.Calculated != null ? new[] { member } : member.Parent.Children;
    }

    /// <summary>The member of the same level some places on.</summary>
    static Member? Beside(Member? member, long by)
    {
        if (member == null || by == 0)
            return member;
        if (member.Calculated != null)
            return null;
        var level = member.Hierarchy.IsMeasures ? member.Hierarchy.Members : member.Hierarchy.At(member.Depth);
        var place = member.Hierarchy.IsMeasures ? Array.IndexOf(level, member) : member.Place;
        if (place < 0)
            return null;
        var there = place + by;
        return there >= 0 && there < level.Length ? level[there] : null;
    }

    static string? NameOf(in Result of, in Place at) => of.Dimension?.Name ?? of.Hierarchy?.Name ?? of.Level?.Name ?? ToMember(of, at)?.Name;

    static string? UniqueNameOf(in Result of, in Place at) => of.Dimension?.UniqueName ?? of.Hierarchy?.UniqueName ?? of.Level?.UniqueName
        ?? (of.Tuple is { Length: > 1 } tuple ? UniqueNameOf(tuple) : ToMember(of, at)?.UniqueName);

    /// <summary>A member by its unique name, a tuple by those of its members in parentheses.</summary>
    static string UniqueNameOf(ReadOnlySpan<Member> tuple)
    {
        if (tuple.Length == 1)
            return tuple[0].UniqueName;
        var names = new string[tuple.Length];
        for (var i = 0; i < names.Length; i++)
            names[i] = tuple[i].UniqueName;
        return $"({string.Join(',', names)})";
    }
}

/// <summary>What a member can be asked for by name: x.Properties("LEVEL_NUMBER"), DIMENSION PROPERTIES, CUBEMEMBERPROPERTY.</summary>
enum MemberProperty
{
    Caption,
    Name,
    UniqueName,
    Key,
    KeyOfFirst,
    Value,
    Type,
    LevelNumber,
    LevelName,
    Hierarchy,
    Dimension,
    Parent,
    ParentLevel,
    ParentCount,
    Children,
    Description,
    Cube,
}

/// <summary>Members written as texts.</summary>
static class Notation
{
    static readonly Dictionary<string, MemberProperty> names = new(StringComparer.OrdinalIgnoreCase)
    {
        ["MEMBER_CAPTION"] = MemberProperty.Caption,
        ["Caption"] = MemberProperty.Caption,
        ["MEMBER_NAME"] = MemberProperty.Name,
        ["Name"] = MemberProperty.Name,
        ["MEMBER_UNIQUE_NAME"] = MemberProperty.UniqueName,
        ["MEMBER_KEY"] = MemberProperty.Key,
        ["KEY"] = MemberProperty.Key,
        ["KEY0"] = MemberProperty.KeyOfFirst,
        ["MEMBER_VALUE"] = MemberProperty.Value,
        ["MEMBER_TYPE"] = MemberProperty.Type,
        ["LEVEL_NUMBER"] = MemberProperty.LevelNumber,
        ["LEVEL_UNIQUE_NAME"] = MemberProperty.LevelName,
        ["HIERARCHY_UNIQUE_NAME"] = MemberProperty.Hierarchy,
        ["DIMENSION_UNIQUE_NAME"] = MemberProperty.Dimension,
        ["PARENT_UNIQUE_NAME"] = MemberProperty.Parent,
        ["PARENT_LEVEL"] = MemberProperty.ParentLevel,
        ["PARENT_COUNT"] = MemberProperty.ParentCount,
        ["CHILDREN_CARDINALITY"] = MemberProperty.Children,
        ["DESCRIPTION"] = MemberProperty.Description,
        ["CUBE_NAME"] = MemberProperty.Cube,
    };

    public static MemberProperty? Property(string name) => names.TryGetValue(name, out var property) ? property : null;

    /// <summary>The value a member stands for: that of its column with its type, for others their name; nothing for blanks.</summary>
    public static ModelValue Value(Member member) => member.Value;

    /// <summary>The key of a member as a text, in the notation of the American language whatever the model's is (measured: "2.5", "1/5/2023", "True"); null for blanks.</summary>
    public static string? KeyProperty(Member member)
    {
        if (!member.IsValue)
            return member.IsAll ? "0" : member.Name;
        var value = member.Value;
        return value.IsBlank ? null : DaxFormat.Show(value, "", Culture.EnUS);
    }

    /// <summary>What a member says for a property, as a text (measured).</summary>
    public static string Text(Member member, MemberProperty property)
    {
        var level = member.Hierarchy.IsMeasures ? member.Hierarchy.Levels[0] : member.Level;
        return property switch
        {
            MemberProperty.Caption => member.Caption ?? "",
            MemberProperty.Name => member.Name,
            MemberProperty.UniqueName => member.UniqueName,
            MemberProperty.Key or MemberProperty.KeyOfFirst => member.IsAll ? "0" : member.IsValue && member.Value.IsBlank ? "" : member.Name,
            MemberProperty.Value => member.IsValue && member.Value.IsBlank ? "" : member.Name,
            MemberProperty.Type => member.Calculated != null || member.Hierarchy.IsMeasures ? "4" : member.IsAll ? "2" : "1",
            MemberProperty.LevelNumber => Digits(member.Hierarchy.IsMeasures ? 0 : member.Depth),
            MemberProperty.LevelName => level.UniqueName,
            MemberProperty.Hierarchy => member.Hierarchy.UniqueName,
            MemberProperty.Dimension => member.Hierarchy.Dimension.UniqueName,
            MemberProperty.Parent => member.Parent?.UniqueName ?? "",
            MemberProperty.ParentLevel => Digits(Math.Max(0, member.Depth - 1)),
            MemberProperty.ParentCount => member.Parent == null ? "0" : "1",
            MemberProperty.Children => Digits(member.Children.Length),
            MemberProperty.Cube => Cube.Name,
            _ => "",
        };

        static string Digits(int number) => number.ToString(CultureInfo.InvariantCulture);
    }
}
