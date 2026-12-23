using FreeSlate.Mashup.Syntax;

namespace FreeSlate.Mashup;

/// <summary>The sections a run knows, and what their members are worth: each is worked out when somebody asks for it first.</summary>
sealed class Sections(MashupEngine engine)
{
    /// <summary>A section: its members by name, in the order of its text.</summary>
    sealed class Section(string name, MashupSection written, Dictionary<string, MReference> members)
    {
        public readonly string Name = name;
        public readonly MashupSection Written = written;
        public readonly Dictionary<string, MReference> Members = members;

        MRecord? record;

        /// <summary>All members, shared or not (<c>#sections[Section1]</c>).</summary>
        public MRecord Record => record ??= new MRecord(MKeys.Unique([.. Members.Keys]), [.. Members.Values], null);
    }

    readonly Dictionary<string, Section> sections = new(StringComparer.Ordinal);

    /// <summary>The members all formulas may use by their names alone. One that several sections share is an error for whoever uses it.</summary>
    readonly Dictionary<string, MReference> shared = new(StringComparer.Ordinal);

    public void Load(MashupSection section)
    {
        var members = new Dictionary<string, MReference>(StringComparer.Ordinal);
        var (text, name) = (section.Text, section.Name);
        if (!sections.TryAdd(name, new Section(name, section, members)))
            throw new InvalidOperationException($"There is a section \"{name}\" already.");
        foreach (var member in section.Root.Members)
        {
            var own = member.Name.Name;
            var value = MDelayed.Of(() => Value(member));
            members.Add(own, value);
            if (member.IsShared && !shared.TryAdd(own, value))
                shared[own] = MDelayed.Failed(MException.Expression($"Several sections share a member \"{own}\"."));
        }

        // A member sees the others of its section, and itself behind an @; without one its own name means what all see,
        // which is the member too if it is shared (measured with a function that calls itself so).
        MValue Value(SectionMember member)
        {
            try
            {
                return engine.EvaluateMember(member.Value, text, (name, inclusive) => (inclusive || name != member.Name.Name) && members.TryGetValue(name, out var found) ? found : engine.Named(name));
            }
            catch (MashupSyntaxException wrong)
            {
                throw Errors.Of(wrong);
            }
        }
    }

    /// <summary>The members all formulas may use, in a record.</summary>
    public MRecord SharedRecord => new(MKeys.Unique([.. shared.Keys]), [.. shared.Values], null);

    /// <summary>What a name means that no section around it has: a member another section shares; null for none.</summary>
    public MReference? Find(string name) => shared.GetValueOrDefault(name);

    /// <summary>A member by the name of its section and its own (<c>Section1!Orders</c>); null for none.</summary>
    public MReference? Find(string section, string member) => sections.TryGetValue(section, out var found) ? found.Members.GetValueOrDefault(member) : null;

    MRecord? record;

    /// <summary>All sections, each a record of its members (<c>#sections</c>).</summary>
    public MRecord Record => record ??= new MRecord(MKeys.Unique([.. sections.Keys]), [.. sections.Values.Select(s => MDelayed.Of(() => s.Record))], null);
}
