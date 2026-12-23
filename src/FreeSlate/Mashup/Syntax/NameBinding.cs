namespace FreeSlate.Mashup.Syntax;

/// <summary>What the names in an expression or a section mean: a step, field, parameter or member of the same text, or something from outside.</summary>
sealed class NameBinding
{
    /// <summary>Names one place gives to the expressions in it.</summary>
    /// <param name="Parent">The place around it.</param>
    /// <param name="Names">The names; one without a node is the _ of an each.</param>
    /// <param name="Current">The one whose own expression is being read: it sees its own name only behind an @.</param>
    sealed record Scope(Scope? Parent, Dictionary<string, NameNode?> Names, NameNode? Current = null);

    readonly Dictionary<MashupNode, NameNode> definitions = new(ReferenceEqualityComparer.Instance);
    readonly List<NameExpression> free = [];

    NameBinding()
    {
    }

    public static NameBinding Of(MashupNode root)
    {
        var binding = new NameBinding();
        binding.Walk(root, null);
        return binding;
    }

    /// <summary>The names that nothing in the text gives a meaning, in its order.</summary>
    public IReadOnlyList<NameExpression> Free => free;

    /// <summary>The place that gives a name its meaning; null for one from outside.</summary>
    public NameNode? DefinitionOf(MashupNode use) => definitions.GetValueOrDefault(use);

    /// <summary>All places that use a name, in the order of the text.</summary>
    public IEnumerable<MashupNode> UsesOf(NameNode definition) => definitions.Where(d => ReferenceEquals(d.Value, definition)).Select(d => d.Key).OrderBy(n => n.Start);

    void Walk(MashupNode node, Scope? scope)
    {
        if (DeepStack.IsLow)
        {
            DeepStack.Go(() =>
            {
                WalkHere(node, scope);
                return true;
            }, () => new InvalidOperationException("The expressions are nested too deeply."));
        }
        else
            WalkHere(node, scope);
    }

    void WalkHere(MashupNode node, Scope? scope)
    {
        switch (node)
        {
            case NameExpression name:
                for (var place = scope; place != null; place = place.Parent)
                {
                    if (!place.Names.TryGetValue(name.Name, out var definition) || !name.IsInclusive && definition != null && ReferenceEquals(definition, place.Current))
                        continue;
                    if (definition != null)
                        definitions[name] = definition;
                    return;
                }
                free.Add(name);
                return;
            case SectionNameExpression member:
            {
                // The members of the section stand outermost.
                var place = scope;
                while (place?.Parent != null)
                    place = place.Parent;
                if (sectionName == member.Section.Name && place != null && place.Names.TryGetValue(member.Member.Name, out var definition) && definition != null)
                    definitions[member] = definition;
                return;
            }
            case LetExpression let:
                Named(let.Steps, scope, out var steps);
                Walk(let.Result, steps);
                return;
            case RecordExpression record:
                Named(record.Fields, scope, out _);
                return;
            case FunctionExpression function:
                Walk(function.Body, new Scope(scope, Names(function.Parameters.Select(p => p.Name))));
                return;
            case EachExpression each:
                Walk(each.Body, new Scope(scope, new(StringComparer.Ordinal) { ["_"] = null }));
                return;
            case SectionNode section:
            {
                sectionName = section.Name?.Name;
                var members = new Scope(null, Names(section.Members.Select(m => m.Name)));
                foreach (var member in section.Members)
                {
                    if (member.Attributes != null)
                        Walk(member.Attributes, null);
                    Walk(member.Value, members with { Current = member.Name });
                }
                return;
            }
        }
        foreach (var child in node.Children)
            Walk(child, scope);
    }

    string? sectionName;

    void Named(IReadOnlyList<NamedExpression> parts, Scope? scope, out Scope inner)
    {
        inner = new Scope(scope, Names(parts.Select(p => p.Name)));
        foreach (var part in parts)
            Walk(part.Value, inner with { Current = part.Name });
    }

    static Dictionary<string, NameNode?> Names(IEnumerable<NameNode> nodes)
    {
        var names = new Dictionary<string, NameNode?>(StringComparer.Ordinal);
        foreach (var node in nodes)
            names.TryAdd(node.Name, node);
        return names;
    }
}
