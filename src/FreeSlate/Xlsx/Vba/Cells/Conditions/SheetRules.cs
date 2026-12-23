namespace FreeSlate.Xlsx.Vba;

/// <summary>The rules of a sheet's conditional formats as macros hold them, in the order they are looked at.</summary>
sealed class SheetRules(Worksheet sheet)
{
    readonly HeldList<ConditionalFormat> rules = new(sheet, s => s.ConditionalRules,
        (a, b) => a.Priority == b.Priority && Alike(a.Rule, b.Rule), (a, b) => Alike(a.Rule, b.Rule), (a, b) => a.Priority == b.Priority && a.Rule.Kind == b.Rule.Kind);

    public IReadOnlyList<Held<ConditionalFormat>> All => rules.All;

    /// <summary>The rule a macro holds; null when the sheet has it no more.</summary>
    public ConditionalFormat? Of(Held<ConditionalFormat> rule) => rules.Of(rule);

    /// <summary>Gives cells a rule, behind all others.</summary>
    public Held<ConditionalFormat> Add(IReadOnlyList<RangeRef> cells, ConditionalRule rule)
    {
        // What was there is known again before the new one comes.
        _ = All;
        sheet.AddConditionalFormat(cells, rule, false);
        return All[^1];
    }

    /// <summary>Puts another rule in the place of one.</summary>
    public void Replace(Held<ConditionalFormat> one, ConditionalRule rule) => rules.Change(one, now => sheet.ReplaceConditionalFormat(now, rule));

    /// <summary>Gives a rule other cells.</summary>
    public void Give(Held<ConditionalFormat> one, string cells) => rules.Change(one, now => sheet.SetConditionalRanges(now, cells));

    /// <summary>Gives a rule a number in the order; the others from that number on count one more.</summary>
    public void Move(Held<ConditionalFormat> one, int priority)
    {
        // Those known before the change: asked for afterwards, they would be looked for by their old numbers.
        var known = All;
        rules.Change(one, now => sheet.MoveConditionalFormat(now, priority, true), () =>
        {
            foreach (var other in known.Where(o => o != one && o.Now!.Priority >= priority))
                other.Now = other.Now! with { Priority = other.Now.Priority + 1 };
        });
    }

    public void Remove(Held<ConditionalFormat> one) => rules.Change(one, now =>
    {
        sheet.RemoveConditionalFormat(now);
        return null;
    });

    static bool Alike(ConditionalRule a, ConditionalRule b)
    {
        if (a.Kind != b.Kind || !a.Colors.SequenceEqual(b.Colors) || a with { Colors = b.Colors, Icons = null } != b with { Icons = null })
            return false;
        return (a.Icons, b.Icons) switch
        {
            (null, null) => true,
            ({ } one, { } other) => one.Thresholds.SequenceEqual(other.Thresholds) && one.Picks.SequenceEqual(other.Picks) && one with { Thresholds = other.Thresholds, Picks = other.Picks } == other,
            _ => false,
        };
    }
}
