namespace FreeSlate.Pdf;

sealed partial class FlowDocument
{
    /// <summary>17.13.6. The names of the paragraphs to which links in the document lead.</summary>
    internal readonly Dictionary<FlowPassage,string> Goals = new(ReferenceEqualityComparer.Instance);
    readonly Dictionary<PdfTarget,string?> goals = [];

    /// <summary>What the letters of most links look like that differ from the others: their color, and whether there is a line below them.</summary>
    internal (uint Color,bool Below)? Linked { get; private set; }

    /// <summary>The name of the paragraph to which a link leads. None if it leads somewhere else.</summary>
    internal string? Goal(PdfTarget target) => goals.GetValueOrDefault(target);

    void FindGoals()
    {
        FlowPassage[] passages = [.. Passages];
        var links = passages.Concat(Marginal).Concat(Noted).SelectMany(p => p.Pieces.SelectMany(e => e.Text.Runs.Select(r => (Passage:p,Run:r)))).Where(r => r.Run.Look.Target != null).ToArray();
        PdfPageTarget[] pictures = [.. Drawings(Sections.SelectMany(s => s.Items.Concat(new[] { s.First, s.Even, s.Usual }.OfType<Margins>().SelectMany(m => m.Above.Items.Concat(m.Below.Items))))).Select(f => f.Target).OfType<PdfPageTarget>()];
        if (links.Length == 0 && pictures.Length == 0) return;
        var listed = Contents.SelectMany(c => c.Entries.Keys).ToHashSet<FlowPassage>(ReferenceEqualityComparer.Instance);
        Linked = links.Where(l => !listed.Contains(l.Passage) && (l.Run.Look.Below || l.Run.Look.Color != l.Passage.Look.Color || l.Run.Look.Color != Normal.Look.Color)).GroupBy(l => (l.Run.Look.Color,l.Run.Look.Below))
            .MaxBy(g => g.Sum(l => l.Run.End-l.Run.Start))?.Key;
        var notes = Noted.ToHashSet<FlowPassage>(ReferenceEqualityComparer.Instance);
        var places = passages.Concat(notes).Where(p => p.First.Flat).ToLookup(p => p.Sheet.Number);
        foreach (var (passage,wanted) in links.Select(l => ((FlowPassage?)l.Passage,l.Run.Look.Target)).Concat(pictures.Select(p => ((FlowPassage?)null,(PdfTarget?)p))))
        {
            if (wanted is not PdfPageTarget { View: var view } target || goals.ContainsKey(target)) continue;
            double y = view.Rectangle?.Top ?? (view.Mode is "XYZ" or "FitH" or "FitBH" ? view.Y : null) ?? 0, x = view.Rectangle?.Left ?? (view.Mode is "XYZ" ? view.X : null) ?? 0;
            // The first line below the place. What ends to the left of it stands in another column.
            var goal = places[view.Page].MinBy(p => (p.First.First-y is var down && down > -2 ? down : 1000-down)+(p.Box.R < x-2 ? 500 : 0));
            // The signs of notes lead to them by themselves.
            if (goal == null || notes.Contains(goal))
            {
                goals[target] = null;
                continue;
            }
            // Names like those that programs give, which do not show up among the bookmarks.
            if (!Goals.TryGetValue(goal,out string? name)) Goals[goal] = name = (passage != null && listed.Contains(passage) ? "_Toc" : "_Ref")+(200000000+Goals.Count+1);
            goals[target] = name;
        }
    }
}
