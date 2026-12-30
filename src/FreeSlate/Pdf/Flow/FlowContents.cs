using System.Text.RegularExpressions;

namespace FreeSlate.Pdf;

/// <summary>17.16.5.68. Paragraphs that say on which pages the headings of the document stand.</summary>
sealed class FlowContents
{
    /// <summary>The entries with their levels, from one.</summary>
    internal readonly Dictionary<FlowPassage,int> Entries = new(ReferenceEqualityComparer.Instance);
    internal FlowPassage First = null!, Last = null!;
    /// <summary>The headings as they stand in the text, with the levels of their entries.</summary>
    internal readonly Dictionary<FlowPassage,int> Headings = new(ReferenceEqualityComparer.Instance);
}

sealed partial class FlowDocument
{
    internal readonly List<FlowContents> Contents = [];

    // What stands before the leader dots, a tab and the number of a page; null if the text does not end like this.
    static string? Paged(string text)
    {
        int tab = text.LastIndexOf('\t');
        if (tab <= 0) return null;
        string number = text[(tab+1)..].Trim();
        if (number.Length is 0 or > 7 || !(number.Length <= 4 && number.All(char.IsDigit)) && !number.All("ivxlcdmIVXLCDM".Contains)) return null;
        int end = tab;
        while (end > 0 && (char.IsWhiteSpace(text[end-1]) || text[end-1] is '.' or '\u2026' or '_' or '\u00b7')) end--;
        return text[..end].Any(char.IsLetter) ? text[..end] : null;
    }

    // Three or more paragraphs behind each other that end with a page number, if most of them have the words of other paragraphs.
    void FindContents()
    {
        var places = Sections.SelectMany(s => s.Items).OfType<FlowPassage>().Where(p => p.First.Flat && p.Main.Rows < 6).ToLookup(p => Words(p.Text));
        foreach (var section in Sections)
            for (int i = 0; i < section.Items.Count; i++)
            {
                var run = new List<(FlowPassage Passage,string Said)>();
                for (; i < section.Items.Count && section.Items[i] is FlowPassage passage; i++)
                {
                    if (!passage.First.Flat || passage.Frame != null || Paged(passage.Text) is not { } said) break;
                    run.Add((passage,Words(said)));
                }
                if (run.Count < 3) continue;
                // What begins further to the right is on a lower level.
                var steps = new List<double>();
                foreach (double x in run.Select(r => r.Passage.Backwards ? -r.Passage.Box.R : r.Passage.Box.X).Order())
                    if (steps.Count == 0 || x-steps[^1] > 3) steps.Add(x);
                var made = new FlowContents { First = run[0].Passage, Last = run[^1].Passage };
                foreach (var (passage,said) in run)
                {
                    double x = passage.Backwards ? -passage.Box.R : passage.Box.X;
                    int level = made.Entries[passage] = Math.Min(9,steps.FindLastIndex(s => s <= x+.01)+1);
                    if (places[said].FirstOrDefault(p => !made.Headings.ContainsKey(p) && !made.Entries.ContainsKey(p)) is { } heading) made.Headings[heading] = level;
                }
                if (2*made.Headings.Count > run.Count) Contents.Add(made);
            }
    }

    /// <summary>The letters and digits of a text in capitals, for telling whether two texts have the same words.</summary>
    static string Words(string text) => string.Concat(text.Where(char.IsLetterOrDigit)).ToUpperInvariant();
}
