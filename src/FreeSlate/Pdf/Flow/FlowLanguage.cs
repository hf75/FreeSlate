namespace FreeSlate.Pdf;

sealed partial class FlowDocument
{
    /// <summary>The language of most of the text, or an empty string if nothing tells it.</summary>
    internal string Language { get; private set; } = "";

    /// <summary>Whether words are divided at the ends of lines.</summary>
    internal bool Divides { get; private set; }

    // Short words that nearly every text of a language has, and that few others know.
    static readonly (string Language,string Words)[] common =
    [
        ("en-US","the and of to is that for with was are this which from have not be by"),
        ("de-DE","der die und den von das mit sich des auf ist nicht ein eine werden wird zu dem"),
        ("fr-FR","le la les des et du une est pour dans que qui sur pas avec par sont"),
        ("es-ES","el los las que del para una con por se su al lo como más es"),
        ("it-IT","il di che la della per una con sono non gli del nel alla dei è"),
        ("pt-PT","o os que do da em para uma com não dos ao por mais das são"),
        ("nl-NL","het een van en dat op te zijn voor niet met aan ook bij wordt"),
        ("sv-SE","och att det som en på är av för den med till inte har"),
        ("da-DK","og at det en den til er som på de med af ikke der"),
        ("pl-PL","w i na z do się że nie jest oraz przez dla od jak"),
        ("cs-CZ","a se na je že v s do pro jako nebo který jsou by")
    ];

    // In some languages a word of a single letter is not to stand at the end of a line. What shows this in some places holds for all.
    void FindHeld()
    {
        var known = Sheets.SelectMany(s => s.Texts).SelectMany(t => t.Short).GroupBy(s => s.Letter).ToDictionary(g => g.Key,g => (Held:g.Count(s => s.Held),Free:g.Count(s => !s.Held)));
        int held = known.Values.Sum(k => k.Held), free = known.Values.Sum(k => k.Free);
        bool usual = held > 4 && held > 9*free;
        bool Holds(char letter) => known.TryGetValue(letter,out var own) ? own.Held > 1 && own.Held > 4*own.Free || usual && own.Free == 0 : usual;
        if (!usual && !known.Keys.Any(Holds)) return;
        foreach (var text in Sheets.SelectMany(s => s.Texts)) text.Hold(Holds);
    }

    // 14.9.2. What the document says about itself, unless its words clearly belong to another language.
    void FindLanguage()
    {
        string own = Document.CatalogLanguage;
        var hits = new int[common.Length];
        int all = 0, folds = 0, ends = 0;
        var words = common.Select(c => c.Words.Split(' ').ToHashSet(StringComparer.OrdinalIgnoreCase)).ToArray();
        foreach (var text in Sheets.SelectMany(s => s.Texts))
        {
            token.ThrowIfCancellationRequested();
            (folds,ends) = (folds+text.Folds,ends+text.Rows-1);
            foreach (var range in text.Text.AsSpan().SplitAny(' ','\t','\n','\u00a0'))
            {
                var word = text.Text.AsSpan(range).Trim(".,;:!?()[]\"'\u201c\u201d\u201e\u00bb\u00ab");
                if (word.Length == 0) continue;
                all++;
                for (int i = 0; i < words.Length; i++)
                    if (words[i].GetAlternateLookup<ReadOnlySpan<char>>().Contains(word)) hits[i]++;
            }
        }
        Divides = folds > 2 && folds > .012*ends;
        int best = Array.IndexOf(hits,hits.Max()), known = Array.FindIndex(common,c => own.Length > 1 && c.Language.StartsWith(own[..2],StringComparison.OrdinalIgnoreCase));
        bool clear = hits[best] > 12 && hits[best] > .1*all && hits.Where((_,i) => i != best).Max() < .7*hits[best];
        Language = clear && best != known && (own.Length == 0 || known >= 0 && hits[best] > 3*hits[known]) ? common[best].Language : own;
    }
}
