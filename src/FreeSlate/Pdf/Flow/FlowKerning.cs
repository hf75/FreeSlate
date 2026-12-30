namespace FreeSlate.Pdf;

sealed partial class FlowDocument
{
    readonly Dictionary<(string Font,double Size,bool Bold,bool Italic),bool> kerned = [];
    bool kerns;

    /// <summary>17.3.2.19. Whether pairs of letters that would leave a gap between them are moved together.</summary>
    internal bool Kerned(FlowLook look) => kerned.TryGetValue((look.Font,look.Size,look.Bold,look.Italic),out bool own) ? own : kerns;

    /// <summary>Whether letters like "fi" are drawn as one sign.</summary>
    internal bool Ligated { get; private set; }

    // The fonts tell which pairs those are, and the pages whether they stand nearer to each other than others.
    void FindKerning()
    {
        var votes = new Dictionary<(string,double,bool,bool),(int Moved,int Unmoved)>();
        int ligated = 0, apart = 0;
        foreach (var sheet in Sheets)
        {
            token.ThrowIfCancellationRequested();
            foreach (var (font,size,first,second,more,count) in sheet.Reading.Pairs)
            {
                if (first is "f" or "t" && second is "f" or "i" or "l" or "t") apart += count;
                if (first.Length != 1 || second.Length != 1 || font.Vertical) continue;
                var kind = (Letters.Name(font),Math.Round(size*2,MidpointRounding.AwayFromZero)/2,font.Bold,font.Slanted);
                double wanted = Letters.Pair(kind.Item1,kind.Bold,kind.Slanted,first,second);
                if (Math.Abs(wanted) < .009) continue;
                var (moved,unmoved) = votes.GetValueOrDefault(kind);
                votes[kind] = more/wanted > .5 ? (moved+count,unmoved) : (moved,unmoved+count);
            }
            ligated += sheet.Reading.Letters.Count(l => l.Text.Length is 2 or 3 && l.Text[0] is 'f' or 't' && l.Text.AsSpan(1).IndexOfAnyExcept("filt") < 0);
        }
        Ligated = ligated > 3 && ligated > apart;
        kerns = votes.Values.Sum(v => v.Moved-v.Unmoved) > 0;
        foreach (var (kind,(moved,unmoved)) in votes)
            if (moved > unmoved != kerns && Math.Max(moved,unmoved) > 4 && Math.Min(moved,unmoved) < .25*Math.Max(moved,unmoved)) kerned[kind] = moved > unmoved;
    }
}
