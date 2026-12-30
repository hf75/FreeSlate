namespace FreeSlate.Pdf;

sealed partial class FlowDocument
{
    /// <summary>
    /// Whether the spaces of its justified lines are never narrower than usual. Since Word 2013 they give way if that lets one more word into a line, by up to a quarter
    /// and by less than half of what they would be wider without it. Other programs and the versions before do not do so, and their lines would break elsewhere then.
    /// </summary>
    internal bool Older { get; private set; }

    /// <summary>In how many lines the spaces are narrower, and in how many they could have been but are not.</summary>
    internal (int Narrow,int Wide) Squeezed { get; private set; }

    void FindSqueezing()
    {
        int narrow = 0, wide = 0;
        foreach (var sheet in Sheets)
        {
            token.ThrowIfCancellationRequested();
            foreach (var text in sheet.Texts)
            {
                if (!text.Flat || text.Backwards || text.Rows < 3 || text.Source.Alignment != PdfTextAlignment.Justify) continue;
                var lines = text.Source.Lines;
                double edge = lines.SkipLast(1).Max(l => l.To);
                for (int i = 0; i+1 < lines.Count; i++)
                {
                    var line = lines[i];
                    // Lines that have been ended by hand do not go to the edge.
                    if (edge-line.To > 1 || line.Read.LastOrDefault(l => !l.Blank) is not { } last || last.Text.EndsWith('-') || last.Text.EndsWith('\u00ad')) continue;
                    double usual = 0, there = 0;
                    PageReading.Letter? before = null;
                    double blank = 0;
                    bool known = true;
                    foreach (var letter in line.Letters)
                    {
                        if (letter.Blank)
                        {
                            blank += letter.Advance;
                            continue;
                        }
                        if (before != null && blank > 0) (usual,there) = (usual+blank,there+letter.From-before.To);
                        else if (before != null && sheet.Reading.Apart(before,letter)) known = false;
                        (before,blank) = (letter,0);
                    }
                    if (!known || usual <= 0) continue;
                    double stretch = there-usual;
                    if (stretch < -.03*usual)
                    {
                        narrow++;
                        continue;
                    }
                    double more = sheet.Reading.Follower(line,lines[i+1]), space = usual/Math.Max(1,line.Letters.Count(l => l.Blank));
                    double share = (more-stretch)/(usual+space);
                    if (share > 0 && share < .23 && share < .5*stretch/usual-.02) wide++;
                }
            }
        }
        Squeezed = (narrow,wide);
        Older = wide > 0 && wide > 3*narrow;
    }
}
