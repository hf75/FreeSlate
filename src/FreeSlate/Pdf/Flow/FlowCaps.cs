namespace FreeSlate.Pdf;

sealed partial class FlowText
{
    /// <summary>The large letter with which it begins, and how many of its lines stand beside that.</summary>
    internal FlowText? Cap;
    internal int Beside;
}

sealed partial class FlowDocument
{
    // 17.3.1.11. The large letter at the beginning of a text is a line of its own for a reader, and stands beside the first lines of its paragraph.
    static void FindCaps(List<Thing> things)
    {
        foreach (var thing in things.ToArray())
        {
            if (thing.Text is not { Flat:true, Backwards:false, Rows:1, Label:null, Runs.Count:1 } cap || cap.Text.Trim() is not { Length:> 0 and < 4 } said || !said.Any(char.IsLetter)) continue;
            var own = cap.Source.Lines[0];
            for (int i = 0; i < things.Count; i++)
            {
                if (things[i].Text is not { Flat:true, Backwards:false, Cap:null, Label:null, Rows:>1 } text || text.Look.Size*1.8 > own.Size) continue;
                var lines = text.Source.Lines;
                double size = text.Look.Size, step = (lines[0].Level-lines[^1].Level)/(lines.Count-1);
                // It stands on one of the lines, but not on the first one, and is as high as they are together.
                int on = (int)Math.Round((lines[0].Level-own.Level)/step), beside = 0;
                if (on < 1 || on >= lines.Count || Math.Abs(lines[on].Level-own.Level) > .4*step || Math.Abs(lines[0].Level+.7*size-own.Level-.7*own.Size) > .9*step) continue;
                while (beside < lines.Count && lines[beside].From > own.To-.1*own.Size && lines[beside].From < own.To+1.5*size) beside++;
                if (beside <= on || beside > on+2 || beside < lines.Count && Math.Abs(lines[beside].From-own.From) > .25*own.Size) continue;
                (text.Cap,text.Beside) = (cap,beside);
                // Its lines end below each other although they do not begin so.
                if (text.Source is { Alignment:PdfTextAlignment.Left, Uneven:true } && lines.Count > 2 && lines.SkipLast(1).Max(l => l.To)-lines.SkipLast(1).Min(l => l.To) < 1) text.Source.Alignment = PdfTextAlignment.Justify;
                things[i] = things[i] with { Box = ContentTrace.Union(things[i].Box,(own.From,things[i].Box.Y,own.To,things[i].Box.T)) };
                things.Remove(thing);
                break;
            }
        }
    }
}
