using System.Globalization;

namespace FreeSlate.Pdf;

/// <summary>Bars behind numbers, each as long as its number is high.</summary>
/// <param name="Numbers">The numbers in one column that have such bars, from the first one to the last.</param>
/// <param name="Below">The color of the bars of negative numbers.</param>
sealed record CellBars(IReadOnlyList<FlowText> Numbers,uint Color,bool Gradient,uint? Border,uint? Below);

sealed partial class FlowDocument
{
    readonly record struct Bar((double X,double Y,double R,double T) Box,uint Color,bool Gradient,uint? Border,IReadOnlyList<FlowMark> Marks);

    // Excel draws them as boxes of the same height that begin at the same place.
    void Bars(FlowSheet sheet,List<Thing> things,List<CellBars> into)
    {
        var boxes = new List<Bar>();
        foreach (var surface in sheet.Surfaces)
            if (!surface.Used && High(surface.Box)) boxes.Add(new(surface.Box,surface.Color,false,null,surface.Marks));
        foreach (var mark in sheet.Shapes)
            if (!mark.Used && High(mark.Box) && mark.Mark is ContentTrace.PathMark { Fill:true, Figures:1 } path && FlowSketch.Pieces(path) is { Count:>3 and <7 } pieces && pieces.TrueForAll(p => p.Kind != 'C') && Color(mark) is { } color)
                boxes.Add(new(mark.Box,color,path.Fills?.Pattern != null,path.Stroke ? path.Strokes?.Color ?? 0 : null,[mark]));
        if (boxes.Count < 3) return;
        var numbers = things.FindAll(t => t.Text is { Flat:true, Rows:1, Text.Length:<24 } text && text.Text.Any(char.IsAsciiDigit) && text.Text.Count(char.IsLetter) < 4);
        var taken = new HashSet<Thing>();
        foreach (var line in boxes.GroupBy(b => (b.Color,Math.Round(b.Box.X))).Where(g => g.Count() > 2).OrderByDescending(g => g.Count()))
        {
            token.ThrowIfCancellationRequested();
            double edge = line.First().Box.X, end = line.Max(b => b.Box.R);
            if (line.Any(b => b.Marks.Any(m => m.Used)) || line.Select(b => Math.Round(b.Box.R)).Distinct().Count() < 3 || line.Max(b => b.Box.T-b.Box.Y) > 1.3*line.Min(b => b.Box.T-b.Box.Y)) continue;
            // Those of negative numbers end where the others begin.
            var below = boxes.FindAll(b => Math.Abs(b.Box.R-edge) < 2.5 && b.Box.R-b.Box.X > .5 && b.Box.X < edge-.5);
            if (below.Select(b => b.Color).Distinct().Count() > 1) below = [];
            var all = line.Concat(below).OrderBy(b => b.Box.Y).ToArray();
            if (Enumerable.Range(1,all.Length-1).Any(i => all[i].Box.Y < all[i-1].Box.T-1)) continue;
            double left = all.Min(b => b.Box.X)-3, right = end+3;
            var column = numbers.FindAll(n => !taken.Contains(n) && n.Box.X > left && n.Box.R < right && n.Box.T > all[0].Box.Y-1 && n.Box.Y < all[^1].Box.T+1).OrderBy(n => n.Box.Y).ToList();
            var known = new List<(double Value,double Length)>();
            foreach (var bar in all)
                if (column.Find(n => (n.Box.Y+n.Box.T)/2 is var at && at > bar.Box.Y && at < bar.Box.T) is { Text: { } text } && Value(text.Text) is { } value) known.Add((value,bar.Box.X < edge-.5 ? bar.Box.X-edge : bar.Box.R-edge));
                else break;
            if (known.Count < all.Length) continue;
            known.Sort();
            if (Enumerable.Range(1,known.Count-1).Any(i => known[i].Length < known[i-1].Length-.6)) continue;
            foreach (var mark in all.SelectMany(b => b.Marks)) mark.Used = true;
            // The axis between them.
            foreach (var mark in Marks(sheet).ToArray())
                if (mark.Box.R-mark.Box.X < 1.2 && Axis(mark.Box)) mark.Used = true;
            uint? around = null;
            foreach (var rule in sheet.Rules)
                if (rule.Mark.Used || !rule.Across && Axis(rule.Box)) rule.Used = true;
                // The lines around them can be drawn for themselves.
                else if (all.Any(b => rule.Box is var (x,y,r,t) && x > b.Box.X-1.2 && r < b.Box.R+1.2 && y > b.Box.Y-1.2 && t < b.Box.T+1.2))
                {
                    rule.Used = true;
                    if (!below.Exists(b => (rule.Box.Y+rule.Box.T)/2 is var at && at > b.Box.Y-1.2 && at < b.Box.T+1.2)) around ??= rule.Color;
                }
            taken.UnionWith(column);
            var first = line.First();
            into.Add(new(column.ConvertAll(n => n.Text!),first.Color,first.Gradient,first.Border ?? around,below.Count == 0 ? null : below[0].Color));

            // It goes from the top of the first cell to the bottom of the last one.
            bool Axis((double X,double Y,double R,double T) box) => below.Count != 0 && Math.Abs((box.X+box.R)/2-edge) < 2.5 && box.Y > all[0].Box.Y-4 && box.T < all[^1].Box.T+4;
        }

        static bool High((double X,double Y,double R,double T) box) => box.T-box.Y is > 4 and < 40 && box.R-box.X > .5;

        // A gradient goes from the color that it is made of to a lighter one.
        uint? Color(FlowMark mark) => ((ContentTrace.PathMark)mark.Mark).Fills switch
        {
            { Pattern:null } paint => paint.Color,
            { Pattern:not null } when Document.Gradient(mark,token) is { Stops.Count:>0 } gradient => gradient.Stops.MinBy(s => (s.Color >> 16 & 255)+(s.Color >> 8 & 255)+(s.Color & 255)).Color,
            _ => null
        };

        static double? Value(string text)
        {
            int point = text.LastIndexOfAny(['.',',']);
            if (point >= 0 && (text.IndexOfAny(['.',',']) != point && text.IndexOf(text[point]) != point || text.Length-point-1 == 3 && text.All(c => char.IsAsciiDigit(c) || c is '.' or ',' or '-'))) point = -1;
            var said = new System.Text.StringBuilder();
            for (int i = 0; i < text.Length; i++)
                if (char.IsAsciiDigit(text[i])) said.Append(text[i]);
                else if (i == point) said.Append('.');
                else if (text[i] is '-' or '\u2212' or '(' && said.Length == 0) said.Append('-');
            return double.TryParse(said.ToString(),NumberStyles.Float,CultureInfo.InvariantCulture,out double value) ? value : null;
        }
    }
}
