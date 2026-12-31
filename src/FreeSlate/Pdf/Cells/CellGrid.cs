using Line = FreeSlate.Pdf.PageReading.Line;

namespace FreeSlate.Pdf;

sealed partial class FlowDocument
{
    /// <summary>The pages as they are read for the cells of sheets: what stands beside each other is kept apart.</summary>
    internal FlowDocument(PdfDocument document,IEnumerable<int> pages,bool comments,CancellationToken token)
    {
        (Document,this.token,Celled) = (document,token,true);
        Letters = new(Fonts.FontLocator.Default) { Step = .01, Spaces = true, Whole = Exact || document.Creator == "Calc", Framed = Exact };
        Sheets = [.. pages.Select(p => document.ReadForFlow(p,Letters,comments,token,cells:true))];
        FindLanguage();
        var known = FindPrinted();
        Comparing.FindRunning(Sheets.ConvertAll(s => s.Known));
        foreach (var sheet in Sheets)
        {
            // Rows that are the same on each page are none of a header if the document says that they are cells.
            if (Home(sheet) == null)
            {
                Free(sheet);
                FreeRows(sheet);
            }
            else
                foreach (var text in sheet.Texts) text.Known.Running = known.Contains(text);
        }
        for (int i = 0; i < Sheets.Count; i++) FreeLong(i);
        FindEmblems();
    }

    /// <summary>Whether the pages become sheets.</summary>
    bool Celled { get; }

    /// <summary>What belongs to one table, whose columns are none of a text.</summary>
    sealed class CellBlock(FlowSheet sheet,List<Thing> things) : FlowItem
    {
        internal override FlowSheet Sheet => sheet;
        internal readonly List<Thing> Things = things;
    }

    /// <summary>The parts of a page, in the order in which they are read, with the rows of each.</summary>
    internal List<CellStrip> Strips(FlowSheet sheet)
    {
        var things = sheet.Texts.Where(t => t.Runs.Count != 0).Select(Seen).ToList();
        FindCaps(things);
        Thing[] all = [.. things];
        margins[sheet] = Margin(sheet,things);
        running[sheet] = [.. all.Except(things).SelectMany(Texts)];
        var bars = new List<CellBars>();
        Bars(sheet,things,bars);
        var figures = Floating(sheet,things);
        var frames = Frames(sheet,_ => true);
        // A table is a whole, however its texts stand beside each other.
        foreach (var frame in frames)
        {
            if (frame.Cells.Count < 2) continue;
            var room = new FlowRoom(frame.Left,frame.Top,frame.Right,frame.Bottom);
            var own = things.FindAll(t => room.Holds(t.Box));
            if (own.Count < 2) continue;
            foreach (var thing in own) things.Remove(thing);
            things.Add(Thing.Of(new CellBlock(sheet,own) { Box = own.Select(t => t.Box).Append((frame.Left,frame.Top,frame.Right,frame.Bottom)).Aggregate(ContentTrace.Union) }));
        }
        // 14.8.4.8.3. So is what the document itself calls one.
        if (!Printed(sheet))
            foreach (var group in things.SelectMany(Unfold).Where(t => t.Text != null).GroupBy(t => sheet.Reading.TableOf(t.Text!.Source.Lines[0])).Where(g => g.Key != null).Select(g => g.ToHashSet()).ToArray())
            {
                var own = things.FindAll(t => Unfold(t).Any(group.Contains));
                if (own.Count < 2) continue;
                foreach (var thing in own) things.Remove(thing);
                things.Add(Thing.Of(new CellBlock(sheet,[.. own.SelectMany(Unfold)]) { Box = own.Select(t => t.Box).Aggregate(ContentTrace.Union) }));
            }
        var parts = new List<(List<Thing> Things,FlowRoom Room)>();
        if (Printed(sheet)) parts.Add(([.. things.SelectMany(Unfold)],new(0,0,sheet.Width,sheet.Height)));
        else Arrange(sheet,things,new(0,0,sheet.Width,sheet.Height),(own,room) => parts.Add(([.. own.SelectMany(Unfold)],room)));
        if (parts.Count == 0) parts.Add(([],new(0,0,sheet.Width,sheet.Height)));
        var result = new List<CellStrip>();
        var boxes = parts.ConvertAll(p => p.Things.Count == 0 ? (0,0,sheet.Width,sheet.Height) : p.Things.Select(t => t.Box).Aggregate(ContentTrace.Union));
        int Home((double X,double Y,double R,double T) box) => parts.Count == 1 ? 0 : Enumerable.Range(0,parts.Count).MinBy(i => Apart(box,boxes[i]));
        foreach (var (own,room) in parts) result.Add(new(sheet,room));
        foreach (var frame in frames) result[Home((frame.Left,frame.Top,frame.Right,frame.Bottom))].Frames.Add(frame);
        foreach (var rule in sheet.Rules.Where(r => !r.Used && !r.Mark.Used)) result[Home(rule.Box)].Rules.Add(rule);
        // What is drawn upon something of the same color is not seen.
        var under = new PlaceIndex<FlowSurface>(sheet.Width,sheet.Height);
        foreach (var surface in sheet.Surfaces.Where(s => !s.Used).OrderBy(s => s.Order))
        {
            var (x,y,r,t) = surface.Box;
            if (surface.Ground == null && under.Near(surface.Box).MaxBy(s => s.Order) is { Ground:null } below && below.Color == surface.Color && below.Box.X < x+.3 && below.Box.Y < y+.3 && below.Box.R > r-.3 && below.Box.T > t-.3) continue;
            under.Add(surface.Box,surface);
            result[Home(surface.Box)].Surfaces.Add(surface);
        }
        // What was drawn later covers what was there before.
        foreach (var figure in figures.OrderBy(f => f.Marks.Select(m => m.Mark.Look?.Order ?? 0).DefaultIfEmpty(0).Min()).Concat(Stuck(sheet))) result[Home(figure.Box)].Figures.Add(figure);
        for (int i = 0; i < parts.Count; i++)
        {
            token.ThrowIfCancellationRequested();
            result[i].Pieces.AddRange(Pieces([.. parts[i].Things.Where(t => t.Text != null)],frames));
            Align(result[i]);
            if (Exact) Trim(result[i]);
        }
        foreach (var one in bars) (result.Find(s => s.Pieces.Exists(p => p.First == one.Numbers[0])) ?? result[0]).Bars.Add(one);
        result.RemoveAll(s => s.Pieces.Count+s.Figures.Count == 0 && s.Rules.Count+s.Surfaces.Count == 0);
        return result;

        static IEnumerable<Thing> Unfold(Thing thing) => thing.Item is CellBlock block ? block.Things : [thing];
    }

    // A text that is too long for its cell is cut off at its edge, but the document has all of it.
    static Thing Seen(FlowText text)
    {
        var thing = Thing.Of(text);
        if (!text.Flat) return thing;
        double left = double.MaxValue, right = double.MinValue;
        foreach (var line in text.Source.Lines)
            foreach (var letter in line.Letters)
            {
                if (letter.Blank) continue;
                var (from,to) = letter.Mark.Look is { } look ? (Math.Max(letter.From,look.Clip.X),Math.Min(letter.To,look.Clip.R)) : (letter.From,letter.To);
                if (from < to) (left,right) = (Math.Min(left,from),Math.Max(right,to));
            }
        return left < right ? thing with { Box = (Math.Max(thing.Box.X,left),thing.Box.Y,Math.Min(thing.Box.R,right),thing.Box.T) } : thing;
    }

    // 14.8.4.8.3. What the document itself calls a cell, unless other texts stand in the middle of it.
    List<CellPiece> Named(List<Thing> things)
    {
        var result = new List<CellPiece>();
        foreach (var group in things.GroupBy(t => t.Text!.Sheet.Reading.CellOf(t.Text.Source.Lines[0])).Where(g => g.Key != null).ToArray())
        {
            var box = group.Select(t => t.Box).Aggregate(ContentTrace.Union);
            if (things.Exists(o => !group.Contains(o) && o.Box.X < box.R-1 && o.Box.R > box.X+1 && o.Box.Y < box.T-1 && o.Box.T > box.Y+1)) continue;
            var piece = new CellPiece { Box = box, Alignment = group.First().Text!.Source.Alignment };
            bool flat = group.All(t => t.Text!.Flat);
            foreach (var line in flat ? Rows([.. group]) : [[.. group.OrderBy(t => t.Box.Y).ThenBy(t => t.Box.X)]])
                foreach (var thing in line.OrderBy(t => t.Box.X)) piece.Texts.Add(new(thing.Text!,0,thing.Text!.Text.Length,thing.Box) { Beside = thing != line.MinBy(t => t.Box.X) });
            result.Add(piece);
            foreach (var thing in group) things.Remove(thing);
        }
        return result;
    }

    // The texts of some room as what stands in cells.
    List<CellPiece> Pieces(List<Thing> things,List<TableFrame> frames)
    {
        if (Exact) things = [.. things.SelectMany(Rowwise)];
        var result = Named(things);
        // The smallest cell of a table with lines that holds something is where it stands.
        var cells = frames.SelectMany(f => f.Cells).OrderBy(c => (c.Right-c.Left)*(c.Bottom-c.Top)).ToArray();
        foreach (var line in result.GroupBy(p => Array.Find(cells,c => c.Holds((p.Box.X+p.Box.R)/2,(p.Box.Y+p.Box.T)/2))))
        {
            if (line.Key is not { } cell || frames.Find(f => f.Cells.Contains(cell))!.Cells.Count == 1) continue;
            var room = new FlowRoom(cell.Left,cell.Top,cell.Right,cell.Bottom);
            foreach (var piece in line)
                if (line.Count() == 1 && !things.Exists(t => room.Holds(t.Box))) piece.Room = room;
                else if (line.All(o => o == piece || o.Box.Y > piece.Box.T || o.Box.T < piece.Box.Y)) piece.Lane = (room.Left,room.Right);
        }
        var filled = things.ToLookup(t => Array.Find(cells,c => c.Holds(t.Middle,(t.Box.Y+t.Box.T)/2)));
        var free = filled[null].ToList();
        foreach (var frame in frames)
            foreach (var row in frame.Cells.GroupBy(c => (c.Row,c.LastRow)))
            {
                bool rowed = frame.Cells.Count > 1 && Columnar([.. row],filled);
                var all = rowed ? row.SelectMany(c => filled[c]).ToList() : [];
                foreach (var cell in row)
                {
                    var own = filled[cell].ToList();
                    var room = new FlowRoom(cell.Left,cell.Top,cell.Right,cell.Bottom);
                    if (own.Count > 1 && frame.Cells.Count == 1) free.AddRange(own);
                    else if (own.Count == 1 || own.Count != 0 && !rowed && Rows([.. own]).TrueForAll(r => r.Count == 1))
                    {
                        var piece = new CellPiece { Room = room, Box = own.Select(t => t.Box).Aggregate(ContentTrace.Union), Alignment = own[0].Text!.Source.Alignment };
                        foreach (var text in own.OrderBy(t => t.Text!.Flat ? t.Text.First : t.Box.Y).Select(t => new CellText(t.Text!,0,t.Text!.Text.Length,t.Box))) piece.Texts.Add(piece.Texts.Count == 0 ? text : Next(piece.Texts[^1],text));
                        result.Add(piece);
                    }
                    else
                    {
                        var lines = Rows(Rowed(own,rowed ? all : own));
                        foreach (var line in lines)
                        {
                            var parts = Money([.. line.SelectMany(t => Parts(t.Text!)).Select(CellPiece.Of)],true);
                            if (parts.Count == 1 && lines.Count == 1) parts[0].Room = room;
                            else if (parts.Count == 1) parts[0].Lane = (room.Left,room.Right);
                            result.AddRange(parts);
                        }
                    }
                }
            }
        result.AddRange(Money([.. Rowed(free,free).SelectMany(t => Parts(t.Text!)).Select(CellPiece.Of)],false));
        // A text can be too long for its cell and stand over its lines.
        foreach (var piece in result)
            if (piece.Room is { } room && piece.Box is var (x,y,r,t) && (Math.Max(x,room.Left),Math.Max(y,room.Top),Math.Min(r,room.Right),Math.Min(t,room.Bottom)) is var inner && inner.Item3 > inner.Item1+1 && inner.Item4 > inner.Item2+1) piece.Box = inner;
        return result;
    }

    // The sign of a currency can stand at the left edge of a cell and its amount at the right one.
    /// <param name="alone">Whether all of them stand in one cell.</param>
    List<CellPiece> Money(List<CellPiece> pieces,bool alone)
    {
        // Excel writes both as one text.
        CellPiece[] signs = Exact ? [] : [.. pieces.Where(p => p.Single && p.First.Flat && p.Said.Length < 6 && CellNumbers.Currency(p.Said))];
        if (signs.Length == 0) return pieces;
        var rows = pieces.Where(p => p.Single && p.First.Flat).ToLookup(p => (int)Math.Round(p.First.First));
        var pairs = new List<(CellPiece Sign,CellPiece Amount)>();
        foreach (var sign in signs)
        {
            int level = (int)Math.Round(sign.First.First);
            var next = rows[level-1].Concat(rows[level]).Concat(rows[level+1]).Where(p => p != sign && p.Box.X > sign.Box.R-1 && Math.Abs(p.First.First-sign.First.First) < .15*sign.Size).MinBy(p => p.Box.X);
            if (next != null && next.Box.X-sign.Box.R < 12*sign.Size && CellNumbers.Amount(next.Said)) pairs.Add((sign,next));
        }
        var joined = new HashSet<CellPiece>();
        // They are columns of their own if each of them has its own heading.
        foreach (var column in pairs.GroupBy(p => ((int)Math.Round(p.Sign.Box.X/3),(int)Math.Round(p.Amount.Box.R/3))).ToArray())
        {
            var (sign,amount) = column.MinBy(p => p.Sign.Box.Y);
            var above = alone ? [] : pieces.FindAll(p => p.First.Flat && p.Box.T < sign.Box.Y+1 && p.Box.X < amount.Box.R && p.Box.R > sign.Box.X && p.Said.Any(char.IsLetter));
            if (above.MaxBy(p => p.Box.T) is { } lowest && above.FindAll(p => p.Box.T > lowest.Box.Y && p.Box.Y < lowest.Box.T) is { Count:>1 } heads && heads.MinBy(p => p.Box.X)!.Box.R < amount.Box.X) continue;
            foreach (var (own,number) in column)
            {
                bool far = number.Box.X-own.Box.R > .7*own.Size;
                number.Texts[0] = number.Texts[0] with { Beside = true, Far = far };
                number.Texts.InsertRange(0,own.Texts);
                number.Box = ContentTrace.Union(own.Box,number.Box);
                joined.Add(own);
            }
        }
        pieces.RemoveAll(joined.Contains);
        return pieces;
    }

    // Lines below each other are rows if other texts begin beside them.
    List<Thing> Rowed(List<Thing> things,List<Thing> all)
    {
        var result = new List<Thing>();
        foreach (var thing in things)
        {
            if (thing.Text is not { Flat:true, Rows:>1, Cap:null } text)
            {
                result.Add(thing);
                continue;
            }
            var lines = text.Source.Lines;
            double size = thing.Size;
            var others = all.FindAll(o => o.Text is { Flat:true } && o != thing && (o.Box.X > thing.Box.R || o.Box.R < thing.Box.X) && o.Box.T > thing.Box.Y && o.Box.Y < thing.Box.T);
            var begins = new HashSet<int>();
            for (int i = 1; i < lines.Count; i++)
                if (others.Exists(o => Math.Abs(o.Text!.First+lines[i].Level) < .15*size)) begins.Add(i);
            // Two columns of short texts tell it of each other.
            if (lines.Average(l => l.Letters.Count) < 30 && others.Exists(o => o.Text!.Rows > 1 && o.Text.Source.Lines.Average(l => l.Letters.Count) < 30 && o.Text.Source.Lines is var beside &&
                lines.Count(l => beside.Exists(b => Math.Abs(b.Level-l.Level) < .1*size)) == Math.Min(lines.Count,beside.Count))) begins.UnionWith(Enumerable.Range(1,lines.Count-1));
            if (2*begins.Count <= lines.Count-1) result.Add(thing);
            else result.AddRange(Cut(text,begins).Select(Seen));
        }
        return result;
    }

    // The same text as several, of which one begins with each of these lines.
    IEnumerable<FlowText> Cut(FlowText text,HashSet<int> begins)
    {
        foreach (var remark in text.Sheet.Remarks)
            if (remark.From?.Text == text || remark.To?.Text == text) remark.From = remark.To = null;
        var (source,lines) = (text.Source,text.Source.Lines);
        for (int from = 0, to; from < lines.Count; from = to)
        {
            for (to = from+1; to < lines.Count && !begins.Contains(to);) to++;
            var part = new PageReading.Paragraph
            {
                Alignment = to-from > 1 ? source.Alignment : PdfTextAlignment.Left, Left = to-from > 1 ? source.Left : lines[from].From, Right = to-from > 1 ? source.Right : lines[from].To,
                Step = to-from > 1 ? source.Step : double.NaN, Element = source.Element, Order = source.Order, Cell = source.Cell
            };
            part.Lines.AddRange(lines.GetRange(from,to-from));
            foreach (var line in part.Lines) line.Owner = part;
            yield return new(text.Sheet,part,text.Known,Letters);
        }
    }

    // Whether there are several rows without lines between them in cells beside each other.
    static bool Columnar(FrameCell[] row,ILookup<FrameCell?,Thing> filled)
    {
        double[][] cells = [.. row.Select(c => filled[c].Where(t => t.Text!.Flat).SelectMany(t => Begins(t.Text!)).ToArray()).Where(c => c.Length != 0)];
        if (cells.Length < 2 || cells.Max(c => Levels(c).Count) is not (> 1 and var most)) return false;
        int shared = Levels(cells.SelectMany(c => c)).Count(l => cells.Count(c => Array.Exists(c,o => o >= l-.1 && o <= l+1.6)) > 1);
        return shared > 1 && shared >= .6*most;

        static List<double> Levels(IEnumerable<double> all)
        {
            var levels = new List<double>();
            foreach (double level in all.Order())
                if (levels.Count == 0 || level-levels[^1] > 1.5) levels.Add(level);
            return levels;
        }

        // Numbers below each other are no text that goes on.
        static IEnumerable<double> Begins(FlowText text) => text.Source.Lines.Where((l,i) => i == 0 || text.Source.Lines.TrueForAll(Number)).Select(l => -l.Level);
        static bool Number(Line line) => line.Letters.Exists(l => l.Text is [>= '0' and <= '9',..]) && line.Letters.Count(l => l.Text is [var c,..] && char.IsLetter(c)) == 0;
    }

    // What stands before a tab and what stands behind it.
    static IEnumerable<CellText> Parts(FlowText text)
    {
        var box = Seen(text).Box;
        int from = text.Label is var (_,body,_,_,_) ? body : 0;
        if (text.Rows != 1 || !text.Flat || text.Backwards || text.Text.IndexOf('\t',from) < 0)
        {
            yield return new(text,0,text.Text.Length,box);
            yield break;
        }
        var line = text.Source.Lines[0];
        var letters = line.Letters.Where(l => !l.Blank).ToArray();
        // Where the words behind the tabs begin on the page.
        var stops = text.Stops.ToList();
        if (PageReading.Leader(line) is var (_,behind) && line.Letters.Skip(behind).FirstOrDefault(l => !l.Blank) is { } last) stops.Add(last.From);
        stops.Sort();
        int start = 0;
        double left = box.X;
        foreach (double stop in stops)
        {
            int tab = text.Text.IndexOf('\t',Math.Max(start,from));
            if (tab < 0) break;
            double right = letters.Where(l => l.From < stop-.01).Select(l => l.To).DefaultIfEmpty(left).Max();
            if (!text.Text.AsSpan(start,tab-start).IsWhiteSpace()) yield return new(text,start,tab,(left,box.Y,right,box.T));
            (start,left) = (tab+1,stop);
        }
        if (!text.Text.AsSpan(start).IsWhiteSpace()) yield return new(text,start,text.Text.Length,(left,box.Y,box.R,box.T));
    }

    // Whether single lines begin at the same place as others above and below them, end there or have their middle there.
    static void Align(CellStrip strip)
    {
        const double near = .8;
        var known = new HashSet<CellPiece>();
        foreach (var piece in strip.Pieces)
            if (!piece.First.Flat) (piece.Turns,piece.Alignment) = (piece.First.Source.Lines[0].Y > 0 ? 1 : 3,PdfTextAlignment.Center);
            else if ((piece.Fills ? PdfTextAlignment.Right : Inner(piece)) is { } own)
            {
                piece.Alignment = own;
                known.Add(piece);
            }
        CellPiece[] flat = [.. strip.Pieces.Where(p => p.First.Flat)];
        Hang(flat);
        CellPiece[] lefts = [.. flat.OrderBy(p => p.Box.X)], rights = [.. flat.OrderBy(End)], middles = [.. flat.OrderBy(Middle)];
        double[][] places = [[.. lefts.Select(p => p.Box.X)],[.. rights.Select(End)],[.. middles.Select(Middle)]];
        // First everything has a say, then only what is aligned in the same way: texts that begin together can end at the same place by chance.
        for (int pass = 0; pass < 2; pass++)
        {
            var found = new PdfTextAlignment[flat.Length];
            for (int i = 0; i < flat.Length; i++)
            {
                var piece = flat[i];
                found[i] = piece.Alignment;
                if (known.Contains(piece)) continue;
                double x = piece.Box.X, r = End(piece);
                int[] twins = [0,0,0];
                int left = Count(0,lefts,x,PdfTextAlignment.Left), right = Count(1,rights,r,PdfTextAlignment.Right), middle = Count(2,middles,(x+r)/2,PdfTextAlignment.Center);
                // Faults of formulas stand in the middle of their cells if nobody wants something else.
                string said = piece.Said.Trim();
                bool number = said.Any(char.IsDigit) && !said.Any(char.IsLetter) && (char.IsDigit(said[^1]) || said[^1] is '%' or '\u2030' || char.GetUnicodeCategory(said[^1]) == System.Globalization.UnicodeCategory.CurrencySymbol || said[0] == '(' && said[^1] == ')'), fault = said is ['#',_,_,..] && said.Length < 15 && said.All(c => char.IsUpper(c) || c is '#' or '/' or '!' or '?' or '0');
                found[i] = left == 0 && right == 0 && middle == 0 ? number || twins[2] > twins[0] && twins[2] >= twins[1] ? PdfTextAlignment.Right : fault && twins[0] > 0 || twins[1] > twins[0] ? PdfTextAlignment.Center : PdfTextAlignment.Left :
                    middle > left && middle > right ? PdfTextAlignment.Center : right > left || right == left && number ? PdfTextAlignment.Right : PdfTextAlignment.Left;
                piece.Lone = left+right+middle+twins.Sum() == 0;
                if (piece.Room is { } room)
                {
                    double before = x-room.Left, behind = room.Right-r;
                    if (Math.Abs(before-behind) < 1.6 && before > 5 && middle >= Math.Max(left,right)) found[i] = PdfTextAlignment.Center;
                    else if (left == 0 && right == 0) found[i] = Math.Abs(before-behind) < 1.6 && before > 5 ? PdfTextAlignment.Center : behind < before && behind < 8 ? PdfTextAlignment.Right : PdfTextAlignment.Left;
                }

                int Count(int which,CellPiece[] all,double at,PdfTextAlignment own)
                {
                    int count = 0;
                    for (int k = After(places[which],at-near); k < all.Length && places[which][k] < at+near; k++)
                    {
                        var other = all[k];
                        if (other == piece) continue;
                        var way = other.Alignment == PdfTextAlignment.Justify ? PdfTextAlignment.Left : other.Alignment;
                        // Lines of the same length begin and end together and tell nothing, but they are aligned alike.
                        if (Math.Abs(other.Box.X-x) < near && Math.Abs(End(other)-r) < near) twins[way switch { PdfTextAlignment.Center => 1, PdfTextAlignment.Right => 2, _ => 0 }] += which == 0 && pass != 0 ? 1 : 0;
                        else if (pass == 0 || way == own) count++;
                    }
                    return count;
                }
            }
            for (int i = 0; i < flat.Length; i++) flat[i].Alignment = found[i];
        }

        static double Middle(CellPiece piece) => (piece.Box.X+piece.Box.R)/2;
        static double End(CellPiece piece) => piece.Box.R-piece.Hangs;

        // Several lines show themselves how they are aligned.
        static PdfTextAlignment? Inner(CellPiece piece)
        {
            if (piece.Rows < 2) return null;
            if (piece.Texts.Count == 1) return piece.Alignment;
            if (piece.Texts.Where(t => t.Text.Rows > 1).GroupBy(t => t.Text.Source.Alignment).MaxBy(g => g.Sum(t => t.Text.Rows)) is { } most) return most.Key;
            if (piece.Texts.Exists(t => t.Beside)) return null;
            return Same(b => b.X) ? PdfTextAlignment.Left : Same(b => (b.X+b.R)/2) ? PdfTextAlignment.Center : Same(b => b.R) ? PdfTextAlignment.Right : null;

            bool Same(Func<(double X,double Y,double R,double T),double> place) => piece.Texts.Max(t => place(t.Box))-piece.Texts.Min(t => place(t.Box)) < near;
        }

        // In accounts the digits stand below each other, and the brackets of what is less than nothing around them.
        static void Hang(CellPiece[] pieces)
        {
            var ends = pieces.Where(p => p.Single && p.Said.Trim() is [..,>= '0' and <= '9']).Select(p => p.Box.R).Order().ToArray();
            foreach (var piece in pieces)
                if (piece.Single && piece.Said.Trim() is [..,')'] said && said.Any(char.IsAsciiDigit) && !said.Any(char.IsLetter) && piece.Last.Source.Lines[^1].Letters.FindLast(l => !l.Blank && l.From < piece.Box.R-.01) is { Text:")" } bracket &&
                    Near(bracket.From) > Near(piece.Box.R)) piece.Hangs = piece.Box.R-bracket.From;

            int Near(double at) => After(ends,at+near)-After(ends,at-near);
        }

        static int After(double[] places,double at)
        {
            int index = Array.BinarySearch(places,at);
            if (index < 0) return ~index;
            while (index > 0 && places[index-1] == at) index--;
            return index;
        }
    }

    // 8.5.4. Excel cuts off each text, also one that has enough room: at the edges of its cell, of its row, or of all cells on the page.
    static FlowRoom? Cutting(FlowSheet sheet,Line line)
    {
        if (line.Letters.Find(l => !l.Blank)?.Mark.Look is not { } look) return null;
        var (x,y,r,t) = look.Clip;
        // The upper and the left edge of a cell are a little outside of it.
        return r-x > .97*sheet.Width && t-y > .97*sheet.Height ? null : new(x-.4,y-.4,r,t);
    }

    // Lines below each other that are cut off at other places stand in different cells.
    IEnumerable<Thing> Rowwise(Thing thing)
    {
        if (thing.Text is not { Flat:true, Rows:>1, Cap:null } text) return [thing];
        var lines = text.Source.Lines;
        var begins = new HashSet<int>();
        for (int i = 1; i < lines.Count; i++)
            if (Cutting(text.Sheet,lines[i-1]) is { } above && Cutting(text.Sheet,lines[i]) is { } own && above != own && (Off(above,lines[i]) || Off(own,lines[i-1]))) begins.Add(i);
        return begins.Count == 0 ? [thing] : Cut(text,begins).Select(Seen);

        static bool Off(FlowRoom room,Line line) => -line.Level-.35*line.Size is var middle && (middle < room.Top || middle > room.Bottom);
    }

    // What the edges at which the texts are cut off tell about their cells.
    void Trim(CellStrip strip)
    {
        foreach (var piece in strip.Pieces)
        {
            piece.Cut = Cutting(strip.Sheet,piece.First.Source.Lines[0]);
            // Nothing is seen of what is above or below its cell.
            if (piece.Cut is { } room && piece.Box is var box && Math.Max(box.Y,room.Top) is var upper && Math.Min(box.T,room.Bottom) is var lower && lower > upper+1) piece.Box = (box.X,upper,box.R,lower);
        }
        FlowRoom[] all = [.. strip.Pieces.Select(p => p.Cut).OfType<FlowRoom>().Distinct()];
        if (all.Length == 0) return;
        FlowRoom area = new(all.Min(r => r.Left),all.Min(r => r.Top),all.Max(r => r.Right),all.Max(r => r.Bottom));
        // No cell has things beside each other. Printed numbers of the rows are left of what the others share.
        FlowRoom[] spans = [area,.. strip.Pieces.Where(p => p.Cut != null && p.Turns == 0).GroupBy(p => p.Cut!.Value).Where(g => g.Min(p => p.Box.R) < g.Max(p => p.Box.X)).Select(g => g.Key)];
        FlowRoom[] wide = Array.FindAll(all,r => Array.Exists(spans,s => Math.Abs(s.Left-r.Left) < 1 && Math.Abs(s.Right-r.Right) < 1));
        // Such a row is as wide as all of them together, and has no other one within it.
        if (wide.Length > 1) strip.Levels.AddRange(wide.Where(r => !Array.Exists(wide,o => o != r && o.Top > r.Top-1 && o.Bottom < r.Bottom+1)).Select(r => (r.Top,r.Bottom)));
        // The lines of a cell are one text.
        foreach (var own in strip.Pieces.Where(p => p.First.Flat && p.Turns == 0 && p.Cut is { } cut && Array.IndexOf(wide,cut) < 0).GroupBy(p => p.Cut!.Value).ToArray())
        {
            CellPiece[] parts = [.. own.OrderBy(p => p.First.First)];
            if (parts.Length < 2) continue;
            foreach (var part in parts[1..])
            {
                for (int i = 0; i < part.Texts.Count; i++) parts[0].Texts.Add(i == 0 ? Next(parts[0].Texts[^1],part.Texts[0]) : part.Texts[i]);
                parts[0].Box = ContentTrace.Union(parts[0].Box,part.Box);
                strip.Pieces.Remove(part);
            }
            Line[] lines = [.. parts[0].Texts.SelectMany(t => t.Text.Source.Lines)];
            double Spread(Func<Line,double> at) => lines.Max(at)-lines.Min(at);
            parts[0].Alignment = Spread(l => l.From) < 1 ? PdfTextAlignment.Left : Spread(l => l.To) < 1 ? PdfTextAlignment.Right : Spread(l => (l.From+l.To)/2) < 1 ? PdfTextAlignment.Center : parts[0].Alignment;
        }
        foreach (var piece in strip.Pieces)
        {
            if (piece.Cut is not { } cut || Array.IndexOf(wide,cut) >= 0) continue;
            piece.Level = (cut.Top,cut.Bottom);
            // A text that goes over the cells beside it can be cut off behind them. One that has enough room there stands in cells that are one, and so do several lines.
            if (piece.Room == null && piece.First.Flat && (!piece.Single || piece.Box.X > cut.Left && piece.Box.R < cut.Right-1)) piece.Room = cut;
            if (piece.Room != cut || !piece.Single || piece.Box.X-cut.Left < 1.2*piece.Size) continue;
            // Its cell tells how it is aligned.
            if (Math.Abs(piece.Box.X-cut.Left-(cut.Right-piece.Box.R)) < 1.6) piece.Alignment = PdfTextAlignment.Center;
            else if (cut.Right-piece.Box.R < .35*piece.Size) piece.Alignment = PdfTextAlignment.Right;
        }
    }

    // Each cell of Excel holds one text. What stands below a part of it goes on from there if its first word had no room behind that.
    CellText Next(CellText above,CellText below)
    {
        if (!Exact || below.Beside || above.Text is not { Flat:true, Backwards:false } || !below.Text.Flat) return below;
        var (line,next) = (above.Text.Source.Lines[^1],below.Text.Source.Lines[0]);
        return below.Text.First-above.Text.Last is var way && way > 0 && way < 1.6*line.Size && Cutting(above.Text.Sheet,line) is { } cut && cut == Cutting(below.Text.Sheet,next) && !above.Text.Ends(line,next) ? below with { On = true } : below;
    }

    // Where a row would begin and end that holds nothing but this.
    static (double Top,double Bottom) High(CellPiece piece) => piece.First.Flat ? (piece.First.First-.98*piece.Size,piece.Last.Last+.3*piece.Last.Source.Lines[^1].Size) : (piece.Box.Y-1,piece.Box.T+1);

    // The edges of the rows. What stands above something else is in another row than that, and lines and colors begin and end at an edge.
    /// <param name="strips">Parts with the same rows.</param>
    /// <param name="most">How high a row can be.</param>
    /// <param name="usual">How high one is that nobody has changed.</param>
    void LayRows(List<CellStrip> strips,double most,double usual)
    {
        bool printed = Printed(strips[0].Sheet);
        List<EdgeClaim> claims = [];
        List<EdgeCut> cuts = [];
        double top = strips[0].Top ?? -1000, last = strips[0].Sheet.Height+1000;
        CellPiece[] pieces = [.. strips.SelectMany(s => s.Pieces)];
        var known = strips.SelectMany(s => s.Levels).Distinct().ToArray();
        foreach (var level in known)
            foreach (var piece in pieces)
                if (piece.Level == null && (piece.Box.Y+piece.Box.T)/2 is var middle && middle > level.Top && middle < level.Bottom) piece.Level = level;
        // What stands beside a text whose row the page tells is in the same row.
        foreach (var level in pieces.Select(p => p.Level).OfType<(double Top,double Bottom)>().Distinct().OrderBy(l => l.Bottom-l.Top))
        {
            CellPiece[] own = [.. pieces.Where(p => p.Level == null && p.Room == null && p.Box.Y > level.Top-1 && p.Box.T < level.Bottom+1)];
            if (own.Length != 0 && own.Min(p => p.Box.T) > own.Max(p => p.Box.Y))
                foreach (var piece in own) piece.Level = level;
        }
        // What is drawn in the middle of a row that the page tells is no edge.
        bool Amid(double at,double most) => Array.Exists(known,l => at > l.Top+most && at < l.Bottom-most);
        foreach (var rule in strips.SelectMany(s => s.Rules))
            if ((rule.Across ? rule.At : rule.From) < top-1 || rule.Across && Amid(rule.At,1.2)) continue;
            else if (rule.Across) claims.Add(new(rule.At-.8,rule.At+.8,rule.At,.05));
            else foreach (double end in new[] { rule.From,rule.To }) claims.Add(new(end-3,end+3,end,.01));
        foreach (var surface in strips.SelectMany(s => s.Surfaces))
            foreach (double at in new[] { surface.Box.Y,surface.Box.T })
                if (at > top-1 && !Amid(at,1.8)) claims.Add(new(at-1.2,at+1.2,at,.03));
        foreach (var (begin,end) in pieces.Where(p => p.Cut != null).Select(p => (p.Cut!.Value.Top,p.Cut.Value.Bottom)).Distinct())
        {
            // A line on an edge can be so thick that the color of the cell begins behind it.
            if (begin > top-1) claims.Add(new(begin-1.4,begin+.8,begin,.05));
            if (end > top-1) claims.Add(new(end-.8,end+1.4,end,.05));
        }
        CellPiece[] free = [.. pieces.Where(p => p.Room == null).OrderBy(p => p.Box.Y)];
        CellPiece[] ends = [.. free.OrderBy(p => p.Box.T)];
        int passed = 0;
        // The rows that begin below others, and how much more room is between them than they need.
        List<(CellPiece Above,double Bottom,double Begin,CellPiece Piece)> below = [];
        foreach (var piece in free)
        {
            double size = piece.Size, begin = piece.Level?.Top ?? High(piece).Top;
            while (passed < ends.Length && ends[passed].Box.T <= piece.Box.Y+.12*size) passed++;
            if (passed != 0 && (piece.Level == null || ends[passed-1].Level != piece.Level))
            {
                var above = ends[passed-1];
                double from = above.Box.T, bottom = above.Level?.Bottom ?? Math.Min(High(above).Bottom,(from+piece.Box.Y)/2+.2*size);
                // A cell can go on beside those below it.
                if (bottom > piece.Box.Y) bottom = Math.Min(High(above).Bottom,(from+piece.Box.Y)/2+.2*size);
                if (begin < from) begin = Math.Max(from,High(piece).Top);
                below.Add((above,bottom,begin,piece));
            }
            if (piece.Rows == 1) cuts.Add(new(piece.Box.Y+1,piece.Box.T-1,5));
            else cuts.Add(new(piece.Box.Y,piece.Box.T,.3));
        }
        // An empty row stays where the page has room for one.
        double Least(CellPiece piece) => printed ? .7*piece.Size : Math.Max(.7*piece.Size,.9*usual);
        foreach (var frame in strips.SelectMany(s => s.Frames))
        {
            if (free.Where(p => p.Box.T <= frame.Top+1).MaxBy(p => p.Box.T) is { Level:null } above && High(above).Bottom is var end && frame.Top-end > Least(above)) claims.Add(new(above.Box.T,(end+frame.Top)/2,end,.02));
            if (free.Where(p => p.Box.Y >= frame.Bottom-1).MinBy(p => p.Box.Y) is { Level:null } next && High(next).Top is var start && start-frame.Bottom > Least(next)) claims.Add(new((start+frame.Bottom)/2,next.Box.Y,start,.02));
        }
        List<(double Begin,double Gap)> rows = [];
        foreach (var (_,bottom,begin,_) in below.OrderBy(b => b.Begin))
            if (rows.Count == 0 || begin-rows[^1].Begin > 1) rows.Add((begin,begin-bottom));
        var order = Comparer<(double Begin,double)>.Create((a,b) => a.Begin.CompareTo(b.Begin));
        foreach (var (above,bottom,begin,piece) in below)
        {
            double gap = begin-bottom, middle = (bottom+begin)/2, from = above.Box.T;
            int at = rows.BinarySearch((begin,0),order);
            if (at < 0) at = ~at-1;
            // What follows at the same distance again and again are high rows.
            bool even = !printed && (at > 0 && Math.Abs(rows[at-1].Gap-gap) < 1 || at+1 < rows.Count && Math.Abs(rows[at+1].Gap-gap) < 1 ||
                above.Last.Sheet == piece.First.Sheet && piece.First.Sheet.Reading.Follows(above.Last.Source.Lines[^1],piece.First.Source.Lines[0]));
            if (even || gap < Least(piece)) claims.Add(new(from,Math.Max(from+.1,piece.Box.Y),bottom,.02));
            else
            {
                claims.Add(new(from,middle,bottom,.02));
                claims.Add(new(middle,piece.Box.Y,begin,.02));
            }
        }
        if (pieces.Length != 0)
        {
            var (first,lowest) = (pieces.MinBy(p => p.Box.Y)!,pieces.MaxBy(p => p.Box.T)!);
            // Rows without anything can stand at the top of a page.
            double begin = first.Level?.Top ?? High(first).Top;
            if (top > -1000 && begin-top > .7*first.Size) claims.Add(new(top-.8,top+.8,top,.05));
            else if (top > -1000) begin = Math.Min(top,first.Box.Y);
            double begins = strips.SelectMany(s => s.Figures).Select(f => f.Box.Y).DefaultIfEmpty(double.MaxValue).Min();
            // A picture above the first text has a row of its own.
            if (top == -1000 && begins < begin-.7*first.Size)
            {
                claims.Add(new(-1000,begins+.1,begins,.02));
                claims.Add(new(begins+1,first.Box.Y,begin,.02));
            }
            else claims.Add(new(-1000,first.Box.Y,begin,.02));
            claims.Add(new(lowest.Box.T,last,lowest.Level?.Bottom ?? High(lowest).Bottom,.02));
        }
        else if (top > -1000 && claims.Count != 0 && claims.Min(c => c.At)-top > 6) claims.Add(new(top-.8,top+.8,top,.05));
        if (pieces.Length == 0)
            foreach (var figure in strips.SelectMany(s => s.Figures))
            {
                claims.Add(new(-1000,figure.Box.Y+1,Math.Max(top,figure.Box.Y),.02));
                claims.Add(new(figure.Box.T-1,last,figure.Box.T,.02));
            }
        double[] edges = EdgeFinder.Find(claims,cuts,1,token);
        if (edges.Length < 2) edges = [edges.FirstOrDefault(),edges.FirstOrDefault()+15];
        if (Printed(strips[0].Sheet)) edges = Evened(edges,usual,(from,to) => !Array.Exists(pieces,p => p.Room is { } room ? room.Top < to-1 && room.Bottom > from+1 : p.Level is var (upper,lower) ? upper < to-1 && lower > from+1 : p.Box.Y < to-1 && p.Box.T > from+1 && !(p.First.Flat && p.Rows == 1 && High(p) is var (up,down) && up > from-1.5 && Math.Abs(down-to) < .35*p.Size)));
        // What is higher than a row can be fills several.
        if (edges.Zip(edges.Skip(1)).Any(e => e.Second-e.First > most))
            edges = [edges[0],.. edges.Zip(edges.Skip(1)).SelectMany(e => Enumerable.Range(1,(int)Math.Ceiling((e.Second-e.First)/most)).Select(i => e.First+(e.Second-e.First)*i/Math.Ceiling((e.Second-e.First)/most)))];
        foreach (var strip in strips) strip.Edges = edges;
        foreach (var piece in pieces)
            if (piece.Room is { } room) (piece.Row,piece.LastRow) = Between(edges,room.Top,room.Bottom);
            else if (piece.Level is var (upper,lower)) (piece.Row,piece.LastRow) = Between(edges,upper,lower);
            else if (piece.First.Flat) (piece.Row,piece.LastRow) = (Place(edges,piece.First.First-.3*piece.Size),Place(edges,piece.Last.Last-.3*piece.Size));
            else (piece.Row,piece.LastRow) = (Place(edges,piece.Box.Y+1),Place(edges,piece.Box.T-1));
    }

    // Between which edges a place lies.
    static int Place(double[] edges,double at)
    {
        int index = Array.BinarySearch(edges,at);
        return Math.Clamp(index < 0 ? ~index-1 : index,0,edges.Length-2);
    }

    // The first one and the last one of the rows or columns between two places that are edges, or close to one.
    static (int First,int Last) Between(double[] edges,double from,double to)
    {
        int first = Nearest(edges,from), last = Nearest(edges,to)-1;
        first = Math.Min(first,edges.Length-2);
        return (first,Math.Max(first,last));
    }

    static int Nearest(double[] edges,double at)
    {
        int next = Place(edges,at);
        return at-edges[next] <= edges[next+1]-at ? next : next+1;
    }
}
