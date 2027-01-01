using System.Collections.Concurrent;
using System.Diagnostics;
using System.Globalization;
using FreeSlate;
using FreeSlate.Pdf;
using FreeSlate.Skia;

/// <summary>Converts PDF documents to those of Word, Excel and PowerPoint, and measures how much of a page is still where it was.</summary>
static class ConvertCheck
{
    /// <summary>A document as one for Word, or as a workbook. The request has the options, and steps of an editing session that come first.</summary>
    internal static int Convert(string source,string output,string? request,CheckSession.Payload? probe,string kind)
    {
        var wanted = request == null ? new() : EditCheck.Request<EditCheck.Editing>(request);
        using var session = EditCheck.Perform(EditCheck.Start(source,wanted.Password),wanted,[]);
        using var data = new MemoryStream();
        foreach (var (layer,shown) in wanted.Layers ?? []) session.Document.SetLayerVisible(layer,shown);
        if (kind == "workbook") session.Document.ToWorkbook(wanted.Workbook).Save(data);
        else if (kind == "slides") session.Document.ToPresentation(wanted.Slides).Save(data);
        else session.Document.ToWord(wanted.Word).Save(data);
        return EditCheck.Publish(data,output,probe);
    }

    sealed record Word1(string Text,int Page,double X,double Y);

    static List<Word1> Words(PdfDocument pdf)
    {
        var result = new List<Word1>();
        for (int page = 1; page <= pdf.PageCount; page++)
            foreach (var item in pdf.PageItems(page).OfType<PdfTextItem>().Where(i => i.Hidden is PdfHiddenData.None or PdfHiddenData.RecognizedText))
                foreach (var (start,end) in TextDifference.Words(item.Text))
                    if (item.Text.AsSpan(start,end-start).ContainsAnyExcept(" .,;:-_\u2013\u00a0\u2026\u00b7") && item.Places.Areas(new(start,end-start)) is [var area,..])
                        result.Add(new(string.Concat(item.Text[start..end].Select(FlowFonts.Meant)),page,area.BottomLeft.X,area.BottomLeft.Y));
        return result;
    }

    /// <summary>Each document to Word or PowerPoint, from there to PDF again, and then compared with itself.</summary>
    internal static int Round(string list,string folder,string? only,bool slides)
    {
        string ending = slides ? ".pptx" : ".docx";
        var results = new ConcurrentBag<string>();
        var names = File.ReadAllLines(list).Where(l => l.Length != 0).Select(l => l.Split('\t')).Where(p => only == null || only.Split(',').Any(o => (p.ElementAtOrDefault(1) ?? p[0]).Contains(o,StringComparison.OrdinalIgnoreCase))).ToArray();
        Directory.CreateDirectory(folder);
        Parallel.ForEach(names,new ParallelOptions { MaxDegreeOfParallelism = 12 },parts =>
        {
            string name = parts.ElementAtOrDefault(1) ?? Path.GetFileNameWithoutExtension(parts[0]), into = Path.Combine(folder,name);
            try
            {
                var time = Stopwatch.StartNew();
                using var before = PdfDocument.Open(parts[0]);
                using var limit = new CancellationTokenSource(TimeSpan.FromMinutes(3));
                using (var file = File.Create(into+ending))
                    if (slides) before.ToPresentation(null,limit.Token).Save(file);
                    else before.ToWord(null,limit.Token).Save(file);
                long took = time.ElapsedMilliseconds;
                using (var file = File.Create(into+".pdf"))
                    if (slides) PdfExport.FromPptx(into+ending,file);
                    else PdfExport.FromDocx(into+ending,file);
                using var after = PdfDocument.Open(into+".pdf");
                results.Add(Compare(name,before,after,took));
                Console.Error.WriteLine(name);
            }
            catch (Exception e) { results.Add($"{name}\tFAIL {e.GetType().Name}: {e.Message.Split('\n')[0]} {e.StackTrace?.Split('\n').FirstOrDefault(l => l.Contains("FreeSlate"))?.Trim()}"); }
        });
        foreach (string line in results.Order(StringComparer.Ordinal)) Console.WriteLine(line);
        return 0;
    }

    /// <summary>What a workbook shows: each text with its cell, and which one follows it in its row and in its column.</summary>
    sealed record Shown(List<(string Text,bool Number)> Cells,List<(string,string,bool)> Pairs)
    {
        internal static Shown Of(Workbook book,Func<string,bool>? printed)
        {
            var result = new Shown([],[]);
            foreach (var sheet in book.Sheets.Where(s => s is { HasCells:true, Visibility:FreeSlate.Xlsx.SheetVisibility.Visible }))
            {
                var above = new Dictionary<int,string>();
                foreach (var row in sheet.FilledCells().GroupBy(c => c.Row))
                {
                    if (sheet.IsRowHidden(row.Key)) continue;
                    string? before = null;
                    foreach (var cell in row.OrderBy(c => c.Column))
                    {
                        if (sheet.IsColumnHidden(cell.Column)) continue;
                        string text = string.Concat(sheet.Text(cell.Row,cell.Column).Where(c => !char.IsWhiteSpace(c) && c != '\u00ad'));
                        if (text.Length == 0 || printed?.Invoke(text) == false) continue;
                        // A number that was a text before is written as in the language of the workbook.
                        text = text.Replace(',','.');
                        result.Cells.Add((text,cell.Value.IsNumber));
                        if (before != null) result.Pairs.Add((before,text,true));
                        if (above.TryGetValue(cell.Column,out var over)) result.Pairs.Add((over,text,false));
                        before = above[cell.Column] = text;
                    }
                }
            }
            return result;
        }
    }

    /// <summary>Each document to a workbook, and that compared with the one that was printed. A line of the list has the document, a name and that workbook.</summary>
    internal static int Workbooks(string list,string folder,string? only)
    {
        var results = new ConcurrentBag<string>();
        var names = File.ReadAllLines(list).Where(l => l.Length != 0).Select(l => l.Split('\t')).Where(p => only == null || only.Split(',').Any(o => p[1].Contains(o,StringComparison.OrdinalIgnoreCase))).ToArray();
        Directory.CreateDirectory(folder);
        Parallel.ForEach(names,new ParallelOptions { MaxDegreeOfParallelism = 12 },parts =>
        {
            string name = parts[1], into = Path.Combine(folder,name+".xlsx");
            try
            {
                var time = Stopwatch.StartNew();
                using var pdf = PdfDocument.Open(parts[0]);
                using var limit = new CancellationTokenSource(TimeSpan.FromMinutes(3));
                var made = pdf.ToWorkbook(null,limit.Token);
                using (var file = File.Create(into)) made.Save(file);
                long took = time.ElapsedMilliseconds;
                if (parts.Length < 3) results.Add($"{name}\tsheets {made.Sheets.Count}\tms {took}");
                else
                {
                    var pages = Enumerable.Range(1,pdf.PageCount).Select(p => string.Concat(pdf.PageItems(p).OfType<PdfTextItem>().Select(i => string.Concat(i.Text.Where(c => !char.IsWhiteSpace(c) && c != '\u00ad'))+"\n"))).ToArray();
                    var book = Workbook.Open(parts[2]);
                    book.Culture = FreeSlate.Xlsx.Culture.DeDE;
                    var before = Shown.Of(book,t => Array.Exists(pages,p => p.Contains(t)));
                    var back = Workbook.Open(into);
                    back.Culture = book.Culture;
                    var after = Shown.Of(back,null);
                    File.WriteAllLines(Path.ChangeExtension(into,"txt"),[.. Other("cell",before.Cells.ConvertAll(c => c.Text),after.Cells.ConvertAll(c => c.Text)),
                        .. Other("pair",before.Pairs.ConvertAll(p => p.Item1+(p.Item3 ? " > " : " v ")+p.Item2),after.Pairs.ConvertAll(p => p.Item1+(p.Item3 ? " > " : " v ")+p.Item2)),
                        .. Other("number",[.. before.Cells.Where(c => c.Number).Select(c => c.Text)],[.. after.Cells.Where(c => c.Number).Select(c => c.Text)])]);
                    results.Add(name+"\t"+Match("cells",before.Cells.ConvertAll(c => c.Text),after.Cells.ConvertAll(c => c.Text))+"\t"+Match("pairs",before.Pairs,after.Pairs)+"\t"+
                        Match("numbers",[.. before.Cells.Where(c => c.Number).Select(c => c.Text)],[.. after.Cells.Where(c => c.Number).Select(c => c.Text)])+
                        $"\tsheets {made.Sheets.Count}\tpages {pdf.PageCount}\tmerged {made.Sheets.Sum(s => s.MergedRanges.Count)}\tcolumns {made.Sheets.Max(s => s.UsedRange?.LastColumn+1 ?? 0)}\tms {took}{(book.Sheets.Any(s => s.HasCells && s.PageSetup.Headings) ? "\theadings" : "")}");
                }
            }
            catch (Exception e) { results.Add($"{name}\tFAIL {e.GetType().Name}: {e.Message.Split('\n')[0]} {e.StackTrace?.Split('\n').FirstOrDefault(l => l.Contains("FreeSlate"))?.Trim()}"); }
        });
        foreach (string line in results.Order(StringComparer.Ordinal)) Console.WriteLine(line);
        return 0;

        static IEnumerable<string> Other(string what,List<string> before,List<string> after)
        {
            var counts = new Dictionary<string,int>();
            foreach (string one in before) counts[one] = counts.GetValueOrDefault(one)+1;
            foreach (string one in after) counts[one] = counts.GetValueOrDefault(one)-1;
            return counts.Where(c => c.Value != 0).OrderBy(c => c.Value < 0).Select(c => $"{(c.Value > 0 ? "lost" : "new")} {what} {Math.Abs(c.Value)} {c.Key}");
        }

        // How many there are before, how many afterwards, and how many are the same.
        static string Match<T>(string what,List<T> before,List<T> after) where T : notnull
        {
            var counts = new Dictionary<T,int>();
            foreach (var one in before) counts[one] = counts.GetValueOrDefault(one)+1;
            int same = 0;
            foreach (var one in after)
                if (counts.GetValueOrDefault(one) is > 0 and var left) (counts[one],same) = (left-1,same+1);
            return string.Create(CultureInfo.InvariantCulture,$"{what} {before.Count}/{after.Count}/{same} {(before.Count+after.Count == 0 ? 1 : 2d*same/(before.Count+after.Count)):0.000}");
        }
    }

    internal static int Same(string first,string second)
    {
        using var before = PdfDocument.Open(first);
        using var after = PdfDocument.Open(second);
        Console.WriteLine(Compare(Path.GetFileNameWithoutExtension(first),before,after,0));
        return 0;
    }

    static string Compare(string name,PdfDocument before,PdfDocument after,long took)
    {
        var (a,b) = (Words(before),Words(after));
        var counts = new Dictionary<string,int>();
        foreach (var word in a) counts[word.Text] = counts.GetValueOrDefault(word.Text)+1;
        foreach (var word in b) counts[word.Text] = counts.GetValueOrDefault(word.Text)-1;
        int lost = counts.Values.Where(v => v > 0).Sum(), extra = -counts.Values.Where(v => v < 0).Sum();
        double order = a.Count == 0 ? 1 : 1-(double)TextDifference.Between(a.ConvertAll(w => w.Text),b.ConvertAll(w => w.Text),default).Sum(c => c.CountBefore)/a.Count;
        // Each word with the closest one of the same page that says the same.
        var ways = new List<(double X,double Y)>();
        var others = b.GroupBy(w => (w.Page,w.Text)).ToDictionary(g => g.Key,g => g.ToList());
        foreach (var group in a.GroupBy(w => (w.Page,w.Text)))
        {
            if (!others.TryGetValue(group.Key,out var there)) continue;
            foreach (var word in group.OrderBy(w => there.Min(o => Math.Abs(o.X-w.X)+Math.Abs(o.Y-w.Y))))
            {
                if (there.Count == 0) break;
                var other = there.MinBy(o => Math.Abs(o.X-word.X)+Math.Abs(o.Y-word.Y))!;
                there.Remove(other);
                ways.Add((Math.Abs(other.X-word.X),Math.Abs(other.Y-word.Y)));
            }
        }
        double[] dx = [.. ways.Select(w => w.X).Order()], dy = [.. ways.Select(w => w.Y).Order()];
        static double At(double[] values,double share) => values.Length == 0 ? 0 : values[(int)(share*(values.Length-1))];
        double still = a.Count == 0 ? 1 : (double)ways.Count(w => w.X < 1.5 && w.Y < 1.5)/a.Count, near = a.Count == 0 ? 1 : (double)ways.Count(w => w.X < 6 && w.Y < 6)/a.Count;
        return string.Create(CultureInfo.InvariantCulture,$"{name}\tpages {before.PageCount}/{after.PageCount}\twords {a.Count}\tlost {lost}\textra {extra}\torder {order:0.000}\tpage {(a.Count == 0 ? 1 : (double)ways.Count/a.Count):0.000}\tstill {still:0.000}\tnear {near:0.000}\tdx {At(dx,.5):0.0} {At(dx,.9):0.0}\tdy {At(dy,.5):0.0} {At(dy,.9):0.0}\tms {took}");
    }
}
