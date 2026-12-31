using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Pdf;

/// <summary>Writes the sheets made of pages as a workbook.</summary>
sealed partial class WorkbookWriter
{
    readonly CancellationToken token;
    readonly FlowDocument flow;
    readonly Workbook book;
    readonly CellFont usual;
    /// <summary>What tells numbers from texts, if that is wanted.</summary>
    readonly CellNumbers? numbers;

    WorkbookWriter(FlowDocument flow,List<CellSheet> sheets,PdfWorkbookOptions options,CancellationToken token)
    {
        (this.token,this.flow,sketches) = (token,flow,new(flow,token));
        if (options.Numbers) numbers = new(sheets.SelectMany(s => s.Pieces).Where(p => p.Single).Select(p => p.Said),flow.Language,options.Culture);
        book = Workbook.Create([.. sheets.Select(s => s.Name)]);
        // The look of most letters is that of cells without one of their own.
        var look = sheets.SelectMany(s => s.Pieces.Select(p => (p.First.Look.Font,Size:Rounded(p.First.Look.Size,s.Scale),p.Said.Length))).GroupBy(p => (p.Font,p.Size)).MaxBy(g => g.Sum(p => p.Length))?.Key ?? ("Calibri",11);
        book.ChangeNamedStyle("Normal",new() { FontName = look.Item1, FontSize = look.Item2 });
        usual = book.Styles.DefaultFont;
        metrics = new(book);
        step = new Xlsx.Printing.SheetPrint(book.Sheets[0]).IndentStep*Xlsx.Printing.Paper.Point;
        homes = sheets.SelectMany(s => s.Pages.Select(p => (Sheet:s,Page:p))).ToLookup(h => h.Page.Sheet.Number);
        standing = sheets.SelectMany(s => s.Pieces.SelectMany(p => p.Texts.Concat(p.Rest).Select(t => t.Text.Sheet).Distinct().Select(on => (On:on,Sheet:s,Piece:p)))).ToLookup(p => p.On,p => (p.Sheet,p.Piece));
    }

    // The size of letters before the sheet was printed smaller.
    internal static double Rounded(double size,double scale)
    {
        double own = size/scale, whole = Math.Round(own);
        return Math.Clamp(scale < 1 && Math.Abs(own-whole) < .02*own+.1 ? whole : Math.Round(own*2,MidpointRounding.AwayFromZero)/2,1,409);
    }

    internal static Workbook Write(FlowDocument flow,PdfWorkbookOptions options,CancellationToken token)
    {
        var sheets = flow.Cells(options.Sheets);
        var writer = new WorkbookWriter(flow,sheets,options,token);
        int pages = 0;
        for (int i = 0; i < sheets.Count; i++)
        {
            writer.Write(writer.book.Sheets[i],sheets[i]);
            writer.Print(writer.book.Sheets[i],sheets[i],pages);
            pages += sheets[i].Pages.Count;
        }
        return writer.book;
    }

    void Write(Worksheet to,CellSheet sheet)
    {
        token.ThrowIfCancellationRequested();
        scale = sheet.Scale;
        fonts.Clear();
        backwards = sheet.Backwards;
        if (to == book.Sheets[0]) forwards = !backwards;
        if (backwards) to.View = to.View with { RightToLeft = true };
        Size(to,sheet);
        foreach (var (row,column,last,ground) in Runs(sheet.Grounds)) to.Format(new RangeRef(row,column,row,last),new FormatChange { Fill = ground.Fill });
        var values = Numbers(sheet);
        foreach (var piece in sheet.Pieces) Write(to,piece,values.GetValueOrDefault(piece));
        to.AddHyperlinks([.. Links(sheet).Take(MostLinks)]);
        foreach (var (row,column,last,edge) in Runs(sheet.Above)) Line(to,row,column,last,edge,across:true);
        foreach (var (place,edge) in sheet.Before) Line(to,place.Row,place.Column,place.Column,edge,across:false);
        foreach (var (row,column,last,edge) in Runs(sheet.Tops)) Line(to,row,column,last,edge,across:true,own:true);
        foreach (var (place,edge) in sheet.Starts) Line(to,place.Row,place.Column,place.Column,edge,across:false,own:true);
        Widen(to,values);
        foreach (var bars in sheet.Strips.SelectMany(s => s.Bars))
        {
            CellPiece[] own = [.. sheet.Pieces.Where(p => p.Texts.Count == 1 && bars.Numbers.Contains(p.First))];
            if (own.Length < 3 || own.Any(p => p.Column != own[0].Column || !values.ContainsKey(p))) continue;
            to.AddConditionalFormat(new RangeRef(own.Min(p => p.Row),own[0].Column,own.Max(p => p.Row),own[0].Column),ConditionalRule.DataBar(new DataBarLook
            {
                Color = StyleColor.FromRgb(bars.Color), Gradient = bars.Gradient, Border = bars.Border is { } line ? StyleColor.FromRgb(line) : null,
                NegativeColor = bars.Below is { } below ? StyleColor.FromRgb(below) : StyleColor.FromRgb(0xff0000), NegativeBorder = bars.Border != null && bars.Below is { } around ? StyleColor.FromRgb(around) : null
            }));
        }
        Draw(to,sheet);
        Discuss(to,sheet);
    }

    // A number that is wider than its column would only be shown as a row of crosses.
    static void Widen(Worksheet to,Dictionary<CellPiece,(double Value,string Code)> values)
    {
        foreach (var column in values.Keys.GroupBy(p => p.LastColumn))
        {
            double had = to.ColumnWidth(column.Key), wide = had;
            foreach (var piece in column)
                while (wide < Math.Min(255,1.6*had+4) && to.Text(piece.Row,piece.Column) is ['#',..] shown && shown.Trim('#').Length == 0) to.SetColumnWidth(column.Key,column.Key,wide += .5);
        }
    }

    // Cells beside each other that have the same, as one.
    static IEnumerable<(int Row,int Column,int Last,T What)> Runs<T>(Dictionary<(int Row,int Column),T> all)
    {
        (int Row,int Column,int Last,T What)? open = null;
        foreach (var ((row,column),what) in all.OrderBy(p => p.Key.Row).ThenBy(p => p.Key.Column))
        {
            if (open is var (r,from,to,known) && r == row && to == column-1 && EqualityComparer<T>.Default.Equals(known,what)) open = (r,from,column,known);
            else
            {
                if (open is { } done) yield return done;
                open = (row,column,column,what);
            }
        }
        if (open is { } left) yield return left;
    }

    /// <param name="own">Whether the line belongs to the cells behind it, as at the beginning of a page.</param>
    static void Line(Worksheet to,int row,int column,int last,FlowEdge edge,bool across,bool own = false)
    {
        var style = edge.Stroke switch
        {
            FlowStroke.Dashed => edge.Width < 1.1 ? BorderStyle.Dashed : BorderStyle.MediumDashed, FlowStroke.Dotted => edge.Width < .4 ? BorderStyle.Hair : BorderStyle.Dotted,
            _ => edge.Width < 1.1 ? BorderStyle.Thin : edge.Width < 1.9 ? BorderStyle.Medium : BorderStyle.Thick
        };
        var color = StyleColor.FromRgb(edge.Color);
        // The line below the last row belongs to the cells above it.
        if (across) to.LineCells(row == 0 || own ? new RangeRef(row,column,row,last) : new RangeRef(row-1,column,row-1,last),row == 0 || own ? BorderSides.Top : BorderSides.Bottom,style,color,both:own);
        else to.LineCells(column == 0 || own ? new RangeRef(row,column,row,column) : new RangeRef(row,column-1,row,column-1),column == 0 || own ? BorderSides.Left : BorderSides.Right,style,color,both:own);
    }

    // Which of the texts are numbers.
    Dictionary<CellPiece,(double Value,string Code)> Numbers(CellSheet sheet)
    {
        var result = new Dictionary<CellPiece,(double,string)>();
        if (numbers == null) return result;
        CellPiece[] all = [.. sheet.Pieces.Where(p => p.Rows == 1 && p.Rest.Count == 0 && !p.Texts.Exists(t => t.Text.Runs.Exists(r => r.Look.Script != 0 && r.Start < t.End && r.End > t.Start)))];
        numbers.Enter(all.Select(p => p.Said));
        foreach (var column in all.GroupBy(p => p.Column))
        {
            // Numbers that begin with zeros are names of something, and so are those as long as they are below them and above them.
            var names = column.Select(p => p.Said.Trim()).Where(s => s.Length > 1 && s[0] == '0' && s.All(char.IsAsciiDigit)).Select(s => s.Length).ToHashSet();
            bool hosts = column.Any(p => CellNumbers.Address(p.Said) && numbers.Read(p.Said) == null);
            foreach (var piece in column)
                if (piece.Said.Trim() is var said && !(names.Contains(said.Length) && said.All(char.IsAsciiDigit)) && !(hosts && CellNumbers.Address(said)) && numbers.Read(said) is { } number) result[piece] = number;
            // A number looks like those above it and below it, also if it gets more digits later or is less than nothing.
            CellPiece[] own = [.. column.Where(result.ContainsKey)];
            bool parts = own.Any(p => result[p].Item2.Contains("#,##0",StringComparison.Ordinal)) && own.All(p => Math.Abs(result[p].Item1) is < 1000 or >= 1900 and < 2100 || result[p].Item2.Contains("#,##0",StringComparison.Ordinal));
            double hangs = own.Length == 0 ? 0 : own.Max(p => p.Hangs);
            foreach (var piece in own)
            {
                var (value,code) = result[piece];
                if (parts && Math.Abs(value) < 1000) code = CellNumbers.Parted(code);
                if (hangs > 0 && (piece.Hangs > 0 || piece.Alignment == PdfTextAlignment.Right))
                {
                    code = CellNumbers.Bracketed(code);
                    // The room of the bracket is a part of the number now.
                    if (piece.Hangs == 0) piece.Inset = Math.Max(0,piece.Inset-hangs);
                }
                result[piece] = (value,code);
            }
        }
        return result;
    }

    void Write(Worksheet to,CellPiece piece,(double Value,string? Code) number)
    {
        var range = new RangeRef(piece.Row,piece.Column,piece.LastRow,piece.LastColumn);
        var runs = Said(piece);
        if (runs.Count == 0) return;
        if (piece.Merged) to.Merge(range);
        bool counts = number.Code != null;
        if (counts) to.SetValue(piece.Row,piece.Column,number.Value);
        else if (runs.Count == 1) to.SetValue(piece.Row,piece.Column,runs[0].Text);
        else to.SetTextRuns(piece.Row,piece.Column,runs);
        var font = runs[0].Font;
        bool wraps = piece.Rows > 1 || piece.Rest.Count != 0 || runs.Exists(r => r.Text.Contains('\n'));
        // What fills its cell from one edge to the other has no other alignment.
        if (counts && !piece.Fills && number.Code!.Contains("* ",StringComparison.Ordinal)) (piece.Alignment,piece.Inset) = (PdfTextAlignment.Right,0);
        // A step is as wide as three spaces.
        int steps = piece.Alignment is not (PdfTextAlignment.Center or PdfTextAlignment.Justify) && piece.Turns == 0 ? Math.Clamp((int)(piece.Inset/scale/step+.3),0,250) : 0;
        to.Format(new RangeRef(piece.Row,piece.Column,piece.Row,piece.Column),new FormatChange
        {
            FontName = font.Name == usual.Name ? null : font.Name, FontSize = font.Size == usual.Size ? null : font.Size, Bold = font.Bold ? true : null, Italic = font.Italic ? true : null,
            Strike = font.Strike ? true : null, Underline = font.Underline == UnderlineStyle.None ? null : font.Underline, FontColor = font.Color,
            Fill = Marked(piece) is uint ground ? CellFill.Solid(StyleColor.FromRgb(ground)) : null,
            NumberFormat = counts ? number.Code == "General" ? null : number.Code : runs.Count == 1 && CellNumbers.Alike(runs[0].Text) ? "@" : null,
            WrapText = wraps ? true : null, TextRotation = piece.Turns switch { 1 => -90, 3 => 90, _ => null },
            Horizontal = piece.Alignment switch
            {
                PdfTextAlignment.Center => HorizontalAlignment.Center, PdfTextAlignment.Right => counts && !backwards && steps == 0 ? null : HorizontalAlignment.Right, PdfTextAlignment.Justify => HorizontalAlignment.Justify,
                _ => counts || backwards ? HorizontalAlignment.Left : null
            },
            Indent = steps == 0 ? null : steps,
            Vertical = piece.Stands switch { 0 => VerticalAlignment.Top, 1 => VerticalAlignment.Center, _ => null }
        });
    }

    // The text of a piece with the look of its parts. Signs that only serve to set lines have no use in a cell.
    List<RichTextRun> Said(CellPiece piece)
    {
        var result = new List<RichTextRun>();
        foreach (var (own,i) in piece.Texts.Concat(piece.Rest).Select((t,i) => (t,i)))
        {
            if (i != 0) Add(own.Beside || own.On ? " " : "\n",own.Text.Look);
            if (own.Text.Cap is { } cap) Add(cap.Text.Trim(),own.Text.Look);
            foreach (var (start,end,look) in own.Text.Runs)
            {
                var (from,to) = (Math.Max(start,own.Start),Math.Min(end,own.End));
                if (from >= to) continue;
                Add(string.Concat(own.Text.Text[from..to].Select((c,k) => c switch
                {
                    '\u00ad' => "", '\u00a0' or '\t' => " ", '\ufffc' => own.Text.Insets.Find(n => n.At == from+k).Inset?.Text ?? "", _ => c.ToString()
                })),look);
            }
        }
        // Spaces at the ends say nothing.
        while (result.Count != 0 && string.IsNullOrWhiteSpace(result[0].Text)) result.RemoveAt(0);
        while (result.Count != 0 && string.IsNullOrWhiteSpace(result[^1].Text)) result.RemoveAt(result.Count-1);
        if (result.Count != 0) result[0] = result[0] with { Text = result[0].Text.TrimStart() };
        if (result.Count != 0) result[^1] = result[^1] with { Text = result[^1].Text.TrimEnd() };
        // What is too long for a cell.
        for (int i = 0, had = 0; i < result.Count; had += result[i++].Text.Length)
            if (had+result[i].Text.Length > LongestText)
            {
                result[i] = result[i] with { Text = result[i].Text[..(LongestText-had)] };
                result.RemoveRange(i+1,result.Count-i-1);
            }
        return result;

        void Add(string text,FlowLook look)
        {
            if (text.Length == 0) return;
            var font = Font(look);
            if (result.Count != 0 && (result[^1].Font == font || string.IsNullOrWhiteSpace(text))) result[^1] = result[^1] with { Text = result[^1].Text+text };
            else result.Add(new(text,font));
        }
    }

    const int LongestText = 32767;
    readonly Dictionary<FlowLook,CellFont> fonts = [];
    double scale = 1;
    // Whether the first column of the sheet stands at the right.
    bool backwards;
    // Whether the first sheet runs from left to right. Measured: Excel changes the sides of the headers of those that run in the other direction than it does.
    bool forwards;
    // How far one step of an indent goes.
    readonly double step;

    CellFont Font(FlowLook look)
    {
        look = look with { Ground = null, Target = null, Spacing = 0, Wide = 100 };
        if (fonts.TryGetValue(look,out var known)) return known;
        return fonts[look] = new()
        {
            Name = look.Font, Size = Rounded(look.Size,scale), Bold = look.Bold, Italic = look.Italic, Strike = look.Through, Underline = look.Below ? UnderlineStyle.Single : UnderlineStyle.None,
            VerticalAlign = look.Script switch { 1 => FontVerticalAlign.Superscript, -1 => FontVerticalAlign.Subscript, _ => FontVerticalAlign.Baseline }, Color = look.Color == 0 ? null : StyleColor.FromRgb(look.Color)
        };
    }
}
