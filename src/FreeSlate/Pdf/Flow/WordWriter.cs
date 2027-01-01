using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Docx;
using FreeSlate.Odf;

namespace FreeSlate.Pdf;

/// <summary>ISO/IEC 29500-1, 17. Writes a flowing document as a file of Word.</summary>
sealed partial class WordWriter : FigureWriter
{
    static readonly XNamespace W = Wml.W, Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006",
        W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
    const string Kind = "application/vnd.openxmlformats-officedocument.wordprocessingml.", Main = "/word/document.xml";

    WordWriter(FlowDocument flow,CancellationToken token) : base(flow,"/word",Main,token)
    {
        remarks = flow.Remarks.SelectMany(r => new object?[] { r.From?.Text,r.To?.Text,r.Home }.OfType<object>().Distinct().Select(t => (Home:t,Remark:r))).ToLookup(r => r.Home,r => r.Remark);
    }

    internal static byte[] Write(FlowDocument flow,CancellationToken token) => new WordWriter(flow,token).Make();

    byte[] Make()
    {
        parts.Relate("/","officeDocument",Main);
        // Left and right pages are told apart in the whole document, or not at all.
        var body = new XElement(W+"body");
        FlowDocument.Margins? before = null;
        for (int i = 0; i < flow.Sections.Count; i++)
        {
            var section = flow.Sections[i];
            Add(body,section.Items);
            var ends = Ends(section,ref before);
            if (i+1 == flow.Sections.Count)
            {
                // Behind a table there always is a paragraph, and the notes at the end follow the last one.
                if (flow.EndOpens || body.LastNode is not XElement { Name.LocalName:"p" }) body.Add(Thin());
                if (flow.EndOpens) ((XElement)body.LastNode!).Element(W+"pPr")!.AddFirst(new XElement(W+"pageBreakBefore"));
                body.Add(ends);
            }
            // The last paragraph of a section says how it looks. One without text, for example a line, would not be seen any more where the next section begins below it.
            else if (body.LastNode is XElement last && last.Name == W+"p" && last.Element(W+"pPr")?.Element(W+"sectPr") == null && (last.Element(W+"r") != null || !flow.Sections[i+1].Continues)) Properties(last).Add(ends);
            else body.Add(Thin(ends));
        }
        parts.Add(Main,Kind+"document.main+xml",Root("document",body));
        AddStyles();
        AddLists();
        AddNotes(false);
        AddNotes(true);
        AddRemarks();
        AddSettings();
        AddFonts();
        return parts.ToArray();
    }

    static XElement Properties(XElement paragraph)
    {
        if (paragraph.Element(W+"pPr") is { } there) return there;
        var made = new XElement(W+"pPr");
        paragraph.AddFirst(made);
        return made;
    }

    static XElement Root(string name,params object?[] content) => new(W+name,new XAttribute(XNamespace.Xmlns+"w",W.NamespaceName),new XAttribute(XNamespace.Xmlns+"r",R.NamespaceName),
        new XAttribute(XNamespace.Xmlns+"mc",Mc.NamespaceName),new XAttribute(XNamespace.Xmlns+"w14",W14.NamespaceName),new XAttribute(XNamespace.Xmlns+"a",A.NamespaceName),
        new XAttribute(XNamespace.Xmlns+"wp",Wp.NamespaceName),new XAttribute(XNamespace.Xmlns+"wps",Wps.NamespaceName),new XAttribute(XNamespace.Xmlns+"wpg",Wpg.NamespaceName),
        new XAttribute(XNamespace.Xmlns+"pic",Pic.NamespaceName),new XAttribute(XNamespace.Xmlns+"m",M.NamespaceName),new XAttribute(Mc+"Ignorable","w14"),content);

    static string Twips(double points) => Number(points*20);
    static XElement Said(string name,string value) => new(W+name,new XAttribute(W+"val",value));
    static XAttribute At(string name,string value) => new(W+name,value);

    void Add(XElement to,List<FlowItem> items)
    {
        FlowItem? before = null;
        bool under = false;
        foreach (var item in items)
        {
            token.ThrowIfCancellationRequested();
            switch (item)
            {
                case FlowPassage passage:
                    if (passage.Sides != null && before is FlowPassage { Sides: { } sides } && passage.Before > 1 && sides.AsSpan().SequenceEqual(passage.Sides)) to.Add(Thin());
                    for (int i = 0; i < passage.Blanks.Count; i++)
                        to.Add(new XElement(W+"p",new XElement(W+"pPr",new XElement(W+"spacing",At("before","0"),At("after","0"),At("line",Twips(passage.Blanks.Step)),At("lineRule","exact")))));
                    if (passage.First.Cap is { } cap)
                    {
                        // The room above it, or the end of a page, would come between the letter and its text.
                        if (before == null && passage.Before > 1 || passage.Breaks != FlowBreak.None)
                        {
                            to.Add(Gap(passage,false));
                            (passage.Before,passage.Breaks,passage.Opens) = (0,FlowBreak.None,false);
                        }
                        to.Add(Initial(passage,cap));
                    }
                    to.Add(Paragraph(passage));
                    break;
                case FlowFigure { Body: not null } figure when boxed: to.Add(Table(Framed(figure))); break;
                case FlowFigure figure: to.Add(Paragraph(figure)); break;
                case FlowLine line:
                    // Two paragraphs with the same lines would have one box together.
                    under = before is FlowLine && !under;
                    to.Add(Paragraph(line,under));
                    break;
                case FlowTable table:
                    // Two tables become one if nothing stands between them, and a table has no space of its own above.
                    if (before is FlowTable || item.Before > 1 || item.Breaks != FlowBreak.None || item.Figures.Count != 0) to.Add(Gap(item));
                    to.Add(Table(table));
                    break;
            }
            before = item;
        }
    }

    // 17.3.1.11. A large letter beside the first lines of a text is a frame, which stands before their paragraph.
    XElement Initial(FlowPassage passage,FlowText cap)
    {
        var (text,line,look) = (passage.First,cap.Source.Lines[0],cap.Runs[0].Look);
        var lines = text.Source.Lines;
        // Its frame reaches into the last of the lines beside it. In a line of exact height the letters stand at four fifths of it.
        double step = (lines[0].Level-lines[^1].Level)/(lines.Count-1), under = cap.Last-passage.Top, high = Math.Clamp(under/.8,(text.Beside-.9)*step,(text.Beside-.1)*step), up = Math.Round(2*(.8*high-under));
        double gap = lines.Take(text.Beside).Min(l => l.From)-line.To;
        var letters = Letters(look,flow.Normal.Look) ?? new(W+"rPr");
        if (up != 0) letters.Element(W+"sz")!.AddBeforeSelf(Said("position",Number(up)));
        return new(W+"p",new XElement(W+"pPr",new XElement(W+"keepNext"),
            new XElement(W+"framePr",At("dropCap","drop"),At("lines",Number(text.Beside)),gap > .4 ? At("hSpace",Twips(gap)) : null,At("wrap","around"),At("vAnchor","text"),At("hAnchor","text")),
            new XElement(W+"spacing",At("before","0"),At("after","0"),At("line",Twips(high)),At("lineRule","exact")),new XElement(W+"ind",At("left",Twips(passage.Left)),At("firstLine","0")),
            new XElement(W+"textAlignment",At("val","baseline")),new XElement(letters)),new XElement(W+"r",letters,new XElement(W+"t",cap.Text.Trim())));
    }

    // A paragraph that says nothing, as high as the room it stands for.
    XElement Gap(FlowItem item,bool anchors = true) => new(W+"p",new XElement(W+"pPr",item.Breaks == FlowBreak.Page ? new XElement(W+"pageBreakBefore") : null,
        new XElement(W+"spacing",At("before","0"),At("after","0"),At("line",Twips(Math.Max(1,item.Before))),At("lineRule","exact")),new XElement(W+"rPr",Said("sz","2"),Said("szCs","2"))),
        item.Breaks == FlowBreak.Column ? new XElement(W+"r",new XElement(W+"br",At("type","column"))) : null,anchors ? Anchors(item,item.Sheet) : null);

    // What has a place of its own on a page.
    IEnumerable<XElement> Anchors(FlowItem item,FlowSheet sheet) => item.Figures.Where(f => f.Sheet == sheet).Select(f => new XElement(W+"r",Anchored(f,item)));

    // 17.3.1.24. A line that parts two paragraphs is the upper border of an empty one.
    XElement Paragraph(FlowLine line,bool under)
    {
        var rule = line.Rule;
        return new(W+"p",new XElement(W+"pPr",line.Breaks == FlowBreak.Page && !line.Opens ? new XElement(W+"pageBreakBefore") : null,
            new XElement(W+"pBdr",Border(under ? "bottom" : "top",new(rule.Width,rule.Color,rule.Stroke))),
            new XElement(W+"spacing",At("before",Twips(line.Before)),At("after",Twips(line.After)),At("line","20"),At("lineRule","exact")),
            new XElement(W+"ind",At("left",Twips(rule.From-line.Room.Left)),At("right",Twips(line.Room.Right-rule.To))),new XElement(W+"rPr",Said("sz","2"),Said("szCs","2"))),
            Break(line),Anchors(line,line.Sheet),Remarked(line));
    }

    // A figure in a line of its own.
    XElement Paragraph(FlowFigure figure)
    {
        double left = figure.Box.X-figure.Room.Left, right = figure.Room.Right-figure.Box.R;
        bool centered = Math.Abs(left-right) < 2.4 && left > 2, ends = !centered && Math.Abs(right) < 1.6 && left > 2;
        var said = new XElement(W+"pPr");
        if (figure.Breaks == FlowBreak.Page && !figure.Opens) said.Add(new XElement(W+"pageBreakBefore"));
        said.Add(new XElement(W+"spacing",At("before",Twips(figure.Before)),At("after",Twips(figure.After)),At("line",figure.Empty ? "20" : "240"),At("lineRule",figure.Empty ? "exact" : "auto")));
        if (!figure.Empty && !centered && !ends && Math.Abs(left) > .4) said.Add(new XElement(W+"ind",At("left",Twips(left))));
        var alignment = centered ? PdfTextAlignment.Center : ends ? PdfTextAlignment.Right : PdfTextAlignment.Left;
        if (alignment != flow.Normal.Alignment) said.Add(Said("jc",Aligned(alignment)));
        // The sign for the end of the paragraph must not make the line higher, and neither must the letters that could stand beside the drawing.
        XElement Small() => new(W+"rPr",Said("sz","2"),Said("szCs","2"));
        said.Add(Small());
        return new(W+"p",said,Break(figure),Anchors(figure,figure.Sheet),
            figure.Empty ? null : new XElement(W+"r",Small(),InLine(figure)),Remarked(figure));
    }

    // 17.3.3.1. A break before what stands in a line of its own.
    static XElement? Break(FlowItem item) => item.Opens || item.Breaks == FlowBreak.Column ? new(W+"r",new XElement(W+"br",At("type",item.Opens ? "page" : "column"))) : null;

    static XElement Thin(XElement? ends = null) => new(W+"p",new XElement(W+"pPr",new XElement(W+"spacing",At("before","0"),At("after","0"),At("line","20"),At("lineRule","exact")),new XElement(W+"rPr",Said("sz","2"),Said("szCs","2")),ends));

    // 17.4.
    XElement Table(FlowTable table)
    {
        int columns = table.Columns.Length-1;
        double Wide(int from,int to) => table.Columns[to+1]-table.Columns[from];
        // The same line around all cells is said once.
        var edge = table.Cells[0].Top;
        bool even = edge != null && table.Cells.TrueForAll(c => c.Top == edge && c.Left == edge && c.Right == edge && c.Bottom == edge), usual = even && edge is { Color:0, Stroke:FlowStroke.Solid, Width: >.4 and <.6 };
        var result = new XElement(W+"tbl",new XElement(W+"tblPr",Said("tblStyle",usual ? "TableGrid" : "TablePlain"),new XElement(W+"tblW",At("w",Twips(Wide(0,columns-1))),At("type","dxa")),
            new XElement(W+"tblInd",At("w",Twips(table.Columns[0]-table.Room.Left+(flow.Older ? table.PadLeft : 0))),At("type","dxa")),even && !usual ? new XElement(W+"tblBorders",new[] { "top","left","bottom","right","insideH","insideV" }.Select(s => Border(s,edge))) : null,new XElement(W+"tblLayout",At("type","fixed")),
            new XElement(W+"tblCellMar",new XElement(W+"left",At("w",Twips(table.PadLeft)),At("type","dxa")),new XElement(W+"right",At("w",Twips(table.PadRight)),At("type","dxa")))),
            new XElement(W+"tblGrid",Enumerable.Range(0,columns).Select(c => new XElement(W+"gridCol",At("w",Twips(Wide(c,c)))))));
        var cells = table.Cells.ToLookup(c => c.Row);
        // What goes on from the rows above in each column.
        var open = new FlowCell?[columns];
        double down = 0;
        for (int r = 0; r < table.Heights.Count; r++)
        {
            // A line above a row takes a place of its own. What is rounded in one row must not add up.
            double from = down, high = table.Heights[r]-(table.Lines[r]+table.Lines[r+1])/2;
            down += Math.Max(.5,high);
            var row = new XElement(W+"tr",new XElement(W+"trPr",table.Kept.Count != 0 && table.Cuts.Count == 0 ? new XElement(W+"cantSplit") : null,table.Free.Contains(r) && table.Cuts.GetValueOrDefault(r) == 0 ? null : new XElement(W+"trHeight",At("val",table.Free.Contains(r) ? Twips(table.Cuts[r]) : Number(Math.Round(down*20)-Math.Round(from*20))),At("hRule","atLeast")),r < table.Heads ? new XElement(W+"tblHeader") : null));
            foreach (var cell in cells[r])
                for (int c = cell.Column; c <= cell.LastColumn && c < columns; c++) open[c] = cell;
            for (int c = 0; c < columns;)
            {
                var cell = open[c];
                if (cell == null || cell.LastRow < r)
                {
                    row.Add(new XElement(W+"tc",new XElement(W+"tcPr",new XElement(W+"tcW",At("w",Twips(Wide(c,c))),At("type","dxa"))),new XElement(W+"p")));
                    c++;
                    continue;
                }
                var said = new XElement(W+"tcPr",new XElement(W+"tcW",At("w",Twips(Wide(cell.Column,cell.LastColumn))),At("type","dxa")));
                if (cell.LastColumn > cell.Column) said.Add(Said("gridSpan",Number(cell.LastColumn-cell.Column+1)));
                if (cell.LastRow > cell.Row) said.Add(r == cell.Row ? Said("vMerge","restart") : new XElement(W+"vMerge"));
                var borders = new XElement(W+"tcBorders",r == cell.Row ? Border("top",cell.Top) : null,Border("left",cell.Left),r == cell.LastRow ? Border("bottom",cell.Bottom) : null,Border("right",cell.Right));
                if (borders.HasElements && !even) said.Add(borders);
                if (cell.Ground is uint ground) said.Add(new XElement(W+"shd",At("val","clear"),At("color","auto"),At("fill",Hex(ground))));
                if (cell.Turns != 0) said.Add(Said("textDirection",cell.Turns == 1 ? "tbRl" : "btLr"));
                if (cell.Stands != 0) said.Add(Said("vAlign",cell.Stands == 1 ? "center" : "bottom"));
                var made = new XElement(W+"tc",said);
                if (r == cell.Row) Add(made,cell.Items);
                if (made.Elements().Last().Name != W+"p") made.Add(made.Elements().Count() > 1 ? Thin() : new XElement(W+"p",Small(table.Heights[r])));
                row.Add(made);
                c = cell.LastColumn+1;
            }
            result.Add(row);
        }
        return result;

        // An empty cell must not make its row higher.
        XElement? Small(double height) => height > 1.3*flow.Normal.Look.Size*flow.Normal.Factor ? null : new XElement(W+"pPr",new XElement(W+"spacing",At("before","0"),At("after","0"),At("line",Twips(Math.Max(1,height-1))),At("lineRule","exact")));
    }

    static XElement? Border(string side,FlowEdge? edge,double space = 0) => edge == null ? null : new XElement(W+side,
        At("val",edge.Stroke switch { FlowStroke.Dashed => "dashed", FlowStroke.Dotted => "dotted", _ => "single" }),At("sz",Number(Math.Clamp(edge.Width*8,2,96))),At("space",((int)Math.Round(Math.Clamp(space,0,31))).ToString(CultureInfo.InvariantCulture)),At("color",edge.Color == 0 ? "auto" : Hex(edge.Color)));

    XElement Paragraph(FlowPassage passage)
    {
        var result = new XElement(W+"p");
        var look = Look(passage);
        if (look.HasElements) result.Add(look);
        if (passage.Opens) result.Add(new XElement(W+"r",new XElement(W+"br",At("type","page"))));
        if (passage.Breaks == FlowBreak.Column) result.Add(new XElement(W+"r",new XElement(W+"br",At("type","column"))));
        if (flow.Goals.TryGetValue(passage,out string? goal))
        {
            string number = Number(++marks);
            result.Add(new XElement(W+"bookmarkStart",At("id",number),At("name",goal)),new XElement(W+"bookmarkEnd",At("id",number)));
        }
        var contents = flow.Contents.Find(c => c.Entries.ContainsKey(passage));
        if (contents?.First == passage)
            result.Add(FieldMark("begin"),new XElement(W+"r",new XElement(W+"instrText",new XAttribute(XNamespace.Xml+"space","preserve"),$" TOC \\o \"1-{contents.Entries.Values.Max()}\" \\h \\z \\u ")),FieldMark("separate"));
        // Parts of the text that lead to the same place are one link.
        var (to,open) = (result,default(PdfTarget));
        var before = default(FlowPassage.Piece?);
        bool alone = contents == null && passage is { Entry:null, Pieces:[{ Tab:false, Text.Insets.Count:1 } single], Figures.Count:0 } && single.Text.Text.Trim() == "\ufffc";
        foreach (var said in passage.Pieces)
        {
            var piece = said;
            // What the list says already.
            if (passage.Entry != null && before == null)
            {
                if (piece.Text.Label == null)
                {
                    result.Add(Anchors(passage,piece.Text.Sheet));
                    before = piece with { End = 0 };
                    continue;
                }
                piece = piece with { Start = piece.Text.Label.Value.Text };
            }
            else if (passage.Entry != null && before is { End:0 }) piece = piece with { Tab = false };
            if (before?.Text.Sheet != piece.Text.Sheet) result.Add(Anchors(passage,piece.Text.Sheet));
            if (piece.Tab) Put(new XElement(W+"r",Letters(piece.Text.Look,passage.Style.Look),new XElement(W+"tab")),piece.Text.Runs.Count != 0 && piece.Text.Runs[0].Look.Target == open ? open : null);
            // The words of a part on another page follow with a space, or belong together.
            else if (before is { Joint: { Length:>0 } joint } last) Put(Run(joint,last.Text.Runs[^1].Look,passage.Style.Look),last.Text.Runs[^1].Look.Target);
            var signs = Signs(piece.Text,passage.Style.Look,alone);
            int next = 0;
            foreach (var run in piece.Text.Runs)
            {
                int start = Math.Max(run.Start,piece.Start), end = Math.Min(run.End,piece.End);
                for (; next < signs.Count && signs[next].From < end; next++)
                {
                    var (from,behind,make) = signs[next];
                    // The list says it already.
                    if (from < start && behind > from) continue;
                    if (from > start) Put(Run(piece.Text.Text[start..from],run.Look,passage.Style.Look),run.Look.Target);
                    Put(make(run.Look),run.Look.Target);
                    start = Math.Max(start,behind);
                }
                if (end > start) Put(Run(piece.Text.Text[start..end],run.Look,passage.Style.Look),run.Look.Target);
            }
            for (; next < signs.Count; next++) Put(signs[next].Make(piece.Text.Runs[^1].Look),null);
            before = piece;
        }
        if (contents?.Last == passage) result.Add(FieldMark("end"));
        if (alone && result.Element(M+"oMath") is { } formula) Display(formula,passage.Alignment);
        return result;

        void Put(object? what,PdfTarget? target)
        {
            if (what == null) return;
            if (target != open)
            {
                (to,open) = (result,target);
                if (target != null && Link(target) is { } link) result.Add(to = link);
            }
            to.Add(what);
        }
    }

    /// <summary>The number of the last bookmark.</summary>
    int marks;

    // What stands in a text beside its letters: numbers of pages, signs of notes, and where comments begin and end.
    List<(int From,int To,Func<FlowLook,object?> Make)> Signs(FlowText text,FlowLook style,bool alone)
    {
        var result = new List<(int From,int To,Func<FlowLook,object?> Make)>();
        if (text.Known.Running)
            foreach (var (from,to,kind) in text.Numbers)
            {
                string own = text.Text[from..to];
                result.Add((from,to,look => Field(kind == FlowNumber.All ? " NUMPAGES " : char.IsDigit(own[0]) ? " PAGE " : char.IsUpper(own[0]) ? " PAGE \\* ROMAN " : " PAGE \\* roman ",own,look,style)));
            }
        foreach (var (from,to,note,own) in text.Notes) result.Add((from,to,look => Sign(note,own,look,style)));
        foreach (var (at,inset) in text.Insets) result.Add((at,at+1,look => inset.Field != null ? Controlled(inset.Field,look,style) : inset.Tree != null && flow.Equations && (alone || Level(inset.Tree)) ? Equation(inset.Tree,inset.Size,look,style) : Formula(inset,look,style)));
        foreach (var remark in remarks[text])
        {
            if (remark.From is var (first,start) && first == text) result.Add((start,start,_ => Began(remark)));
            if (remark.To is var (last,end) && last == text) result.Add((end,end,_ => Ended(remark)));
        }
        return result.Count < 2 ? result : [.. result.OrderBy(r => r.From).ThenBy(r => r.To)];
    }

    // 17.16.22. None for what a program could do.
    XElement? Link(PdfTarget target)
    {
        if (target is PdfPageTarget) return flow.Goal(target) is { } goal ? new(W+"hyperlink",At("anchor",goal),At("history","1")) : null;
        return Address(target) is { } address ? new(W+"hyperlink",new XAttribute(R+"id",parts.Relate(part,"hyperlink",address,external:true)),At("history","1")) : null;
    }

    // RFC 3986, 2. An address in which every sign may stand there.
    internal static string? Address(PdfTarget target)
    {
        string? said = target switch { PdfWebTarget web => web.Address, PdfFileTarget file => file.Path.Replace('\\','/'), _ => null };
        if (string.IsNullOrWhiteSpace(said) || said.Length > 2048 || !Uri.TryCreate(said,UriKind.RelativeOrAbsolute,out var uri) || uri.IsAbsoluteUri && uri.Scheme is "javascript" or "vbscript" or "data") return null;
        var result = new StringBuilder();
        foreach (var sign in said.Trim().EnumerateRunes())
            if (sign.Value is <= ' ' or > '~' or '<' or '>' or '"' or '{' or '}' or '|' or '\\' or '^' or '`') foreach (byte b in Encoding.UTF8.GetBytes(sign.ToString())) result.Append('%').Append(b.ToString("X2",CultureInfo.InvariantCulture));
            else result.Append(sign.ToString());
        return result.ToString();
    }

    XElement Run(string text,FlowLook look,FlowLook style)
    {
        var run = new XElement(W+"r",Letters(look,style));
        int from = 0;
        for (int i = 0; i <= text.Length; i++)
        {
            if (i < text.Length && text[i] is not ('\t' or '\n' or '\u00ad' or '\u2011')) continue;
            if (i > from) run.Add(new XElement(W+"t",text[from] == ' ' || text[i-1] == ' ' || text.AsSpan(from,i-from).Contains("  ",StringComparison.Ordinal) ? new XAttribute(XNamespace.Xml+"space","preserve") : null,text[from..i]));
            if (i < text.Length) run.Add(new XElement(W+(text[i] switch { '\t' => "tab", '\u00ad' => "softHyphen", '\u2011' => "noBreakHyphen", _ => "br" })));
            from = i+1;
        }
        return run;
    }

    // 17.16.18.
    IEnumerable<XElement> Field(string code,string shown,FlowLook look,FlowLook style)
    {
        yield return FieldMark("begin",Letters(look,style));
        yield return new(W+"r",Letters(look,style),new XElement(W+"instrText",new XAttribute(XNamespace.Xml+"space","preserve"),code));
        yield return FieldMark("separate",Letters(look,style));
        yield return new(W+"r",Letters(look,style),new XElement(W+"t",shown));
        yield return FieldMark("end",Letters(look,style));
    }

    static XElement FieldMark(string kind,XElement? look = null) => new(W+"r",look,new XElement(W+"fldChar",At("fldCharType",kind)));

    // 17.3.2. What letters have that those of their style do not.
    XElement? Letters(FlowLook look,FlowLook? style)
    {
        var said = new XElement(W+"rPr");
        // Links that look like most of them have a style for it.
        if (style != null && look.Target != null && look.Script == 0 && flow.Linked is var (color,below) && look.Color == color && look.Below == below && (color != style.Color || below != style.Below) && (flow.Goal(look.Target) ?? Address(look.Target)) != null)
        {
            said.Add(Said("rStyle","Hyperlink"));
            style = style with { Color = color,Below = below };
        }
        if (style == null || look.Font != style.Font) said.Add(new XElement(W+"rFonts",At("ascii",look.Font),At("hAnsi",look.Font),At("eastAsia",look.Font),At("cs",look.Font)));
        Toggle("b",look.Bold,style?.Bold == true);
        Toggle("bCs",look.Bold,style?.Bold == true);
        Toggle("i",look.Italic,style?.Italic == true);
        Toggle("iCs",look.Italic,style?.Italic == true);
        if (look.Through) said.Add(new XElement(W+"strike"));
        if (style == null ? look.Color != 0 : look.Color != style.Color) said.Add(Said("color",look.Color == 0 ? "auto" : Hex(look.Color)));
        if (look.Spacing != (style?.Spacing ?? 0)) said.Add(Said("spacing",Twips(look.Spacing)));
        if (look.Wide != (style?.Wide ?? 100)) said.Add(Said("w",Number(look.Wide)));
        bool kerned = flow.Kerned(look);
        if (kerned != (style != null && flow.Kerned(style))) said.Add(Said("kern",kerned ? "2" : "0"));
        if (style == null || look.Size != style.Size) said.Add(Said("sz",Number(look.Size*2)),Said("szCs",Number(look.Size*2)));
        if (look.Below != (style?.Below == true)) said.Add(Said("u",look.Below ? "single" : "none"));
        if (look.Ground is uint ground) said.Add(new XElement(W+"shd",At("val","clear"),At("color","auto"),At("fill",Hex(ground))));
        if (look.Script != 0) said.Add(Said("vertAlign",look.Script > 0 ? "superscript" : "subscript"));
        if (style == null && flow.Language.Length != 0) said.Add(Said("lang",flow.Language));
        if (style == null && flow.Ligated) said.Add(new XElement(Wml.W14+"ligatures",new XAttribute(Wml.W14+"val","standardContextual")));
        return said.HasElements ? said : null;

        void Toggle(string name,bool now,bool there)
        {
            if (now != there) said.Add(now ? new XElement(W+name) : Said(name,"0"));
        }
    }

    // 17.3.1. The same for a paragraph.
    XElement Look(FlowPassage passage)
    {
        var (said,style) = (new XElement(W+"pPr"),passage.Style);
        bool back = passage.Backwards;
        if (style.Id != flow.Normal.Id) said.Add(Said("pStyle",style.Id));
        if (passage.Parts) said.Add(Said("keepNext","0"));
        if (passage.Breaks == FlowBreak.Page && !passage.Opens) said.Add(new XElement(W+"pageBreakBefore"));
        if (passage.Loose) said.Add(Said("widowControl","0"));
        if (passage.Entry is var (list,depth)) said.Add(new XElement(W+"numPr",Said("ilvl",Number(depth)),Said("numId",Number(list.Number))));
        if (passage.Sides is { } sides)
        {
            XElement? Side(string name,int i) => sides[i] is { } side ? Border(name,side.Edge,side.Space) : null;
            var borders = new XElement(W+"pBdr",Side("top",1),Side("left",0),Side("bottom",3),Side("right",2));
            if (borders.HasElements) said.Add(borders);
            if (passage.Frame!.Ground is uint ground) said.Add(new XElement(W+"shd",At("val","clear"),At("color","auto"),At("fill",Hex(ground))));
        }
        if (passage.Stops.Count != 0)
            said.Add(new XElement(W+"tabs",passage.Stops.Select(s => new XElement(W+"tab",At("val",s.Kind switch { PdfTextAlignment.Right => "right", PdfTextAlignment.Center => "center", _ => "left" }),
                s.Leader is { } leader ? At("leader",leader switch { '_' => "underscore", '-' => "hyphen", '·' => "middleDot", _ => "dot" }) : null,At("pos",Twips(back ? passage.Room.Right-s.At : s.At-passage.Room.Left))))));
        if (back) said.Add(new XElement(W+"bidi"));
        var spacing = new XElement(W+"spacing");
        if (Math.Abs(passage.Before-style.Before) > .4) spacing.Add(At("before",Twips(passage.Before)));
        if (Math.Abs(passage.After-style.After) > .4) spacing.Add(At("after",Twips(passage.After)));
        if (passage.Exact is double exact) spacing.Add(At("line",Twips(exact)),At("lineRule","exact"));
        else if (style.Exact != null || Math.Abs((passage.Factor ?? 1)-style.Factor) > .002) spacing.Add(At("line",Number((passage.Factor ?? 1)*240)),At("lineRule","auto"));
        if (spacing.HasAttributes) said.Add(spacing);
        var indent = new XElement(W+"ind");
        var (left,first) = passage.Entry is var (from,level) ? (from.Levels[level].Left,from.Levels[level].Indent) : (style.Left,style.Indent);
        if (Math.Abs(passage.Left-left) > .4 || Math.Abs(passage.Indent-first) > .4) indent.Add(Indents(passage.Left,passage.Indent,first));
        if (Math.Abs(passage.Right) > .4) indent.Add(At("right",Twips(passage.Right)));
        if (indent.HasAttributes) said.Add(indent);
        // Where text is read from the right, "left" is where it begins.
        var alignment = back ? passage.Alignment switch { PdfTextAlignment.Left => PdfTextAlignment.Right, PdfTextAlignment.Right => PdfTextAlignment.Left, _ => passage.Alignment } : passage.Alignment;
        if (alignment != style.Alignment) said.Add(Said("jc",Aligned(alignment)));
        // 17.3.1.29. The sign for its end makes the last line as high as its own letters are.
        if (passage.Last.Runs.Count != 0 && Letters(passage.Look with { Script = 0 },style.Look) is { } mark) said.Add(mark);
        return said;
    }

    static IEnumerable<XAttribute> Indents(double left,double first,double other)
    {
        yield return At("left",Twips(left));
        if (Math.Abs(first) > .4 || Math.Abs(other) > .4) yield return first < 0 ? At("hanging",Twips(-first)) : At("firstLine",Twips(first));
    }

    // 17.9. The numbers and bullets of the lists.
    void AddLists()
    {
        if (flow.Lists.Count == 0) return;
        parts.Relate(Main,"numbering","/word/numbering.xml");
        parts.Add("/word/numbering.xml",Kind+"numbering+xml",Root("numbering",flow.Lists.Select(l => new XElement(W+"abstractNum",At("abstractNumId",Number(l.Number)),Said("multiLevelType",l.Levels.Count > 1 ? "multilevel" : "singleLevel"),l.Levels.Select(Level))),
            flow.Lists.Select(l => new XElement(W+"num",At("numId",Number(l.Number)),Said("abstractNumId",Number(l.Number))))));

        XElement Level(FlowLevel level,int depth)
        {
            var made = new XElement(W+"lvl",At("ilvl",Number(depth)),Said("start",Number(level.Start)),Said("numFmt",level.Kind switch
                { FlowCounting.Decimal => "decimal", FlowCounting.LowerLetter => "lowerLetter", FlowCounting.UpperLetter => "upperLetter", FlowCounting.LowerRoman => "lowerRoman", FlowCounting.UpperRoman => "upperRoman", _ => "bullet" }));
            if (level.Close) made.Add(Said("suff","space"));
            made.Add(Said("lvlText",level.Text),Said("lvlJc",level.Ends ? "right" : "left"));
            made.Add(new XElement(W+"pPr",level.Stop is double stop ? new XElement(W+"tabs",new XElement(W+"tab",At("val","num"),At("pos",Twips(stop)))) : null,new XElement(W+"ind",Indents(level.Left,level.Indent,0))));
            // Its letters look like those of the paragraph, unless it says something else.
            if (level.Entries.Count != 0 && level.Entries[0] is var entry && Letters(level.Look with { Below = false, Ground = null, Target = null, Script = 0 },entry.Look) is { } look) made.Add(look);
            return made;
        }
    }

    static string Aligned(PdfTextAlignment alignment) => alignment switch { PdfTextAlignment.Center => "center", PdfTextAlignment.Right => "right", PdfTextAlignment.Justify => "both", _ => "left" };

    int edges;
    readonly HashSet<(string Kind,bool Above)> shown = [];

    // 17.10. What stands above and below the text of a section. Without it that of the one before goes on.
    IEnumerable<XElement> Edges(FlowSection section,FlowDocument.Margins? before)
    {
        if (section.Usual is not { } usual) yield break;
        foreach (var (kind,margins,known) in new[] { ("default",usual,before),("even",flow.Paired ? section.Even ?? usual : null,null),("first",section.First,null) })
        {
            if (margins == null || kind == "default" && !flow.Paired && known != null && known.Key == usual.Key) continue;
            foreach (bool above in new[] { true,false })
            {
                var margin = above ? margins.Above : margins.Below;
                // An empty one only takes away what a section before it shows.
                if (margin.Items.Count == 0 && !shown.Contains((kind,above))) continue;
                shown.Add((kind,above));
                string name = $"{(above ? "header" : "footer")}{++edges}.xml";
                var root = Root(above ? "hdr" : "ftr");
                (string outer,part) = (part,"/word/"+name);
                Add(root,margin.Items);
                if (root.Elements().LastOrDefault()?.Name != W+"p") root.Add(Thin());
                part = outer;
                parts.Add("/word/"+name,Kind+(above ? "header+xml" : "footer+xml"),root);
                yield return new(W+(above ? "headerReference" : "footerReference"),At("type",kind),new XAttribute(R+"id",parts.Relate(Main,above ? "header" : "footer","/word/"+name)));
            }
        }
    }

    // 17.6.17.
    XElement Ends(FlowSection section,ref FlowDocument.Margins? before)
    {
        var said = new XElement(W+"sectPr",Edges(section,before).OrderBy(e => e.Name.LocalName == "footerReference"));
        var usual = section.Usual ?? before;
        before = usual;
        said.Add(Counted(false,true),Counted(true,true));
        if (section.Continues) said.Add(Said("type","continuous"));
        // The text stays where it is, even if a header is higher than the room above it.
        FlowDocument.Margins?[] all = [section.First,section.Even,usual];
        bool high = all.Any(m => m?.Above.Items is [..,var last] && last.Bottom+last.After > section.Top-.5), low = all.Any(m => m?.Below.Items is [var first,..] && first.Top-first.Before < section.Bottom+.5);
        // Empty ones must not take any room away.
        double above = all.All(m => m == null || m.Above.Items.Count == 0) ? Math.Min(section.Header,section.Top-2) : section.Header, below = all.All(m => m == null || m.Below.Items.Count == 0) ? Math.Min(section.Footer,section.Height-section.Bottom-2) : section.Footer;
        said.Add(new XElement(W+"pgSz",At("w",Twips(section.Width)),At("h",Twips(section.Height)),section.Width > section.Height ? At("orient","landscape") : null),
            new XElement(W+"pgMar",At("top",Twips(high ? -section.Top : section.Top)),At("right",Twips(section.Width-section.Right)),At("bottom",Twips(low ? section.Bottom-section.Height : section.Height-section.Bottom)),At("left",Twips(section.Left)),
                At("header",Twips(Math.Clamp(above,0,section.Height/2))),At("footer",Twips(Math.Clamp(below,0,section.Height/2))),At("gutter","0")));
        said.Add(Border(section));
        // 17.6.12. The number of its first page, if it is not the next one.
        if (section.Number is int number && !(section == flow.Sections[0] ? number == 1 : flow.Sections[flow.Sections.IndexOf(section)-1] is { Number:int last } other && last+other.Sheets.Count == number))
            said.Add(new XElement(W+"pgNumType",At("start",Number(number))));
        if (Columns(section) is { } columns) said.Add(columns);
        if (section.First != null) said.Add(new XElement(W+"titlePg"));
        if (section.Backwards) said.Add(new XElement(W+"bidi"));
        return said;
    }

    /// <summary>Whether the distances of page borders are measured from the text.</summary>
    bool inner;

    // 17.6.10. The lines along the edges of the pages. Their distance is that from the edge of the page, or from the text if that is too much.
    XElement? Border(FlowSection section)
    {
        if (section.Border is not { } border) return null;
        var (box,wide) = (border.Box,border.Width);
        double shadow = border.Shadow ? wide : 0;
        double[] outer = [box.Y-shadow,box.X-shadow,section.Height-box.T-shadow,section.Width-box.R-shadow];
        bool page = Array.TrueForAll(outer,d => d < 31.5);
        if (!page) outer = [section.Top-box.Y-wide,section.Left-box.X-wide,box.T-wide-section.Bottom,box.R-wide-section.Right];
        inner |= !page;
        return new(W+"pgBorders",section.Framed is bool first ? At("display",first ? "firstPage" : "notFirstPage") : null,page ? At("offsetFrom","page") : null,new[] { "top","left","bottom","right" }.Select((side,i) =>
        {
            var line = Border(side,border.Edge,Math.Clamp(outer[i],0,31))!;
            if (border.Count > 1 && border.Edge.Stroke == FlowStroke.Solid) line.SetAttributeValue(W+"val",border.Count == 2 ? "double" : "triple");
            if (border.Shadow) line.Add(At("shadow","1"));
            return line;
        }));
    }

    // 17.6.4.
    static XElement? Columns(FlowSection section)
    {
        var columns = section.Columns;
        if (columns.Count < 2) return null;
        double Gap(int i) => section.Backwards ? columns[i].Left-columns[i+1].Right : columns[i+1].Left-columns[i].Right;
        double wide = columns[0].Right-columns[0].Left;
        bool equal = columns.TrueForAll(c => Math.Abs(c.Right-c.Left-wide) < 3) && Enumerable.Range(0,columns.Count-1).All(i => Math.Abs(Gap(i)-Gap(0)) < 3);
        var parted = section.Parted ? At("sep","1") : null;
        if (equal) return new(W+"cols",At("num",Number(columns.Count)),parted,At("space",Twips((section.Right-section.Left-columns.Sum(c => c.Right-c.Left))/(columns.Count-1))));
        return new(W+"cols",At("num",Number(columns.Count)),parted,At("equalWidth","0"),columns.Select((c,i) => new XElement(W+"col",At("w",Twips(c.Right-c.Left)),i+1 < columns.Count ? At("space",Twips(Gap(i))) : null)));
    }

    // 17.7.
    void AddStyles()
    {
        parts.Relate(Main,"styles","/word/styles.xml");
        var normal = flow.Normal;
        // What most of the text has is said for the whole document, so that tables can say something else (17.7.2).
        var lines = Said(normal,null);
        if (flow.Loose) lines.AddFirst(Said("widowControl","0"));
        var root = Root("styles",new XElement(W+"docDefaults",new XElement(W+"rPrDefault",Letters(normal.Look,null)),new XElement(W+"pPrDefault",lines)));
        foreach (var style in flow.Styles.Values)
        {
            var made = new XElement(W+"style",At("type","paragraph"),style == normal ? At("default","1") : null,At("styleId",style.Id),Said("name",style.Name));
            if (style != normal)
            {
                made.Add(Said("basedOn",normal.Id));
                if (style.Level != null || style.Id == "Title") made.Add(Said("next",normal.Id));
                bool listed = style.Id.StartsWith("TOC",StringComparison.Ordinal);
                if (listed) made.Add(Said("next",normal.Id));
                made.Add(Said("uiPriority",listed ? "39" : style.Id switch { "Title" => "10", "ListParagraph" => "34", "Header" or "Footer" or "FootnoteText" or "EndnoteText" => "99", _ => "9" }));
            }
            if (style == normal || style.Level != null || style.Id is "Title" or "ListParagraph") made.Add(new XElement(W+"qFormat"));
            if (style != normal)
            {
                if (Said(style,normal) is { HasElements:true } own) made.Add(own);
                made.Add(Letters(style.Look,normal.Look));
            }
            root.Add(made);
        }
        root.Add(new XElement(W+"style",At("type","character"),At("default","1"),At("styleId","DefaultParagraphFont"),Said("name","Default Paragraph Font"),Said("uiPriority","1"),new XElement(W+"semiHidden")),
            flow.Linked is var (color,below) ? Styled("Hyperlink","Hyperlink",color == 0 ? null : Said("color",Hex(color)),below ? Said("u","single") : null) : null,
            flow.Notes.Count != 0 ? Styled("FootnoteReference","footnote reference",Said("vertAlign","superscript")) : null,
            flow.Endnotes.Count != 0 ? Styled("EndnoteReference","endnote reference",Said("vertAlign","superscript")) : null,
            flow.Remarks.Count != 0 ? Styled("CommentReference","annotation reference",Said("sz","16"),Said("szCs","16")) : null,
            flow.Remarks.Count != 0 ? new XElement(W+"style",At("type","paragraph"),At("styleId","CommentText"),Said("name","annotation text"),Said("basedOn",normal.Id),Said("uiPriority","99"),
                new XElement(W+"pPr",new XElement(W+"spacing",At("before","0"),At("after","0"),At("line","240"),At("lineRule","auto"))),new XElement(W+"rPr",Said("sz","20"),Said("szCs","20"))) : null,
            new XElement(W+"style",At("type","table"),At("default","1"),At("styleId","TableNormal"),Said("name","Normal Table"),Said("uiPriority","99"),new XElement(W+"semiHidden"),
                new XElement(W+"tblPr",new XElement(W+"tblInd",At("w","0"),At("type","dxa")),new XElement(W+"tblCellMar",new[] { "top","left","bottom","right" }.Select(s => new XElement(W+s,At("w",s is "top" or "bottom" ? "0" : "108"),At("type","dxa")))))),
            new XElement(W+"style",At("type","table"),At("styleId","TableGrid"),Said("name","Table Grid"),Said("basedOn","TableNormal"),Said("uiPriority","39"),Said(flow.Cell,normal),
                new XElement(W+"tblPr",new XElement(W+"tblBorders",new[] { "top","left","bottom","right","insideH","insideV" }.Select(s => Border(s,new(.5,0,FlowStroke.Solid)))))),
            new XElement(W+"style",At("type","table"),At("customStyle","1"),At("styleId","TablePlain"),Said("name","Table without Lines"),Said("basedOn","TableNormal"),Said("uiPriority","40"),Said(flow.Cell,normal)));
        parts.Add("/word/styles.xml",Kind+"styles+xml",root);

        static XElement Styled(string id,string name,params XElement?[] look) => new(W+"style",At("type","character"),At("styleId",id),Said("name",name),Said("basedOn","DefaultParagraphFont"),Said("uiPriority","99"),new XElement(W+"rPr",look));
    }

    // 17.7.5. What the paragraphs of a style have that those of another one do not.
    static XElement Said(FlowStyle style,FlowStyle? other)
    {
        var said = new XElement(W+"pPr");
        if (style.KeepsNext && other?.KeepsNext != true) said.Add(new XElement(W+"keepNext"),new XElement(W+"keepLines"));
        var spacing = new XElement(W+"spacing");
        if (other == null || Math.Abs(style.Before-other.Before) > .04) spacing.Add(At("before",Twips(style.Before)));
        if (other == null || Math.Abs(style.After-other.After) > .04) spacing.Add(At("after",Twips(style.After)));
        if (other == null || style.Exact != other.Exact || style.Exact == null && style.Factor != other.Factor)
            spacing.Add(style.Exact is double exact ? [At("line",Twips(exact)),At("lineRule","exact")] : new[] { At("line",Number(style.Factor*240)),At("lineRule","auto") });
        if (spacing.HasAttributes) said.Add(spacing);
        if (Math.Abs(style.Left-(other?.Left ?? 0)) > .04 || Math.Abs(style.Indent-(other?.Indent ?? 0)) > .04) said.Add(new XElement(W+"ind",Indents(style.Left,style.Indent,other?.Indent ?? 0)));
        if (style.Alignment != (other?.Alignment ?? PdfTextAlignment.Left)) said.Add(Said("jc",Aligned(style.Alignment)));
        if (style.Level is int level) said.Add(Said("outlineLvl",Number(level-1)));
        return said;
    }

    void AddSettings()
    {
        parts.Relate(Main,"settings","/word/settings.xml");
        parts.Add("/word/settings.xml",Kind+"settings+xml",Root("settings",inner ? new[] { new XElement(W+"bordersDoNotSurroundHeader"),new XElement(W+"bordersDoNotSurroundFooter") } : null,Said("defaultTabStop","720"),flow.Divides ? new XElement(W+"autoHyphenation") : null,flow.Paired ? new XElement(W+"evenAndOddHeaders") : null,Counted(false,false),Counted(true,false),
            new XElement(W+"compat",new[] { ("compatibilityMode",flow.Older ? "14" : "15"),("overrideTableStyleFontSizeAndJustification","1"),("enableOpenTypeFeatures","1"),("doNotFlipMirrorIndents","1"),("differentiateMultirowTableHeaders","1") }
                .Select(s => new XElement(W+"compatSetting",At("name",s.Item1),At("uri","http://schemas.microsoft.com/office/word"),At("val",s.Item2))))));
    }

    // 17.8. What a program takes that does not have a font.
    void AddFonts()
    {
        if (flow.Letters.Missing.Count == 0) return;
        parts.Relate(Main,"fontTable","/word/fontTable.xml");
        parts.Add("/word/fontTable.xml",Kind+"fontTable+xml",Root("fonts",flow.Letters.Missing.Select(f => new XElement(W+"font",At("name",f.Key),Said("altName",f.Value.Instead),
            Said("family",f.Value.Even ? "modern" : f.Value.Serif ? "roman" : "swiss"),Said("pitch",f.Value.Even ? "fixed" : "variable")))));
    }
}
