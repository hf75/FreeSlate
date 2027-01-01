using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Pdf;

sealed partial class WordWriter
{
    static readonly XNamespace W15 = "http://schemas.microsoft.com/office/word/2012/wordml";

    /// <summary>The comments that begin or end in a text, or that belong to something else.</summary>
    readonly ILookup<object,FlowRemark> remarks;

    // 17.11.14 and 17.11.6. The sign that leads to a note, and the one with which the note begins.
    XElement Sign(FlowNote note,bool own,FlowLook look,FlowLook style)
    {
        var said = Letters(look with { Script = 0, Target = null },style) ?? new XElement(W+"rPr");
        string kind = note.Ends ? "endnote" : "footnote";
        if (!own || !note.Plain) said.AddFirst(Said("rStyle",note.Ends ? "EndnoteReference" : "FootnoteReference"));
        if (own) return new(W+"r",said,note.Odd ? new XElement(W+"t",note.Sign) : new XElement(W+(kind+"Ref")));
        return new(W+"r",said,new XElement(W+(kind+"Reference"),note.Odd ? At("customMarkFollows","1") : null,At("id",Number(note.Number))),note.Odd ? new XElement(W+"t",note.Sign) : null);
    }

    // 17.11. The notes, and the lines above them.
    void AddNotes(bool ends)
    {
        var notes = ends ? flow.Endnotes : flow.Notes;
        if (notes.Count == 0) return;
        string kind = ends ? "endnote" : "footnote";
        part = $"/word/{kind}s.xml";
        bool thin = ends && flow.EndLine == null;
        parts.Relate(Main,kind+"s",part);
        var root = Root(kind+"s",Line("separator",-1),Line("continuationSeparator",0));
        foreach (var note in notes)
        {
            var made = new XElement(W+kind,At("id",Number(note.Number)));
            Fill(made,note.Items);
            root.Add(made);
        }
        parts.Add(part,Kind+kind+"s+xml",root);
        part = Main;

        XElement Line(string line,int id) => new(W+kind,At("type",line),At("id",Number(id)),
            new XElement(W+"p",new XElement(W+"pPr",new XElement(W+"spacing",At("before","0"),At("after",Twips(ends ? flow.EndSpace : flow.NoteSpace)),At("line",thin ? "20" : "240"),At("lineRule",thin ? "exact" : "auto"))),
                thin ? null : new XElement(W+"r",new XElement(W+line))));
    }

    // 17.11.4. How they are counted.
    /// <param name="inside">Whether a section says it. Word counts as its sections say, and does not look at what the settings of the document say. A section that does not
    /// say where the numbers begin counts all notes before it from one (both measured).</param>
    XElement? Counted(bool ends,bool inside)
    {
        if ((ends ? flow.Endnotes : flow.Notes).Count == 0) return null;
        string kind = ends ? "endnote" : "footnote";
        int first = ends ? flow.Ending.First : flow.FirstNote;
        var said = new XElement(W+(kind+"Pr"));
        if (ends && flow.Ending.Kind != "lowerRoman") said.Add(Said("numFmt",flow.Ending.Kind));
        if (first != 1) said.Add(Said("numStart",Number(first)));
        if (!ends && flow.Restarts) said.Add(Said("numRestart","eachPage"));
        if (inside) return said.HasElements ? said : null;
        said.Add(new XElement(W+kind,At("id","-1")),new XElement(W+kind,At("id","0")));
        return said;
    }

    // 17.13.4.4, 17.13.4.3 and 17.13.4.5. A comment and its answers belong to the same words.
    static IEnumerable<XElement> Began(FlowRemark remark) => Enumerable.Range(remark.Number,remark.Answers.Count+1).Select(n => new XElement(W+"commentRangeStart",At("id",Number(n))));
    static IEnumerable<XElement> Ended(FlowRemark remark) => Enumerable.Range(remark.Number,remark.Answers.Count+1).SelectMany(n => new[] { new XElement(W+"commentRangeEnd",At("id",Number(n))),
        new XElement(W+"r",new XElement(W+"rPr",Said("rStyle","CommentReference")),new XElement(W+"commentReference",At("id",Number(n)))) });
    IEnumerable<XElement> Remarked(FlowItem item) => remarks[item].SelectMany(r => Began(r).Concat(Ended(r)));

    // 17.13.4. Comments, and in a part of its own which of them answers another one.
    void AddRemarks()
    {
        if (flow.Remarks.Count == 0) return;
        const string Said = "/word/comments.xml", More = "/word/commentsExtended.xml";
        var (all,threads) = (Root("comments"),new XElement(W15+"commentsEx",new XAttribute(XNamespace.Xmlns+"w15",W15.NamespaceName)));
        foreach (var remark in flow.Remarks)
        {
            int number = remark.Number;
            Write(remark.Comment,number,null);
            foreach (var answer in remark.Answers) Write(answer,++number,remark.Number);
        }
        parts.Relate(Main,"comments",Said);
        parts.Add(Said,Kind+"comments+xml",all);
        parts.Relate(Main,"http://schemas.microsoft.com/office/2011/relationships/commentsExtended",More);
        parts.Add(More,Kind+"commentsExtended+xml",threads);

        void Write(PdfComment comment,int number,int? above)
        {
            string[] lines = FlowRemark.Clean(comment.Text).Split('\n');
            string initials = string.Concat(FlowRemark.Clean(comment.Author).Split([' ','.','-'],StringSplitOptions.RemoveEmptyEntries).Select(w => char.ToUpperInvariant(w[0])).Take(4));
            var made = new XElement(W+"comment",At("id",Number(number)),At("author",FlowRemark.Clean(comment.Author)),(comment.Created ?? comment.Modified) is { } date ? At("date",date.UtcDateTime.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'",CultureInfo.InvariantCulture)) : null,At("initials",initials));
            for (int i = 0; i < lines.Length; i++)
                made.Add(new XElement(W+"p",i+1 == lines.Length ? new XAttribute(W14+"paraId",Id(number)) : null,new XElement(W+"pPr",new XElement(W+"pStyle",At("val","CommentText"))),
                    i == 0 ? new XElement(W+"r",new XElement(W+"rPr",new XElement(W+"rStyle",At("val","CommentReference"))),new XElement(W+"annotationRef")) : null,
                    lines[i].Length == 0 ? null : new XElement(W+"r",new XElement(W+"t",new XAttribute(XNamespace.Xml+"space","preserve"),lines[i]))));
            all.Add(made);
            threads.Add(new XElement(W15+"commentEx",new XAttribute(W15+"paraId",Id(number)),above is int root ? new XAttribute(W15+"paraIdParent",Id(root)) : null,new XAttribute(W15+"done","0")));
        }

        static string Id(int number) => (0x10000000+number).ToString("X8",CultureInfo.InvariantCulture);
    }
}
