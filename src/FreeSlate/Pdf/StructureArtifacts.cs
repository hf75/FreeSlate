using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>One direct page mark to reclassify as an artifact. Type must be
/// Layout, Page, Pagination or Background. Background requires a PDF 1.7
/// target and explicit bounds in default user space. Classification and
/// extent are supplied by the author, never inferred from colour.</summary>
public sealed record PdfStructureArtifact(int Page,int MarkedContentId,string Type)
{
    public PdfPageRectangle? Bounds { get; init; }
}

public sealed partial class PdfDocument
{
    // One replacement stream per edited page. Rewrite only the operands
    // of the chosen BDC operators and retain every other decoded byte.
    void RewriteArtifacts(ObjectPlan plan,int page,List<(PdfMarkedRange Range,PdfStructureArtifact Mark)> changes,
        DateTime utc,CancellationToken token)
    {
        var owner=pages[page-1].Page;
        if (owner.Get("Contents") is not Reference content ||
            file.Dictionary(content) is not { Stream:not null } program ||
            program.Keys.Any(k=>k is not ("Length" or "Filter" or "DecodeParms" or "DL")) ||
            file.Array(owner.Get("Annots")).Any(a=>file.Name(file.Dictionary(a)?.Get("Subtype"))=="TrapNet"))
            throw new NotSupportedException("Artifact edits require one ordinary page stream without trapping.");
        var patch=plan.Patch(owner);
        if (patch.ContainsKey("Contents")) throw new InvalidOperationException("Conflicting page content edits.");
        var source=file.Decode(program);
        using var buffer=new MemoryStream();
        int copied=0;
        foreach (var (range,mark) in changes)
        {
            token.ThrowIfCancellationRequested();
            int first=range.Operands.Offset,at=range.Operator.Offset;
            if (range.Operands.StreamObject!=content.Id || range.Operator.StreamObject!=content.Id ||
                range.End?.StreamObject!=content.Id || first<copied || at<=first || at>source.Length-3 ||
                source[first]!=(byte)'/' || !source.AsSpan(at,3).SequenceEqual("BDC"u8))
                throw new InvalidDataException("A selected artifact crosses its content stream boundary.");
            buffer.Write(source,copied,first-copied);
            string properties="/Artifact << /Type /"+mark.Type;
            if (mark.Bounds is { } box)
            {
                double[] limits=[box.Left,box.Bottom,box.Right,box.Top];
                if (!limits.All(double.IsFinite) || !(box.Left<box.Right && box.Bottom<box.Top))
                    throw new ArgumentException("Expected finite, nonempty artifact bounds.");
                properties+=" /BBox ["+string.Join(" ",limits.Select(PdfFile.NumberText))+"]";
            }
            buffer.Write(Encoding.ASCII.GetBytes(properties+" >> "));
            copied=at;
            if (buffer.Length+source.Length-copied>64L<<20)
                throw new InvalidDataException("Edited page stream size limit.");
        }
        buffer.Write(source,copied,source.Length-copied);
        patch["Contents"]=plan.Add(new Dict { ["Filter"]="FlateDecode",Stream=PdfFile.Deflated(buffer.ToArray()) });
        if (owner.Get("LastModified")!=null || owner.Get("PieceInfo")!=null) patch["LastModified"]=InfoStamp(utc);
    }
}
