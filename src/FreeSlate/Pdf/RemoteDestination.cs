using FreeSlate.Pdf;
using System.Text;

namespace FreeSlate;

/// <summary>View parameters of a remote structure destination. The page is determined
/// by the structure element in the target document, independently of the D fallback.</summary>
public sealed record PdfStructureView(string Mode, double? Left, double? Top, double? Right, double? Bottom, double? Zoom);

public sealed partial class PdfDocument
{
    PdfDestination? ArticleTarget(object? id,string? title,object beadId,Action charge)
    {
        var threads=file.Array(file.Catalog.Get("Threads"));
        for (int i=0;i<threads.Length;i++)
        {
            charge();
            if (file.Dictionary(threads[i]) is not { Stream:null } thread) continue;
            if (id!=thread && !(id is double index && i==index) && (title==null ||
                file.Resolve(file.Dictionary(thread.Get("I"))?.Get("Title")) is not byte[] text ||
                title!=file.Text(text))) continue;
            var seen=new HashSet<Dict>();
            int pos=0;
            for (var b=file.Dictionary(thread.Get("F"));b!=null && seen.Add(b);b=file.Dictionary(b.Get("N")),pos++)
            {
                charge();
                if (b!=beadId && !(beadId is double k && k==pos)) continue;
                if (file.Dictionary(b.Get("P")) is not { } p || !numbers.TryGetValue(p,out int n) ||
                    file.Numbers(b.Get("R")) is not [var x,var y,var x2,var y2]) return null;
                return new(n,"FitR",Math.Min(x,x2),Math.Max(y,y2),Math.Max(x,x2),Math.Min(y,y2));
            }
            break;
        }
        return null;
    }

    /// <summary>Resolve an authorised GoToR, GoToE or Thread request against this already opened
    /// target. The caller selects the document. No file name, URI or program is opened.</summary>
    public PdfDestination? ResolveRemoteDestination(PdfActionRequest request)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        ArgumentNullException.ThrowIfNull(request);
        if (request.Action.Type=="Thread")
        {
            int work=250_000;
            return ArticleTarget((double?)request.Index,request.Name,(double)(request.BeadIndex ?? 0),()=>
            {
                if (--work<0) throw new InvalidDataException("PDF remote article limit.");
            });
        }
        if (request.Action.Type is not ("GoToR" or "GoToE")) return null;
        if (request.StructureView is { } view && PageCount>0)
        {
            try
            {
                string key=Convert.ToHexString(request.StructureId.Span);
                if (Tagged.Ids.TryGetValue(key,out var item) && item.ObjectNumber is int id &&
                    Tagged.Objects.Values.All(node=>node.IdHex!=key || node.ObjectNumber==id))
                    return new(item.FirstContentPage ?? 1,view.Mode,view.Left,view.Top,view.Right,view.Bottom,view.Zoom)
                        { StructureObjectNumber=id };
            }
            catch (Exception ex) when (PdfDiagnostics.CanReport(ex))
            {
                file.Warnings.Add("Could not resolve a remote structure destination.");
            }
        }
        if (request.Destination is { } page) return page.Page>=1 && page.Page<=PageCount ? page : null;
        if (request.DestinationKey is { } keyBytes)
            return ByteDestination(keyBytes.Span);
        return request.LegacyName && request.DestinationName is string name ? ResolveDestination(name) : null;
    }

    PdfDestination? ByteDestination(ReadOnlySpan<byte> key)
    {
        var id=(Encoding.Latin1.GetString(key),false);
        if (ambiguousDestinations.Contains(id)) return null;
        return ResolveDestination(destinations.GetValueOrDefault(id));
    }

    /// <summary>Resolve one child step of an approved GoToE path. Results are indices
    /// into Attachments in this document. The application supplies the parent context
    /// for a P step and explicitly chooses whether to read or open a returned attachment.</summary>
    public IReadOnlyList<int> ResolveEmbeddedTarget(PdfEmbeddedTarget step)
    {
        ArgumentNullException.ThrowIfNull(step);
        CheckExtraction();
        if (step.Relation!="C") return [];
        if (step.NameKey is { } name)
        {
            FileEntry? selected=null;
            foreach (var member in Inventory.Members)
            {
                if (!member.Key.AsSpan().SequenceEqual(name.Span)) continue;
                if (selected!=null) return [];
                selected=member.Entry;
            }
            return selected?.Indices.ToArray() ?? [];
        }

        int? page=step.PageIndex is int n && n>=0 && n<PageCount ? n+1 :
            step.PageKey is { } pageKey ? ByteDestination(pageKey.Span)?.Page : null;
        if (!page.HasValue) return [];
        var annots=file.Array(Page(page.Value).Page.Get("Annots"));
        Dict? chosen=null;
        if (step.AnnotationIndex is int index)
        {
            if ((uint)index<(uint)annots.Length) chosen=file.Dictionary(annots[index]);
        }
        else if (step.AnnotationName is string match)
        {
            foreach (var raw in annots)
            {
                if (file.Dictionary(raw) is not { Stream:null } annotation ||
                    file.Resolve(annotation.Get("NM")) is not byte[] key || file.Text(key)!=match) continue;
                if (chosen!=null) return [];
                chosen=annotation;
            }
        }
        return chosen!=null && Inventory.FromAnnotation.TryGetValue(chosen,out var entry)
            ? entry.Indices.ToArray() : [];
    }

    PdfDestination? RemoteView(object?[] items,int number)
    {
        if (items.Length<2) return null;
        string mode=file.Name(items[1]);
        if (items.Length!=DestinationLength(mode)) return null;
        for (int i=2;i<items.Length;i++)
            if (file.Resolve(items[i]) is not (null or double)) return null;
        if (mode=="XYZ" && file.Resolve(items[4]) is < 0.0) return null;
        return View(items,number);
    }
}
