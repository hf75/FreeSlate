using System.Security.Cryptography.X509Certificates;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>One template field after composition. Page starts at one, Ordinal
/// starts at zero on each page. Several placements may share a target name.</summary>
public sealed record PdfFdfPlacement(int Page,int Ordinal,string Template,string SourceName,string TargetName);

public sealed partial class PdfDocument
{
    /// <summary>Append named pages from an FDF catalog to an independent copy.
    /// Each external file key must be mapped explicitly to an already open document.
    /// No path, URL, script or action supplied by the FDF is followed. Supply
    /// credentials again to check an encrypted output before it is committed.
    /// The input documents and any session edits remain unchanged.</summary>
    public IReadOnlyList<PdfFdfPlacement> WriteFdfPages(Stream output,PdfFdfDocument data,
        IReadOnlyDictionary<string,PdfDocument>? templateFiles=null,string? password=null,
        X509Certificate2? certificate=null,CancellationToken cancellationToken=default)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        CheckNewOutput(output);
        ArgumentNullException.ThrowIfNull(data);
        cancellationToken.ThrowIfCancellationRequested();
        if (inActionCallback) throw new InvalidOperationException("Reentrant FDF page import.");
        if (data.Pages.Count==0) throw new ArgumentException("Expected an FDF page list.",nameof(data));
        if (HasXfa || IsTagged || file.Catalog.Get("StructTreeRoot")!=null)
            throw new NotSupportedException("FDF page import requires a fixed, untagged page tree.");
        if (String.CompareOrdinal(Version,"1.3")<0 || data.Pages.Count>10000 || data.Pages.Count+pages.Count>250000)
            throw new NotSupportedException("Unsupported FDF import version or page count.");
        if (!AccessRights.CanAssemble) throw new UnauthorizedAccessException("PDF permissions prohibit page assembly.");
        RequireDocumentChange();
        if (data.Identifiers.Count>0 && !file.MatchesFdfId(data.Identifiers[0]))
            throw new InvalidDataException("This FDF names a different PDF identifier.");
        if (data.HasDifferences || data.Annotations.Count!=0 || data.EmbeddedCount!=0)
            throw new NotSupportedException("A mixed FDF needs separate decisions for differences, annotations or embedded files.");

        var plan=file.CreatePlan();
        var composer=new FdfComposer(this,plan,cancellationToken);
        composer.Append(data,templateFiles);
        cancellationToken.ThrowIfCancellationRequested();

        CommitFdfCopy(output,plan,composer,composer.Placements.Select(p=>p.TargetName),
            data.Pages.Count,password,certificate,cancellationToken);
        return composer.Placements.AsReadOnly();
    }

    void CommitFdfCopy(Stream output,ObjectPlan plan,FdfComposer composer,IEnumerable<string> names,
        int addedPages,string? password,X509Certificate2? certificate,CancellationToken cancellationToken)
    {
        var fields=names.Distinct(StringComparer.Ordinal).ToArray();
        var now=DateTime.UtcNow;
        // Generate appearances in a private, reopened document. Merge the
        // changes into the first plan, never publish the temporary revision.
        byte[] Bytes(bool final)
        {
            byte[]? xmp=final ? UpdatePacketDates(now,plan,null) : null;
            byte[] suffix=file.RevisionUpdate(now,xmp,plan,touchInfo:final,token:cancellationToken);
            if ((long)file.Original.Length+suffix.Length>PdfFile.Limit)
                throw new InvalidDataException("FDF copy size limit.");
            byte[] bytes=new byte[file.Original.Length+suffix.Length];
            file.Original.Span.CopyTo(bytes);
            suffix.CopyTo(bytes,file.Original.Length);
            return bytes;
        }
        PdfDocument Read(byte[] bytes,int revisions=1,PdfDiagnostics? diagnostics=null)
        {
            var combined=new PdfDocument(new PdfFile(bytes,password,certificate,diagnostics:diagnostics));
            if (combined.pages.Count!=pages.Count+addedPages || combined.Revisions.Count!=Revisions.Count+revisions)
            {
                combined.Dispose();
                throw new InvalidDataException("Could not verify the FDF copy.");
            }
            return combined;
        }
        if (fields.Length!=0 || composer.HasFlagChanges || composer.HasMarkup)
        {
            using var temporary=plan.Empty ? Read(file.Original.ToArray(),0) : Read(Bytes(false));
            if (composer.HasMarkup) composer.AddMarkupAppearances(temporary);
            else composer.ApplyValues(temporary);
        }
        cancellationToken.ThrowIfCancellationRequested();
        if (plan.Empty) throw new InvalidDataException("No applicable FDF changes.");
        var result=Bytes(true);
        var check=composer.HasMarkup ? new PdfDiagnostics { Cancellation=cancellationToken } : null;
        using (var verified=Read(result,diagnostics:check))
        {
            if (check!=null) composer.VerifyMarkup(verified,check);
            foreach (var name in fields)
                _=verified.Binding(name);
        }
        cancellationToken.ThrowIfCancellationRequested();
        output.Write(result);
    }

    sealed partial class FdfComposer(PdfDocument target,ObjectPlan plan,CancellationToken token)
    {
        internal readonly List<PdfFdfPlacement> Placements=[];
        readonly Dictionary<PdfDocument,Dictionary<string,TemplateSource>> sources=[];
        readonly Dictionary<TemplateSource,Reference> programs=[];
        int budget=2_000_000;
        long remainingNames=16_000_000;

        void Charge(int units=1)
        {
            if ((budget-=units)<0) throw new InvalidDataException("FDF template work limit.");
            token.ThrowIfCancellationRequested();
        }

        internal void Append(PdfFdfDocument data,IReadOnlyDictionary<string,PdfDocument>? templateFiles)
        {
            AuthorizeSources(data,templateFiles);
            var tree=target.file.Dictionary(target.file.Catalog.Get("Pages"))!;
            var root=target.file.ReferenceTo(tree);
            var kids=target.file.Array(tree.Get("Kids")).ToList();
            if (kids.Count==0 || target.file.Num(tree.Get("Count"))!=target.pages.Count)
                throw new InvalidDataException("Invalid target page tree.");
            var imports=new List<Tile>();
            var pages=new List<Sheet>();
            foreach (var page in data.Pages)
            {
                Charge();
                if (page.Templates.Count==0) throw new InvalidDataException("An FDF page needs a template.");
                var body=new Dict { ["Type"]="Page",["Parent"]=root };
                var sheet=new Sheet(target.pages.Count+pages.Count+1,body,plan.Add(body));
                kids.Add(sheet.Address);
                pages.Add(sheet);
                int ordinal=0;
                foreach (var template in page.Templates)
                {
                    Charge();
                    var doc=PageSource(template.Page);
                    var content=Find(doc,template.Page.Name);
                    var tile=new Tile(sheet,ordinal++,template,content);
                    Draw(tile);
                    CollectWidgets(tile);
                    imports.Add(tile);
                }
            }
            var patch=plan.Patch(tree);
            patch["Count"]=target.pages.Count+pages.Count;
            patch["Kids"]=kids.ToArray();
            if (imports.Any(i=>i.Widgets.Count!=0)) ImportFields(imports);
            foreach (var sheet in pages)
            {
                Charge();
                sheet.Body["Resources"]=new Dict { ["XObject"]=sheet.Forms };
                sheet.Body["Contents"]=plan.Add(new Dict { Stream=System.Text.Encoding.ASCII.GetBytes(sheet.Program.ToString()) });
                if (sheet.Annotations.Count!=0) sheet.Body["Annots"]=plan.Add(sheet.Annotations.ToArray());
            }
        }

        sealed record Sheet(int Number,Dict Body,Reference Address)
        {
            internal readonly Dict Forms=new();
            internal readonly System.Text.StringBuilder Program=new();
            internal readonly List<object?> Annotations=[];
            internal int Rotation;
            internal double Unit;
        }

        sealed record TemplateSource(PdfDocument Document,Dict Body,PdfPage? Page);
        sealed record Tile(Sheet Sheet,int Ordinal,PdfFdfTemplate Template,TemplateSource Source)
        {
            internal readonly List<TemplateWidget> Widgets=[];
        }

        TemplateSource Find(PdfDocument doc,string name)
        {
            if (!sources.TryGetValue(doc,out var items))
            {
                doc.CheckExtraction();
                if (!doc.VersionCompatibility.Supported)
                    throw new NotSupportedException("Cannot import a template with an unsupported PDF version.");
                if (doc.HasXfa || doc.IsTagged || doc.file.Catalog.Get("StructTreeRoot")!=null ||
                    String.CompareOrdinal(doc.Version,target.Version)>0)
                    throw new NotSupportedException("The template source has incompatible page semantics or version.");
                sources.Add(doc,items=new(StringComparer.Ordinal));
                foreach (var (entry,body) in doc.NamedPageEntries())
                {
                    Charge();
                    var visible=entry.Page is int n ? doc.Page(n) : null;
                    if (entry.Name.Length is 0 or >4096 || (remainingNames-=entry.Name.Length)<0 ||
                        !items.TryAdd(entry.Name,new(doc,body,visible)))
                        throw new InvalidDataException("Invalid or ambiguous named page.");
                }
            }
            return items.TryGetValue(name,out var value) ? value : throw new InvalidDataException("Unknown FDF named page.");
        }
    }
}
