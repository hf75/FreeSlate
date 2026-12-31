using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.Json.Serialization;
using FreeSlate;

// What a document says about itself: properties, opening, the view, the files in it and its layers.
internal static class SettingCheck
{
    static readonly JsonSerializerOptions Json = new()
    {
        UnmappedMemberHandling = JsonUnmappedMemberHandling.Disallow, Converters = { new JsonStringEnumConverter() }
    };

    // What an operation for separate copies can take as a step.
    internal sealed record Revision(string? TargetVersion = null,PdfPageEdit[]? Pages = null,PdfMetadataEdit? Metadata = null,PdfStructureEdit[]? Structure = null,
        PdfRequirementDeclaration[]? Requirements = null,PdfNoteEdit[]? Notes = null,Dictionary<int,bool>? Layers = null,Dictionary<string,string>? Values = null);

    internal static bool Apply(PdfEditSession session,EditCheck.Change step)
    {
        switch (step.Do)
        {
            case "properties": session.SetProperties(step.Properties!); return true;
            case "opening": session.SetOpening(step.Link?.Target?.New()); return true;
            case "view":
                // Only what is named changes.
                var now = JsonSerializer.SerializeToNode(session.Document.ViewerPreferences,Json)!.AsObject();
                foreach (var (key,value) in step.View!) now[key] = value?.DeepClone();
                session.SetViewerPreferences(now.Deserialize<PdfViewerPreferences>(Json)!);
                return true;
            case "attach":
                var added = session.AddAttachments(step.Attached!);
                var all = session.Document.Attachments;
                for (int i = 0; i < added.Count; i++)
                    if (all[added[i].Index] != added[i] || !session.Document.ReadAttachment(added[i].Index).AsSpan().SequenceEqual(step.Attached![i].Data)) throw new InvalidDataException("Another file has been added.");
                return true;
            case "detach": session.DeleteAttachments(step.Indices!); return true;
            case "describe": session.DescribeAttachment(step.Index,step.Text); return true;
            case "import":
                using (var data = File.OpenRead(step.File!))
                    if (session.ImportComments(PdfFdfDocument.Open(data)) is var number && number != step.Most) throw new InvalidDataException($"Imported {number} comments.");
                return true;
            case "apply edit":
                var edit = step.Edit!;
                foreach (var (index,visible) in edit.Layers ?? []) session.Document.SetLayerVisible(index,visible);
                foreach (var (name,value) in edit.Values ?? []) session.Document.SetFieldValue(name,value);
                session.Apply(step.Name!,new()
                {
                    TargetVersion = edit.TargetVersion, Pages = edit.Pages, Metadata = edit.Metadata, Structure = edit.Structure, Requirements = edit.Requirements,
                    Notes = edit.Notes, SaveLayerChanges = edit.Layers != null, SaveFormValues = edit.Values != null
                });
                return true;
            default: return false;
        }
    }

    internal static int List(PdfDocument pdf)
    {
        using (pdf)
            Console.WriteLine(JsonSerializer.Serialize(new
            {
                pdf.Version, pdf.Title, pdf.Metadata, Opening = LinkCheck.Told(pdf.Opening), View = pdf.ViewerPreferences,
                Attachments = pdf.Attachments.Select(a => new { a.Index,a.Name,a.Description,a.MediaType,a.Relationship,a.Page,a.TreeNames,Data = Convert.ToHexString(pdf.ReadAttachment(a.Index).AsSpan(0,Math.Min(64,pdf.ReadAttachment(a.Index).Length))) }),
                Associated = pdf.AssociatedFiles.Select(a => new { a.Name,a.Relationship,Sources = a.Sources.Select(s => new { s.Scope,s.Page }) })
            },Json));
        return 0;
    }
}
