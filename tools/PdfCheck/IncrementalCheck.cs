using System.Security.Cryptography.X509Certificates;
using System.Text.Json;
using System.Text.Json.Serialization;
using FreeSlate;

internal static class IncrementalCheck
{
    sealed record Input(PdfPageEdit[]? Pages = null,PdfMetadataEdit? Metadata = null,
        Dictionary<string,string[]>? Fields = null,Dictionary<int,bool>? Layers = null,
        int? Configuration = null,string? CollectionLayout = null,PdfNoteEdit[]? Notes = null,
        PdfNoteChange[]? NoteChanges = null,string? TargetVersion = null,
        PdfDeveloperExtension[]? ExtensionUpdates = null,bool CompressObjects = false,PdfStructureEdit[]? Structure = null,
        PdfCaptureEdit[]? Captures = null,PdfRequirementDeclaration[]? Requirements = null,
        bool LegacyIndirectPrevious = false);

    internal static int Amend(PdfDocument doc,string output,string changes,CheckSession.Payload? probe=null)
    {
        using var request = File.OpenRead(changes);
        if (request.Length > 16*1024*1024) return 2;
        var input = JsonSerializer.Deserialize<Input>(request,new JsonSerializerOptions
        {
            UnmappedMemberHandling = JsonUnmappedMemberHandling.Disallow,
            Converters = { new JsonStringEnumConverter<PdfTextEncoding>(allowIntegerValues:false),
                new JsonStringEnumConverter<PdfPrinterMarkSymbol>(allowIntegerValues:false) },
            AllowDuplicateProperties = false
        }) ?? throw new InvalidDataException("Expected a PDF edit.");
        if (input.Fields != null)
            foreach (var (name,values) in input.Fields)
            {
                ArgumentNullException.ThrowIfNull(values);
                if (values.Any(v => v == null)) throw new ArgumentException("Expected text field values.");
                doc.SetFieldValues(name,values);
            }
        if (input.Configuration is int config) doc.ConfigureLayers(config);
        if (input.Layers != null)
            foreach (var (index,visible) in input.Layers) doc.SetLayerVisible(index,visible);
        PdfCollectionSession? collection = null;
        if (input.CollectionLayout != null)
        {
            collection = doc.EditCollection();
            collection.SetLayout(input.CollectionLayout);
        }
        var edit = new PdfRevisionEdit
        {
            Pages = input.Pages, Metadata = input.Metadata, Notes = input.Notes, NoteChanges = input.NoteChanges,
            SaveFormValues = input.Fields != null, SaveLayerChanges = input.Layers != null,
            Collection = collection, TargetVersion = input.TargetVersion, ExtensionUpdates = input.ExtensionUpdates,
            CompressObjects = input.CompressObjects, Structure = input.Structure, Captures = input.Captures,
            Requirements = input.Requirements, LegacyIndirectPrevious = input.LegacyIndirectPrevious
        };
        using var data = new MemoryStream();
        if (input.TargetVersion != null || input.ExtensionUpdates is { Length:>0 } || input.Requirements != null || input.LegacyIndirectPrevious)
        {
            using var recipient = Environment.GetEnvironmentVariable("FREESLATE_PDF_CERT_PEM") is { Length:>0 } path
                ? X509Certificate2.CreateFromPemFile(path,Environment.GetEnvironmentVariable("FREESLATE_PDF_KEY_PEM")) : null;
            var report = doc.WriteCheckedIncrementalCopy(data,edit,Environment.GetEnvironmentVariable("FREESLATE_PDF_PASSWORD"),recipient);
            Console.WriteLine(JsonSerializer.Serialize(new { report.Outcome, report.Completed,
                Codes = report.Issues.Select(i=>i.Code).Distinct() }));
        }
        else doc.WriteIncrementalCopy(data,edit);
        if (probe!=null)
        {
            // Run the same serializer, with no destination path in the worker.
            if (data.Length>16*1024*1024) return int.MinValue;
            probe.Revision=data.ToArray();
            return 0;
        }
        using var target = File.Open(output,FileMode.CreateNew,FileAccess.Write);
        data.WriteTo(target);
        return 0;
    }

    internal static int Contract(PdfDocument doc,PdfDocument other)
    {
        var request = new PdfRevisionEdit { Pages = [new(1) { Rotation = doc.PageInfo(1).Rotation+90 }] };
        using var output = new MemoryStream();
        var result = new Dictionary<string,bool>();
        void Expect<T>(string name,Action operation) where T:Exception
        {
            long length = output.Length;
            try { operation(); result[name] = false; }
            catch (T) { result[name] = output.CanWrite && output.Length == length; }
        }
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();
        Expect<OperationCanceledException>("Canceled",() => doc.WriteIncrementalCopy(output,request,cancellation.Token));
        Expect<ArgumentException>("LateInvalidPage",() => doc.WriteIncrementalCopy(output,request with
        {
            Pages = [request.Pages![0],new(doc.PageCount+1) { Rotation = 90 }]
        }));
        Expect<ArgumentException>("DifferentDocument",() => doc.WriteIncrementalCopy(output,request with
        {
            Collection = other.EditCollection(create:true)
        }));
        Expect<ArgumentException>("NonFinite",() => doc.WriteIncrementalCopy(output,request with
        {
            Pages = [new(1) { ArtBox = new(0,0,double.PositiveInfinity,5) }]
        }));
        Expect<System.Xml.XmlException>("InvalidMetadata",() => doc.WriteIncrementalCopy(output,request with
        {
            Metadata = new PdfMetadataEdit { Producer = "a\0b" }
        }));
        using var stream = new StaticCheck.NonSeekable();
        doc.WriteIncrementalCopy(stream,request);
        using var read = PdfDocument.Open(new MemoryStream(stream.ToArray()));
        result["NonSeekable"] = read.PageInfo(1).Rotation == (doc.PageInfo(1).Rotation+90)%360 &&
            read.Revisions.Count == doc.Revisions.Count+1;
        output.WriteByte(3);
        Expect<ArgumentException>("NotEmpty",() => doc.WriteIncrementalCopy(output,request));
        result["Unchanged"] = output.ToArray() is [3] && doc.PageInfo(1).Rotation == other.PageInfo(1).Rotation;
        Console.WriteLine(JsonSerializer.Serialize(result));
        return result.Values.All(v => v) ? 0 : 1;
    }
}
