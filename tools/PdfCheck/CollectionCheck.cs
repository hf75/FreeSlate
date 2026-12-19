using System.Text.Json;
using FreeSlate;

static class CollectionCheck
{
    internal static void Run(PdfDocument pdf, string json, string? destination)
    {
        using var request = JsonDocument.Parse(File.ReadAllBytes(json));
        var settings = request.RootElement;
        var session = pdf.EditCollection(Flag(settings,"create"));
        var result = new List<object?>();
        static bool Flag(JsonElement e, string key) => e.TryGetProperty(key, out var v) && v.GetBoolean();
        foreach (var step in settings.GetProperty("steps").EnumerateArray())
        {
            string? Text(string key) => step.TryGetProperty(key, out var v) ? v.GetString() : null;
            int? Optional(string key) => step.TryGetProperty(key, out var v) && v.ValueKind != JsonValueKind.Null ?
                v.GetInt32() : null;
            int Id() => step.GetProperty("id").GetInt32();
            string Name() => Text("name") ?? throw new InvalidDataException("A name is required.");
            string Key() => Text("key") ?? throw new InvalidDataException("A field key is required.");
            try
            {
                switch (Text("op"))
                {
                    case "go": session.Navigate(Optional("id")); break;
                    case "select": session.Select(Optional("id")); break;
                    case "initial": session.SetInitial(Optional("id")); break;
                    case "order":
                        session.OrderBy(step.GetProperty("keys").EnumerateArray()
                            .Select(e => new PdfCollectionSort(e[0].GetString()!,e[1].GetBoolean())), Flag(step,"persist"));
                        break;
                    case "layout": session.SetLayout(Name()); break;
                    case "split":
                        session.SetSplit(Name(),step.TryGetProperty("position",out var p) ? p.GetDouble() : null);
                        break;
                    case "column": session.SetColumn(Key(),Name(),Id(),!Flag(step,"hidden")); break;
                    case "add-column":
                        session.AddColumn(Key(),Name(),Text("type")!,Id(),!Flag(step,"hidden"),!Flag(step,"locked"));
                        break;
                    case "set": session.SetValue(Id(),Key(),Text("value"),Text("prefix"),Flag(step,"folder")); break;
                    case "folder": result.Add(session.AddFolder(Name(), Optional("parent"))); break;
                    case "rename": session.RenameFolder(Id(), Name()); break;
                    case "move-folder": session.MoveFolder(Id(),Optional("parent")!.Value); break;
                    case "drop-folder": session.RemoveEmptyFolder(Id()); break;
                    case "associate":
                    case "related":
                    case "add":
                        var data=Convert.FromBase64String(Text("bytes")!);
                        string type=Text("type") ?? "application/octet-stream", description=Text("description") ?? "";
                        PdfLosslessFilter[]? order=null;
                        if (step.TryGetProperty("filters",out var filters))
                        {
                            order=filters.Deserialize<PdfLosslessFilter[]>(new JsonSerializerOptions
                            {
                                PropertyNamingPolicy=JsonNamingPolicy.CamelCase,AllowDuplicateProperties=false,
                                UnmappedMemberHandling=System.Text.Json.Serialization.JsonUnmappedMemberHandling.Disallow
                            }) ?? throw new InvalidDataException("Expected a PDF filter list.");
                        }
                        if (Text("op")=="associate")
                        {
                            var pages=step.TryGetProperty("pages",out var pgs) ? pgs.Deserialize<int[]>() : null;
                            result.Add(session.AddAssociatedFile(Name(),data,Text("relationship")!,
                                step.GetProperty("modified").GetDateTimeOffset(),type,description,Optional("parent"),
                                !step.TryGetProperty("catalog",out var catalog) || catalog.GetBoolean(),pages,order));
                        }
                        else if (Text("op")=="related") result.Add(session.AddRelatedFile(Id(),Text("extension")!,data,type,order));
                        else if (order!=null) result.Add(session.AddFilteredFile(Name(),data,order,type,description,Optional("parent")));
                        else result.Add(session.AddFile(Name(),data,type,description,Optional("parent")));
                        break;
                    case "remove": session.RemoveItem(Id()); break;
                    case "move": session.MoveItem(Id(),Optional("parent")!.Value,Text("name")); break;
                    case "thumbnail": result.Add(pdf.CollectionFolderThumbnail(Id())); break;
                    case "open":
                        using (var child = session.OpenItem(Id(),Text("password")))
                            result.Add(new { child.Version,child.PageCount,child.Collection,child.Title });
                        break;
                    case "list":
                        result.Add(new
                        {
                            session.CurrentFolderId,session.SelectedItemId,session.RootFolderId,session.Modified,
                            session.Fields,session.Layout,session.Ordering,
                            Folders = session.Folders(Flag(step,"recursive")),
                            Items = session.Items(Flag(step,"recursive"),Text("search"))
                        });
                        break;
                    default: throw new InvalidDataException("Unknown collection command.");
                }
            }
            catch (Exception ex) when (Flag(step,"catch"))
            {
                result.Add(new { Error = ex.GetType().Name });
            }
        }
        if (destination != null)
        {
            using var copy = new MemoryStream();
            session.Save(copy);
            using var output = File.Open(destination, FileMode.CreateNew, FileAccess.Write);
            copy.WriteTo(output);
        }
        Console.WriteLine(JsonSerializer.Serialize(new { pdf.Collection, session.Modified, Result = result }));
    }
}
