using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Stream metadata only. Length is the stored stream size before PDF filters,
/// or null when the bytes come from a self-describing external sound source.
/// A file specification may additionally declare the original file size.</summary>
public sealed record PdfMediaAsset(string Name, string Format, long? Length)
{
    public long? DeclaredSize { get; init; }
    public bool Supplied { get; init; }
    internal string? SourceUrl { get; init; }
    public double? SampleRate { get; init; }
    public int? Channels { get; init; }
    public int? BitsPerSample { get; init; }
}

/// <summary>An inert annotation descriptor. Unresolved external references supply no playable assets.</summary>
public sealed record PdfMedia(int Page, string Type, string Title, IReadOnlyList<PdfMediaAsset> Assets)
{
    public PdfMediaAsset? Poster { get; init; }
    /// <summary>Zero-based annotation position, or -1 for a document, page or outline action.</summary>
    public int AnnotationIndex { get; init; }
    public int? AnnotationObject { get; init; }
}

public sealed partial class PdfDocument
{
    IReadOnlyList<PdfMedia>? media;
    List<List<Dict>> mediaStreams = [];
    List<Dict> mediaOwners = [];
    Dictionary<Dict, List<Dict>>? screenActions;
    List<Dict> ScreenActions(Dict target)
    {
        if (screenActions == null)
        {
            // A link or page-open action can target a different annotation.
            // Index only action dictionaries. Never search script bodies.
            var entries = new Dictionary<Dict, List<Dict>>();
            int left = 250000;
            foreach (var location in ComponentDictionaries(default))
            {
                var action = location.Owner;
                if (location.Role != "Action" && file.Name(action.Get("Type")) != "Action" ||
                    file.Name(action.Get("S")) != "Rendition" || file.Dictionary(action.Get("AN")) is not { } an) continue;
                if (--left < 0) throw new InvalidDataException("PDF screen action count limit.");
                if (!entries.TryGetValue(an, out var list)) entries[an] = list = [];
                list.Add(action);
            }
            screenActions = entries;
        }
        return screenActions.GetValueOrDefault(target) ?? [];
    }

    Dict MediaStream(int index, int asset)
    {
        _ = Media;
        if ((uint)index >= mediaStreams.Count) throw new ArgumentOutOfRangeException(nameof(index));
        if ((uint)asset >= mediaStreams[index].Count) throw new ArgumentOutOfRangeException(nameof(asset));
        return mediaStreams[index][asset];
    }

    void CheckMediaGrant(Dict stream)
    {
        // A sound can be an external stream backed by an embedded file.
        // Apply recipient restrictions to every source of the returned bytes.
        for (int depth=0;;depth++)
        {
            file.CheckAssetGrant(stream);
            if (file.EmbeddedExternal(stream) is not { } backing) return;
            if (depth>=64) throw new InvalidDataException("Media source dependency limit.");
            stream=backing;
        }
    }

    /// <summary>Copy a zero-based available asset after PDF stream decoding. No external files
    /// are resolved. Neither the name nor the content of this asset is trusted.</summary>
    public byte[] ReadMediaAsset(int index, int asset = 0)
    {
        CheckExtraction();
        var data = MediaStream(index, asset);
        CheckMediaGrant(data);
        return DecodeMedia(data).ToArray();
    }

    byte[] DecodeMedia(Dict stream)
    {
        // An image sample plane has no supported playback interpretation.
        // In particular, never dispatch it to the raw waveform path.
        var filter = file.FilterNames(stream);
        if (file.Name(filter is object?[] list ? list.LastOrDefault() : filter) is
            "DCTDecode" or "DCT" or "JPXDecode" or "JBIG2Decode")
            throw new NotSupportedException("Image filter on an embedded PDF media stream.");
        return file.Decode(stream);
    }

    /// <summary>Movie, sound, 3D and rich-media annotations in page order. Does not extract
    /// media payloads, resolve external files, activate configurations or execute scripts.</summary>
    public IReadOnlyList<PdfMedia> Media
    {
        get
        {
            ObjectDisposedException.ThrowIf(disposed, this);
            return media ??= ReadMedia();
        }
    }

    // ISO 32000-1, 13.3, 13.4, 13.6 and ISO 32000-2, 13.7.
    IReadOnlyList<PdfMedia> ReadMedia()
    {
        var result = new List<PdfMedia>();
        var streams = new List<List<Dict>>();
        var owners = new List<Dict>();
        var pending = new Dictionary<(int,int),MediaBinding>();
        long labelBudget=16L*1024*1024;
        int budget = 1_000_000;
        void Count()
        {
            if (--budget < 0) throw new InvalidDataException("PDF media entry limit.");
        }
        PdfMediaAsset SoundAsset(Dict sound, string label = "")
        {
            if (file.ExternalData(sound))
                return new(label,"External",file.EmbeddedExternal(sound)?.Stream?.LongLength);
            return new(label,file.Name(sound.Get("CO"),file.Name(sound.Get("E"),"Raw")),sound.Stream!.LongLength)
            {
                SampleRate=file.Resolve(sound.Get("R")) as double?,
                Channels=(int)file.Num(sound.Get("C"),1),BitsPerSample=(int)file.Num(sound.Get("B"),8)
            };
        }
        var sounded=new HashSet<Dict>();
        // Inspect only action roots, additional annotation triggers and their
        // ordered Next links. Never follow data pointers or execute actions.
        List<Dict>? ActionSounds(Dict? action, Dict? additional)
        {
            if (file.IgnoreLegacyFormsAndMedia) return null;
            if (additional == null && (action == null ||
                action.Get("Next") == null && file.Name(action.Get("S")) != "Sound")) return null;
            List<Dict>? sounds = null;
            var visited = new HashSet<Dict>();
            var unique = new HashSet<Dict>();
            void Visit(object? raw)
            {
                foreach (var node in ActionSequence(file,raw,visited,Count))
                {
                    if (file.Name(node.Get("S")) != "Sound") continue;
                    sounded.Add(node);
                    sounds ??= [];
                    if (file.Dictionary(node.Get("Sound")) is { Stream: not null } audio &&
                        file.DataAvailable(audio) && unique.Add(audio)) sounds.Add(audio);
                }
            }
            if (action != null) Visit(action);
            if (additional != null)
                foreach (var trigger in additional.Values) Visit(trigger);
            return sounds;
        }

        for (int i = 0; i < pages.Count; i++)
        {
            var annotations = file.Array(pages[i].Page.Get("Annots"));
            for (int annotationIndex = 0; annotationIndex < annotations.Length; annotationIndex++)
            {
                var item = annotations[annotationIndex];
                if (file.Dictionary(item) is not { } annotation) continue;
                string type = file.Name(annotation.Get("Subtype"));
                if (file.IgnoreLegacyMedia(type)) continue;
                var action = file.Dictionary(annotation.Get("A"));
                var additional = file.Dictionary(annotation.Get("AA"));
                var sounds = ActionSounds(action, additional);
                bool mediaAnnotation = type is "Movie" or "Sound" or "3D" or "RichMedia" or "Screen";
                if (!mediaAnnotation && sounds == null) continue;
                Count();
                string title = file.Text(annotation.Get("T") ?? annotation.Get("Contents") ?? annotation.Get("NM"));
                var assets = new List<PdfMediaAsset>();
                var sources = new List<Dict>();
                var seen = new HashSet<Dict>();
                PdfMediaAsset? poster = null;
                var requests=new Dictionary<object,PdfMediaReference>(ReferenceEqualityComparer.Instance);

                void Embedded(object? entry, string fallbackName = "", string fallbackFormat = "", string? clipType = null)
                {
                    Count();
                    if (file.Dictionary(entry) is not { } spec || file.Dictionary(spec.Get("EF")) is not { } ef)
                    {
                        if (type is "Movie" or "Screen" && file.Resolve(entry) is { } raw &&
                            !requests.ContainsKey(raw) &&
                            DescribePendingMedia(raw,type,clipType??fallbackFormat,result.Count,requests.Count) is { } request)
                        {
                            if ((labelBudget-=request.Name.Length+request.ContentType.Length+request.FileSystem.Length)<0)
                                throw new InvalidDataException("Media reference label limit.");
                            requests.Add(raw,request);
                        }
                        return;
                    }
                    foreach (string key in file.FileKeys(media: true))
                    {
                        if (file.Dictionary(ef.Get(key)) is not { Stream: not null } embedded ||
                            !file.DataAvailable(embedded) || !seen.Add(embedded)) continue;
                        string name = file.Text(spec.Get("UF") ?? spec.Get(key) ?? spec.Get("F"));
                        if (name.Length == 0) name = fallbackName;
                        double declared = file.Num(file.Dictionary(embedded.Get("Params"))?.Get("Size"), -1);
                        sources.Add(embedded);
                        // 13.2.4.2. In a media clip CT takes the place of
                        // the embedded stream subtype, even when CT is absent.
                        assets.Add(new(name, clipType ?? file.Name(embedded.Get("Subtype"), fallbackFormat), embedded.Stream.LongLength)
                        {
                            DeclaredSize = declared is >= 0 and <= long.MaxValue ? (long)declared : null
                        });
                    }
                }

                switch (type)
                {
                    case "Movie" when file.Dictionary(annotation.Get("Movie")) is { } movie:
                        Embedded(movie.Get("F"));
                        if (file.Dictionary(movie.Get("Poster")) is { Stream: not null } image &&
                            file.Name(image.Get("Subtype")) == "Image" && image.Get("F") == null)
                        {
                            var filter = file.FilterNames(image);
                            var format = file.Name(filter is object?[] filters ? filters.LastOrDefault() : filter, "Image");
                            poster = new("Poster", format, image.Stream.LongLength);
                        }
                        break;
                    case "Sound" when file.Dictionary(annotation.Get("Sound")) is { Stream: not null } sound &&
                        file.DataAvailable(sound):
                        sources.Add(sound);
                        assets.Add(SoundAsset(sound,file.Name(annotation.Get("Name"))));
                        break;
                    case "3D":
                        var artwork = file.Dictionary(annotation.Get("3DD"));
                        if (artwork is { Stream: null }) artwork = file.Dictionary(artwork.Get("3DD"));
                        if (artwork?.Stream != null && artwork.Get("F") == null)
                        {
                            sources.Add(artwork);
                            assets.Add(new(file.Text(artwork.Get("Name")), file.Name(artwork.Get("Subtype")), artwork.Stream.LongLength));
                        }
                        break;
                    case "Screen":
                        // 13.2.3-4. Enumerate alternatives in preference order. A section
                        // references its source clip. Extraction always returns the full asset.
                        var visited = new HashSet<Dict>();
                        var clips = new HashSet<Dict>();
                        void Visit(object? value)
                        {
                            foreach (var node in ActionSequence(file,value,visited,Count))
                            {
                                if (file.Name(node.Get("S")) != "Rendition" ||
                                    file.Dictionary(node.Get("AN")) is { } target && target != annotation) continue;
                                foreach (var entry in RenditionObjects(file,node.Get("R"),clips,Count))
                                {
                                    var kind = file.Name(entry.Get("S"));
                                    if (kind == "MR" && title.Length == 0) title = file.Text(entry.Get("N"));
                                    if (kind != "MCD") continue;
                                    if (file.Dictionary(entry.Get("D")) is { Stream:not null } form &&
                                        file.Name(form.Get("Subtype")) == "Form" && file.Resolve(form.Get("F")) == null)
                                    {
                                        if (seen.Add(form))
                                        {
                                            sources.Add(form);
                                            assets.Add(new(file.Text(entry.Get("N")), "Form", form.Stream.LongLength));
                                        }
                                    }
                                    else Embedded(entry.Get("D"),file.Text(entry.Get("N")),clipType:file.Text(entry.Get("CT")));
                                }
                            }
                        }
                        Visit(action);
                        if (additional != null)
                            foreach (var entry in additional.Values) Visit(entry);
                        foreach (var remote in ScreenActions(annotation)) Visit(remote);
                        break;
                    case "RichMedia" when file.Dictionary(annotation.Get("RichMediaContent")) is { } content:
                        foreach (var pair in Pairs(content.Get("Assets"), "Names"))
                            Embedded(pair.Value, file.Text(pair.Key));
                        // An instance can refer directly to an embedded file outside the name tree.
                        foreach (var raw in file.Array(content.Get("Configurations")))
                        {
                            Count();
                            if (file.Dictionary(raw) is not { } configuration) continue;
                            if (title.Length == 0) title = file.Text(configuration.Get("Name"));
                            foreach (var entry in file.Array(configuration.Get("Instances")))
                            {
                                Count();
                                if (file.Dictionary(entry) is { } instance)
                                    Embedded(instance.Get("Asset"), fallbackFormat:
                                        file.Name(instance.Get("Subtype"), file.Name(configuration.Get("Subtype"))));
                            }
                        }
                        break;
                }
                if (mediaAnnotation && !(type == "Screen" && assets.Count == 0 && requests.Count == 0 && sounds != null))
                {
                    foreach (var (specification,request) in requests)
                        pending.Add((result.Count,request.ReferenceIndex),new(request,specification,assets));
                    result.Add(new(i + 1, type, title, assets.AsReadOnly()) { Poster = poster,
                        AnnotationIndex = annotationIndex, AnnotationObject = annotation.Number });
                    owners.Add(annotation);
                    streams.Add(sources);
                }
                if (sounds != null)
                {
                    if (type == "Sound" && sources.Count != 0) sounds.Remove(sources[0]);
                    if (sounds.Count == 0 && type == "Sound") continue;
                    result.Add(new(i + 1, "SoundAction", title, sounds.Select(s=>SoundAsset(s,file.Name(annotation.Get("Name")))).ToList().AsReadOnly())
                        { AnnotationIndex = annotationIndex, AnnotationObject = annotation.Number });
                    owners.Add(annotation);
                    streams.Add(sounds);
                }
            }
        }
        // Document OpenAction, outline, field, navigation-node and page
        // actions may play a Sound stream with no annotation at all.
        var catalog=file.Catalog;
        if (!file.IgnoreLegacyFormsAndMedia && (catalog.Get("OpenAction")!=null || catalog.Get("AA")!=null ||
            catalog.Get("Outlines")!=null || catalog.Get("AcroForm")!=null ||
            pages.Any(p=>p.Page.Get("AA")!=null || p.Page.Get("PresSteps")!=null)))
        {
            foreach (var component in ComponentDictionaries(default))
            {
                var action=component.Owner;
                if (component.Role!="Action" || file.Name(action.Get("S"))!="Sound" || !sounded.Add(action)) continue;
                Count();
                List<Dict> soundStreams=[];
                List<PdfMediaAsset> assets=[];
                if (file.Dictionary(action.Get("Sound")) is { Stream:not null } sound && file.DataAvailable(sound))
                {
                    soundStreams.Add(sound);
                    assets.Add(SoundAsset(sound));
                }
                result.Add(new(component.Page??1,"SoundAction","",assets.AsReadOnly()) { AnnotationIndex=-1 });
                owners.Add(action);
                streams.Add(soundStreams);
            }
        }
        pendingMedia = pending;
        mediaOwners = owners;
        mediaStreams = streams;
        return result.AsReadOnly();
    }
}
