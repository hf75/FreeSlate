namespace FreeSlate
{
    /// <summary>Page-associated annotations and their relationships.
    /// Counts include hidden states. No author, text or private type names
    /// are included. Program completion is recorded in ContentPrograms.</summary>
    public sealed record PdfAnnotationInspection(int Entries,int Annotations,int RepeatedReferences,
        int UnknownTypes,int AppearanceDictionaries,int NormalStreams,int RolloverStreams,
        int DownStreams,int DistinctAppearances,int RedactionOverlays,int RichTexts,int DefaultAppearances,
        int Replies,int GroupMembers,int Popups,int ReviewStates,int PrinterMarks,int TrapNetworks,
        IReadOnlyDictionary<string,int> Types);
}

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        sealed partial class AnnotationChecks
        {
            readonly Dictionary<string,int> types = new(StringComparer.Ordinal);
            readonly Dictionary<Dict,int> countedStates = [];
            readonly HashSet<Dict> overlays = [];
            readonly HashSet<object> rich = [];
            readonly HashSet<byte[]> programs = [];
            readonly bool modern = file.Version == "2.0";
            int entries, repeats, unknown, apCount, normalCount, rolloverCount, downCount;
            int repliesCount, members, reviewStates;

            PdfAnnotationInspection Summary() => new(entries,owners.Count,repeats,unknown,apCount,
                normalCount,rolloverCount,downCount,appearances.Count,overlays.Count,rich.Count,programs.Count,
                repliesCount,members,types.GetValueOrDefault("Popup"),reviewStates,
                types.GetValueOrDefault("PrinterMark"),types.GetValueOrDefault("TrapNet"),types.AsReadOnly());

            void Count(string kind)
            {
                if (Interpreter.KnownAnnotation(kind)) types[kind]=types.GetValueOrDefault(kind)+1;
                else unknown++;
            }

            // 12.5.5. A dictionary can be shared across the three slots or
            // many annotations. AS is per annotation and can select a state
            // with no stored stream. The normal state may supply the fallback.
            void Appearances(Dict d)
            {
                if (Get(d,"AP") is not Dict { Stream:null } ap) return;
                apCount++;
                bool stateNeeded=false;
                int CountStreams(string key)
                {
                    if (Get(ap,key) is not { } entry) return 0;
                    if (entry is not Dict value)
                    {
                        if (key!="N") Error("alternate","An alternate appearance must be a stream or state dictionary.","12.5.5");
                        return 0;
                    }
                    if (value.Stream != null)
                    {
                        Appearance(value);
                        return 1;
                    }
                    if (key!="N") stateNeeded=true;
                    if (countedStates.TryGetValue(value,out var known)) return known;
                    int count=0;
                    foreach (var raw in value.Values)
                    {
                        Step();
                        if (file.Dictionary(raw) is not { Stream:not null } program)
                        {
                            if (key=="N") file.Violation("12.5.5","AppearanceStream","Appearance states must reference streams.");
                            else Error("alternate","Each alternate appearance state requires a stream.","12.5.5");
                            continue;
                        }
                        Appearance(program);
                        count++;
                    }
                    return countedStates[value]=count;
                }
                int n=CountStreams("N"),r=CountStreams("R"),p=CountStreams("D");
                normalCount+=n;
                rolloverCount+=r;
                downCount+=p;
                if (stateNeeded && Get(d,"AS") is not string)
                    Error("alternateState","An alternate appearance subdictionary requires an AS name.");
                if (Get(d,"Subtype") is "PrinterMark" && n+r+p>1 && Get(d,"AS") is not string)
                    Error("printState","Multiple printer's mark appearances require an AS name.","14.11.3");
            }

            void Characteristics(Dict d,string kind)
            {
                if (Get(d,"AS") is not (null or string)) Error("state","AS must be an appearance state name.");
                foreach (string key in new[] {"CA","ca"})
                    if (Get(d,key) is not (null or double and >=0 and <=1))
                        Error("opacity","An annotation opacity must be a number in the unit interval.");
                if (Get(d,"BM") is { } blend && (blend is not string name || modern && !Interpreter.StandardBlend(name)))
                    Error("blend","An annotation blend mode must designate a standard blend mode.");
                if (Get(d,"Lang") is byte[] tag)
                {
                    string value=file.CheckedText(tag);
                    if (value.Length>0 && !PdfLanguage.Valid(value)) Error("language","Invalid annotation language identifier.","14.9.2");
                }
                if (Get(d,"Q") is { } q && kind is "FreeText" or "Redact" && !file.IsInteger(q))
                    Error("alignment","Q must be an integer.","12.5.6");
                if (kind is "Screen" or "Movie" && Get(d,"T") is { } text)
                {
                    if (text is byte[] bytes) file.CheckedText(bytes);
                    else Error("title","The title must be a text string.","12.5.6");
                }
                if (kind=="Redact")
                {
                    if (Get(d,"RO") is Dict { Stream:not null } overlay)
                    {
                        overlays.Add(overlay);
                        Appearance(overlay);
                    }
                    else if (Get(d,"IC") is { } color && color is not object?[] {Length:3})
                        Error("overlayColor","A redaction fill uses three DeviceRGB values.","12.5.6.23");
                    if (Get(d,"OverlayText") is byte[] label) file.CheckedText(label);
                }
                if (kind is "FreeText" || kind=="Redact" && Get(d,"OverlayText") != null && Get(d,"RO")==null)
                    if (Get(d,"DA") is byte[] program && programs.Add(program))
                    {
                        if ((textBudget-=program.Length)<0) throw new InvalidDataException("PDF annotation DA limit.");
                        var dr=file.Dictionary(file.Dictionary(file.Catalog.Get("AcroForm"))?.Get("DR"));
                        Interpreter.CheckDefaultAppearance(file,dr ?? new(),program,Step,
                            kind=="FreeText" ? "12.5.6.6" : "12.5.6.23");
                    }
            }

            void MarkupContent(Dict d,string kind)
            {
                const string clause="12.5.6.2";
                if (Get(d,"IT") is string intent && intent!=kind && kind switch
                {
                    "FreeText" => intent is not ("FreeTextCallout" or "FreeTextTypeWriter"),
                    "Line" => intent is not ("LineArrow" or "LineDimension"),
                    "Polygon" => intent is not ("PolygonCloud" or "PolygonDimension"),
                    "PolyLine" => intent!="PolyLineDimension",
                    "Stamp" when modern => intent is not ("StampSnapshot" or "StampImage"),
                    _ => false
                }) Error("intent","The markup intent does not belong to this annotation subtype.",clause);
                if (modern && kind=="Stamp" && Get(d,"IT") is string purpose && purpose!="Stamp" && Get(d,"Name")!=null)
                    Error("stampName","Only a rubber stamp intent can use Name.","12.5.6.12");
                if (Get(d,"ExData") is { } data && (data is not Dict { Stream:null } descriptor ||
                    Get(descriptor,"Type") is not "ExData" || Get(descriptor,"Subtype") is not string association ||
                    association!="Markup3D" && !(modern && association is "3DM" or "MarkupGeo")))
                    Error("externalData","Expected a typed markup external data dictionary.",clause);
                if (Get(d,"RT") is "Group") return;
                if (kind=="FreeText" && Get(d,"DS") is byte[] style && !PdfRichText.Declarations(Text(style)))
                    Error("richStyle","DS must contain a list of style declarations.","12.5.6.6");
                if (Get(d,"RC") is { } raw && raw is byte[] or Dict { Stream:not null } && rich.Add(raw))
                {
                    if (raw is Dict source && !file.DataAvailable(source))
                    {
                        report.Add(clause,"annotation.richExternal","External markup is unavailable.","Limitation");
                        return;
                    }
                    var bytes=raw is Dict stream ? file.Decode(stream) : null;
                    if ((textBudget-=bytes?.Length ?? 0)<0) throw new InvalidDataException("PDF annotation markup limit.");
                    PdfRichText.Validate(file.Version,raw is byte[] text ? file.CheckedText(text) : null,bytes,Step,
                        (code,message) => Error(code,message,clause),
                        message => report.Add(clause,"annotation.richExtension",message,"Limitation"));
                }
            }

            void Screen(Dict d)
            {
                const string clause="12.5.6.18";
                if (Get(d,"MK") is not { } raw) return;
                if (raw is not Dict { Stream:null } mk)
                {
                    Error("screenStyle","Screen MK must be an appearance characteristics dictionary.",clause);
                    return;
                }
                if (Get(mk,"R") is { } rot && (!file.IsInteger(rot) || (double)rot%90!=0))
                    Error("screenRotate","Screen appearance rotation must be an integral multiple of 90.",clause);
                foreach (string key in new[] {"BC","BG"})
                    if (Get(mk,key) is { } c && !Color(c))
                        Error("screenColor","Invalid screen border or background colour.",clause);
                if (Get(mk,"I") is { } item)
                {
                    if (mk.Get("I") is not Reference || item is not Dict { Stream:not null } icon ||
                        Get(icon,"Subtype") is not "Form")
                        Error("screenIcon","The screen icon must be an indirect form XObject.",clause);
                    else Appearance(icon);
                }
            }

            // Run for hidden annotations too, even if a damaged page stream
            // prevents the interpreter from reaching the annotation layer.
            void Geometry(Dict d,string kind)
            {
                if (kind=="Line")
                {
                    const string c = "12.5.6.7";
                    if (!Numbers(Get(d,"L"),4,4,4)) Error("line","A line requires four numeric coordinates.",c);
                    if (Get(d,"LL") is not (null or double) || Get(d,"LLE")!=null && Get(d,"LL")==null ||
                        Get(d,"LLE") is not (null or double and >=0) || Get(d,"LLO") is not (null or double and >=0))
                        Error("leader","Invalid leader length, extension or offset.",c);
                    if (Get(d,"Cap") is not (null or bool) || Get(d,"CP") is not (null or "Top" or "Inline") ||
                        Get(d,"CO") is { } offset && !Numbers(offset,2,2,2))
                        Error("caption","Invalid caption flag, position or offset.",c);
                    return;
                }
                if (kind is not ("Ink" or "Polygon" or "PolyLine")) return;
                string clause=kind=="Ink" ? "12.5.6.13" : "12.5.6.9";
                string legacy=kind=="Ink" ? "InkList" : "Vertices";
                if (Get(d,legacy) is not object?[])
                    Error("coordinates",$"Expected /{legacy} even when the Path entry is present.",clause);
                if (!modern || Get(d,"Path") is not { } path) return;
                if (path is not object?[] {Length:>0} items)
                {
                    Error("path","Expected an array of path segments.",clause);
                    return;
                }
                for (int i=0;i<items.Length;i++)
                {
                    Step();
                    if (file.Resolve(items[i]) is object?[] segment &&
                        (segment.Length==2 || i!=0 && segment.Length==6) && Numbers(segment,2,2,6)) continue;
                    Error("path","Expected a point, or three points after the initial move.",clause);
                    return;
                }
            }
        }
    }
}
