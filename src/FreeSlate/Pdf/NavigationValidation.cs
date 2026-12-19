using System.Text;

namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    internal bool ValidEmbeddedStep(object? relation,object? name,object? page,object? annot) =>
        relation switch
        {
            "P" => name==null && page==null && annot==null,
            "C" when name!=null => name is byte[] && page==null && annot==null,
            "C" => (IntegerValue(page) || page is byte[]) && (IntegerValue(annot) || annot is byte[]),
            _ => false
        };

    // ISO 32000, 12.3 and 12.6. Walk only navigation entries in known roles.
    // Action payloads stay inert. Diagnostics never copy private names, URLs or scripts.
    internal void CheckNavigation(PdfDocument doc,CancellationToken token)
    {
        var report = diagnostics!;
        var saved = (report.Page, report.ObjectNumber);
        try { new NavigationChecks(this, doc, report, token).Check(); }
        finally { (report.Page, report.ObjectNumber) = saved; }
    }

    sealed partial class NavigationChecks(PdfFile file, PdfDocument doc, PdfDiagnostics report, CancellationToken token)
    {
        readonly HashSet<Dict> pages = [], actions = [];
        readonly HashSet<(Dict Entry, bool Clip)> media = [];
        readonly HashSet<string> byteKeys = new(StringComparer.Ordinal);
        Dict? legacy;
        int budget = 2_000_000;
        long keyBudget = Limit;

        void Charge(int depth = 0)
        {
            token.ThrowIfCancellationRequested();
            if (depth > 96 || --budget < 0) throw new InvalidDataException("PDF navigation depth or work limit.");
        }

        string Key(byte[] bytes)
        {
            if ((keyBudget -= bytes.Length) < 0) throw new InvalidDataException("PDF destination key budget.");
            return Encoding.Latin1.GetString(bytes);
        }

        object? Value(Dict d, string key) => file.Resolve(d.Get(key));
        void Error(string clause, string code, string message) => report.Add(clause, code, message);

        readonly MediaChecks multimedia = new(file, token);

        public void Check()
        {
            Dict c = file.Catalog;
            var ordered = new List<Dict>();
            foreach (var (leaf, _) in file.validatedPages)
            {
                Charge(0);
                pages.Add(leaf);
                ordered.Add(leaf);
            }
            report.ObjectNumber = c.Number;
            IndexOwners(ordered);
            foreach (var item in multimedia.NamedRenditions()) MediaObject(item);
            Preferences(c);
            Articles(c,ordered);
            report.ObjectNumber = c.Number;
            if (Value(c, "Dests") is { } dests)
            {
                if (dests is not Dict { Stream: null } map)
                    Error("12.3.2", "DestinationMap", "Catalog Dests must be a dictionary.");
                else
                {
                    legacy = map;
                    report.ObjectNumber = map.Number ?? c.Number;
                    if (file.Version != "2.0" && c.Get("Dests") is not Reference)
                        Error("7.7.2", "DestinationMap", "Catalog Dests must be an indirect reference before PDF 2.0.");
                    foreach (var value in map.Values) Definition(value);
                    report.ObjectNumber = c.Number;
                }
            }
            if (file.Dictionary(c.Get("Names")) is { } names)
            {
                NameTree(names.Get("Dests"), false);
                NameTree(names.Get("JavaScript"), true);
            }
            if (Value(c, "URI") is { } uri && (uri is not Dict { Stream: null } basis ||
                Value(basis, "Base") is { } prefix && !Ascii(prefix)))
                Error(UriClause, "UriDictionary", "Expected a URI dictionary with an optional ASCII Base string.");
            if (Value(c, "OpenAction") is { } open)
            {
                if (open is object?[] items) Explicit(items);
                else Action(open);
            }
            Additional(c,Owner.Catalog);
            Outlines(c);
            for (int i = 0; i < ordered.Count; i++)
            {
                Charge();
                var page = ordered[i];
                report.Page = i + 1;
                report.ObjectNumber = page.Number;
                Additional(page,Owner.Page);
                if (Value(page,"Trans") is { } presentation) CheckTransition(presentation);
                if (Value(page,"PresSteps") is { } primary) PresentationNodes(primary);
                if (Value(page,"Dur") is not (null or >= 0.0))
                    Error("12.4.4.1","PageDuration","Page Dur must be a non-negative number of seconds.");
                foreach (var raw in file.Array(page.Get("Annots")))
                {
                    Charge();
                    if (file.Dictionary(raw) is not { } annot) continue;
                    report.ObjectNumber = annot.Number ?? page.Number;
                    var subtype = file.Name(annot.Get("Subtype"));
                    if (subtype == "Link")
                    {
                        if (Value(annot,"Dest") is { } target) Destination(target);
                        if (Value(annot,"PA") is { } previous)
                        {
                            if (file.Dictionary(previous) is not { } prior || Value(prior, "S") is not "URI")
                                Error("12.5.6.5", "LinkPreviousAction", "Link PA must be a URI action.");
                            else Action(prior);
                        }
                    }
                    if (subtype is "Link" or "Widget" or "Screen" && Value(annot,"A") is { } a) Action(a);
                    if (subtype != "Widget" || !fieldOwners.ContainsKey(annot))
                        Additional(annot,subtype=="Widget" ? Owner.Widget : Owner.Annotation);
                }
            }
            report.Page = null;
            report.ObjectNumber = c.Number;
            foreach (var (field,info) in fieldOwners)
            {
                Charge();
                report.ObjectNumber = field.Number;
                Additional(field,info.Role,info.Kind);
            }
        }

        // Tree ordering, uniqueness and limits are checked by CheckLookupTrees.
        void NameTree(object? raw, bool scripts)
        {
            var saved = report.ObjectNumber;
            foreach (var step in file.LookupNodes(raw,token:token))
            {
                Charge();
                report.ObjectNumber = step.Owner ?? saved;
                var tree = step.Node;
                object?[] pairs = file.Array(tree.Get("Names"));
                for (int i = 0; i + 1 < pairs.Length; i += 2)
                {
                    Charge();
                    if (scripts)
                    {
                        if (file.Dictionary(pairs[i+1]) is not { } script || Value(script, "S") is not "JavaScript")
                            Error("7.7.4", "ScriptNameTree", "Expected a JavaScript action in the JavaScript name tree.");
                        else Action(script);
                    }
                    else
                    {
                        if (file.Resolve(pairs[i]) is byte[] key) byteKeys.Add(Key(key));
                        Definition(pairs[i+1]);
                    }
                }
            }
            report.ObjectNumber = saved;
        }

        void Definition(object? raw)
        {
            Charge();
            var value = file.Resolve(raw);
            var saved = report.ObjectNumber;
            if (value is Dict { Stream: null } d)
            {
                report.ObjectNumber = d.Number ?? saved;
                value = Value(d, "D");
                Structure(d, false);
            }
            if (value is object?[] items) Explicit(items);
            else Error("12.3.2", "DestinationDefinition", "A named destination must define an array directly or through D.");
            report.ObjectNumber = saved;
        }

        void Destination(object? raw, bool remote = false)
        {
            switch (file.Resolve(raw))
            {
                case object?[] items: Explicit(items, remote); break;
                case string name when remote || legacy?.Get(name) != null: break;
                case byte[] key when remote || byteKeys.Contains(Key(key)): break;
                case string or byte[]:
                    Error("12.3.2", "MissingDestination", "Local destination is undefined in the corresponding name or byte-string map.");
                    break;
                default:
                    Error("12.3.2", "DestinationType", "Expected a destination array, name or byte string.");
                    break;
            }
        }

        void Structure(Dict owner, bool remote)
        {
            if (file.Version != "2.0" || Value(owner, "SD") is not { } value) return;
            if (value is object?[] items) Explicit(items, remote, true);
            else Error("12.3.2.3", "StructureDestination", "SD must be an explicit structure destination array.");
        }

        void Explicit(object?[] items, bool remote = false, bool structure = false)
        {
            var target = items.Length == 0 ? null : file.Resolve(items[0]);
            bool element = file.Version == "2.0" && target is Dict { Stream: null } d && items[0] is Reference &&
                (Value(d, "Type") is "StructElem" || Value(d, "Type") == null && Value(d, "S") is string && d.Get("P") is Reference);
            if (element && !remote && !doc.ContainsStructureElement(items[0]))
                Error("12.3.2.3","StructureAssociation","The structure target is outside the document's structure tree.");
            if (structure)
            {
                if (remote ? target is not byte[] : !element)
                    Error("12.3.2.3", "StructureDestination", "Expected a local structure element or a remote structure identifier.");
            }
            else if (remote ? !file.IntegerValue(target) : !element &&
                (items.Length == 0 || items[0] is not Reference || target is not Dict page || !pages.Contains(page)))
                Error("12.3.2.2", "DestinationPage", remote ? "Expected a non-negative remote page index." :
                    "Expected an indirect reference to a page in the page tree.");
            string mode = items.Length >= 2 ? file.Name(items[1]) : "";
            int length = PdfDocument.DestinationLength(mode);
            if (length == 0 || items.Length != length)
            {
                Error("12.3.2.2", "DestinationSyntax", "Invalid destination mode or parameter count.");
                return;
            }
            for (int i = 2; i < length; i++)
            {
                var value = file.Resolve(items[i]);
                if (value is not double && (value != null || mode == "FitR") || mode == "XYZ" && i == 4 && value is < 0.0)
                    Error("12.3.2.2", "DestinationParameter", "Invalid coordinate or magnification in destination.");
                else if (file.Version != "2.0" && mode == "XYZ" && i == 4 && value is (> 0.0 and < 0.08) or > 64.0)
                    report.Advise("ViewZoom", "A destination requests magnification outside 8 to 6,400 percent.");
            }
        }

        void Outlines(Dict catalog)
        {
            if (Value(catalog, "Outlines") is not { } source) return;
            if (source is not Dict { Stream: null } root)
            {
                Error("12.3.3", "OutlineRoot", "Outlines must be a dictionary.");
                return;
            }
            report.ObjectNumber = root.Number ?? catalog.Number;
            if ((file.Version != "2.0" && catalog.Get("Outlines") is not Reference) ||
                Value(root, "Type") is not (null or "Outlines"))
                Error("12.3.3", "OutlineRoot", "Incorrect outline dictionary type or reference.");
            void Issue(Dict node,string code,string reason)
            {
                report.ObjectNumber = node.Number ?? catalog.Number;
                Error("12.3.3",code,reason);
            }
            var entries = file.OutlineNodes(root,token,error:Issue);
            bool anyOpen = entries.Any(e => e != entries[0] && e.Open && e.First != 0);
            bool PointsTo(Dict node,string key,int index) => index == 0 ? Value(node,key) == null :
                node.Get(key) is Reference reference && file.Dictionary(reference) == entries[index].Source;
            for (int i = 0; i < entries.Count; i++)
            {
                Charge();
                var node = entries[i];
                var item = node.Source;
                report.ObjectNumber = item.Number ?? catalog.Number;
                if (!PointsTo(item,"First",node.First) || !PointsTo(item,"Last",node.Last))
                    Issue(item,"OutlineEndpoints","First and Last must refer to the first and final children.");
                if (Value(item,"Count") is { } count)
                {
                    if (!file.IsInteger(count) || i == 0 && (!anyOpen || count is < 0.0) ||
                        Math.Abs((double)count) != node.Descendants)
                        Issue(item,"OutlineCount","Unexpected Count or incorrect number of visible descendants.");
                }
                else if (i == 0 ? anyOpen : node.First != 0)
                    Issue(item,"OutlineCount","A count of visible descendants is required.");
                if (i == 0) continue;
                if (item.Get("Parent") is not Reference || file.Dictionary(item.Get("Parent")) != entries[node.Parent].Source)
                    Issue(item,"OutlineParent","Incorrect Parent reference.");
                if (!PointsTo(item,"Prev",node.Previous) || !PointsTo(item,"Next",node.Next))
                    Issue(item,"OutlineSibling","Prev or Next does not match the sibling order.");
                if (Value(item, "Title") is not byte[] title)
                    Error("12.3.3", "OutlineTitle", "Outline item requires a text string Title.");
                else file.CheckedText(title);
                if (Value(item, "C") is { } color && (color is not object?[] { Length: 3 } rgb ||
                    rgb.Any(x => file.Resolve(x) is not double v || v < 0 || v > 1)))
                    Error("12.3.3", "OutlineColor", "Expected three RGB components in the unit interval.");
                if (Value(item, "F") is { } flags && (!file.IntegerValue(flags) || (double)flags > 3))
                    Error("12.3.3", "OutlineFlags", "Only the italic and bold style flags are defined.");
                if (Value(item,"SE") != null && !doc.ContainsStructureElement(item.Get("SE")))
                    Issue(item,"OutlineStructure","SE must be an indirect reference to a structure element.");
                var action = Value(item,"A");
                if (Value(item,"Dest") is { } dest)
                {
                    if (action != null) Issue(item,"OutlineTargets","Dest and A are mutually exclusive.");
                    Destination(dest);
                }
                if (action != null) Action(action);
            }
            report.ObjectNumber = catalog.Number;
        }

        void Additional(Dict owner,Owner role,string? fieldType = null)
        {
            if (Value(owner, "AA") is not { } raw) return;
            if (raw is not Dict { Stream: null } aa)
            {
                Error("12.6.3", "AdditionalActions", "AA must be a dictionary.");
                return;
            }
            if (!checkedTriggers.Add((aa,role,fieldType))) return;
            var saved = report.ObjectNumber;
            report.ObjectNumber = aa.Number ?? saved;
            foreach (var (key, value) in aa)
            {
                Charge();
                if (file.Resolve(value)==null) continue;
                bool script = false;
                bool allowed = key switch
                {
                    "WC" or "WS" or "DS" or "WP" or "DP" => script = role == Owner.Catalog,
                    "C" when role == Owner.Page => true,
                    "O" => role == Owner.Page,
                    "Fo" or "Bl" => role is Owner.Widget or Owner.Merged,
                    "E" or "X" or "D" or "U" or "PO" or "PC" or "PV" or "PI" =>
                        role is Owner.Annotation or Owner.Widget or Owner.Merged,
                    "K" or "F" or "V" or "C" => script = (role is Owner.Field or Owner.Merged) &&
                        fieldType != "Btn" && (key != "K" || fieldType is "Tx" or "Ch"),
                    _ => false
                };
                if (!allowed)
                {
                    if (key is "WC" or "WS" or "DS" or "WP" or "DP" or "O" or "C" or "E" or "X" or "D" or
                        "U" or "Fo" or "Bl" or "PO" or "PC" or "PV" or "PI" or "K" or "F" or "V")
                        Error("12.6.3","ActionTrigger","This trigger is not defined for its owner.");
                    continue;
                }
                if (script && file.Dictionary(value) is { } d && Value(d,"S") is not "JavaScript")
                    Error("12.6.3","ActionScript","A document or field trigger requires a JavaScript action.");
                Action(value);
            }
            report.ObjectNumber = saved;
        }

        void Action(object? source)
        {
            var owners=new Stack<int?>();
            ActionWalk.Run(file,source,(d,_)=>
            {
                owners.Push(report.ObjectNumber);
                report.ObjectNumber=d.Number ?? report.ObjectNumber;
                if (!actions.Add(d)) return false;
                if (Value(d, "Type") is not (null or "Action"))
                    Error("12.6.2", "ActionType", "Expected Type Action.");
                if (Value(d, "S") is string kind) Payload(d, kind);
                else Error("12.6.2", "ActionSubtype", "Action S must be a name.");
                return true;
            },()=>Charge(),leave:()=>report.ObjectNumber=owners.Pop(),
            cycle:d=>
            {
                var before=report.ObjectNumber;
                report.ObjectNumber=d.Number ?? before;
                report.Add("12.6.2","ActionCycle","Circular Next chain. Traversal stopped at the repeated action.","Limitation");
                report.ObjectNumber=before;
            },invalid:()=>Error("12.6.2","ActionDictionary","Expected an action dictionary."));
        }

        string UriClause => file.Version == "2.0" ? "12.6.4.8" : "12.6.4.7";

        bool Ascii(object? value)
        {
            if (value is not byte[] s) return false;
            if ((keyBudget -= s.Length) < 0) throw new InvalidDataException("PDF URI check budget.");
            return s.AsSpan().IndexOfAnyInRange((byte)128, (byte)255) < 0;
        }

        void Payload(Dict d, string kind)
        {
            object? Get(string key) => Value(d, key);
            void Expect(string key, bool ok)
            {
                if (!ok) Error(ActionClause(kind),
                    "ActionParameter", $"Missing or invalid /{key} in /{kind} action.");
            }
            void Flag(string key) => Expect(key, Get(key) is null or bool);
            void FileSpec(bool required)
            {
                var target = Get("F");
                Expect("F", !required && target == null || target is byte[] or Dict { Stream: null });
                if (target is Dict { Stream: null } spec) file.NoteFileSpec(spec, report.ObjectNumber);
            }
            bool IsRef(string key) => d.Get(key) is Reference && Get(key) is Dict { Stream: null };
            bool Script()
            {
                if (Get("JS") is byte[] bytes) { file.CheckedText(bytes); return true; }
                return Get("JS") is Dict { Stream:not null };
            }
            switch (kind)
            {
                case "GoTo" or "GoToR" or "GoToE":
                    bool remote = kind != "GoTo";
                    Destination(d.Get("D"), remote);
                    if (kind != "GoToE") Structure(d, remote);
                    if (remote)
                    {
                        FileSpec(kind == "GoToR");
                        Flag("NewWindow");
                        if (kind == "GoToE" && (Get("F") == null || Get("T") != null)) Embedded(Get("T"));
                    }
                    break;
                case "Named": Expect("N", Get("N") is string); break;
                case "URI":
                    var uri = Get("URI");
                    if (uri is byte[] data && (keyBudget -= data.Length) < 0) throw new InvalidDataException("PDF URI check budget.");
                    if (file.UriString(uri) == null)
                        Error(UriClause, "ActionParameter", "The action URI requires ASCII in PDF 1.7 and UTF-8 in PDF 2.0.");
                    Flag("IsMap");
                    break;
                case "JavaScript": Expect("JS", Script()); break;
                case "Launch":
                    FileSpec(Get("Win") == null && Get("Mac") == null && Get("Unix") == null);
                    if (Get("Win") is { } win)
                        Expect("Win", win is Dict { Stream: null } platform && Value(platform, "F") is byte[] &&
                            Value(platform,"D") is null or byte[] && Value(platform,"P") is null or byte[] &&
                            (Value(platform,"O") == null || Value(platform,"O") is byte[] operation &&
                                (operation.AsSpan().SequenceEqual("open"u8) || operation.AsSpan().SequenceEqual("print"u8))));
                    Flag("NewWindow");
                    break;
                case "SetOCGState":
                    Flag("PreserveRB");
                    if (Get("State") is object?[] state)
                    {
                        bool lastOp = false, haveOp = false;
                        foreach (var raw in state)
                        {
                            Charge();
                            var item = file.Resolve(raw);
                            if (item is "ON" or "OFF" or "Toggle")
                            {
                                if (lastOp) Error("12.6.4.12", "LayerAction", "Expected a group after the operation.");
                                lastOp = haveOp = true;
                            }
                            else
                            {
                                if (raw is not Reference || item is not Dict { Stream: null } group ||
                                    Value(group, "Type") is not "OCG" || !haveOp)
                                    Error("12.6.4.12", "LayerAction", "State needs an operation followed by indirect OCG references.");
                                lastOp = false;
                            }
                        }
                        if (lastOp) Error("12.6.4.12", "LayerAction", "The final operation has no group.");
                    }
                    else Expect("State", false);
                    break;
                case "Hide":
                    Flag("H");
                    if (Get("T") is object?[] targets)
                        foreach (var raw in targets) { Charge(); Expect("T", Target(raw,true)); }
                    else Expect("T", Target(d.Get("T"),true));
                    break;
                case "Thread":
                    FileSpec(false);
                    Expect("D", file.IntegerValue(Get("D")) || Get("D") is byte[] || IsRef("D") && Get("F") == null);
                    Expect("B", Get("B") == null || file.IntegerValue(Get("B")) || IsRef("B") && Get("F") == null);
                    if (Get("F") == null) ThreadTarget(d);
                    break;
                case "Trans":
                    if (Get("Trans") is Dict { Stream:null } trans) CheckTransition(trans);
                    else Expect("Trans",false);
                    break;
                case "GoToDp": Expect("Dp", doc.IsPartTarget(d.Get("Dp"))); break;
                case "ImportData": FileSpec(true); break;
                case "SubmitForm" or "ResetForm":
                    if (kind == "SubmitForm")
                    {
                        FileSpec(true);
                        Expect("F",Get("F") is Dict url && Value(url,"FS") is "URL");
                        Expect("CharSet", Get("CharSet") is null or byte[]);
                    }
                    Expect("Flags", Get("Flags") == null || file.IntegerValue(Get("Flags")) &&
                        FormFlags((int)file.Num(d.Get("Flags")),kind == "SubmitForm"));
                    if (Get("Fields") is object?[] items)
                        foreach (var raw in items) { Charge(); Expect("Fields", Target(raw,false)); }
                    else Expect("Fields", Get("Fields") == null);
                    break;
                case "Sound":
                    if (Get("Sound") is not Dict { Stream: not null } audio) Expect("Sound", false);
                    else if (!file.ValidSoundParameters(audio))
                        Error("13.3", "SoundParameters", "Invalid sound type, sampling rate, channels, bit depth or encoding.");
                    if (Get("Sound") is Dict { Stream:not null } sourceSound) multimedia.Sound(sourceSound);
                    Expect("Volume", Get("Volume") is null or (>= -1.0 and <= 1.0));
                    Flag("Synchronous"); Flag("Repeat"); Flag("Mix");
                    break;
                case "Movie":
                    Expect("Annotation", Get("T") == null ?
                        IsRef("Annotation") && Get("Annotation") is Dict movie && Value(movie,"Subtype") is "Movie" && annotations.Contains(movie)
                        : Get("Annotation") == null && Get("T") is byte[] movieTitle && movies.Contains(file.CheckedText(movieTitle)));
                    Expect("Operation", Get("Operation") is null or "Play" or "Stop" or "Pause" or "Resume");
                    break;
                case "Rendition":
                    if (Get("JS") != null) Expect("JS", Script());
                    if (Get("OP") is { } op)
                    {
                        Expect("OP", file.IsInteger(op) && (op is >= 0.0 and <= 4.0 || Get("JS") != null));
                        if (op is 0.0 or 4.0) Expect("R", Get("R") != null);
                    }
                    else Expect("JS", Script());
                    if (Get("AN") != null || Get("OP") is >= 0.0 and <= 4.0)
                    {
                        Expect("AN", IsRef("AN") && Get("AN") is Dict screen && Value(screen, "Subtype") is "Screen");
                        if (Get("AN") is Dict target && Value(target,"Subtype") is "Screen" &&
                            (target.Get("P") is not Reference || Value(target,"P") is not Dict ownerPage ||
                             !screenOwners.Contains((target,ownerPage))))
                            file.ContentViolation("12.5.6.18","annotation.screenPage",
                                "A rendition target must be listed on its referenced page.",target.Number);
                    }
                    if (Get("R") is { } rendition) MediaObject(rendition);
                    break;
                case "GoTo3DView":
                    bool target3D = Get("TA") is Dict { Stream:null } artwork && annotations.Contains(artwork) &&
                        (Value(artwork,"Subtype") is "3D" || file.Version == "2.0" && Value(artwork,"Subtype") is "RichMedia");
                    Expect("TA",target3D);
                    Expect("V",target3D && View3D((Dict)Get("TA")!,Get("V")));
                    if (target3D && Get("V") is Dict { Stream:null } definition)
                        multimedia.ActionView(definition,(Dict)Get("TA")!);
                    break;
                case "RichMediaExecute":
                    bool rich = IsRef("TA") && Get("TA") is Dict annotation && Value(annotation,"Subtype") is "RichMedia" && annotations.Contains(annotation);
                    Expect("TA",rich);
                    Expect("TI",Get("TI") == null || rich && IsRef("TI") && HasInstance((Dict)Get("TA")!,(Dict)Get("TI")!));
                    Expect("CMD", Get("CMD") is Dict { Stream:null } command && RichCommand(command));
                    break;
                default:
                    report.Add("12.6.4", "UnknownAction", "Action type has no implemented parameter checks.", "Limitation");
                    break;
            }
        }

        // 13.2.3-4. Visit the selector and section graph without executing
        // actions, loading media bytes or dereferencing external locations.
        void MediaObject(object? raw)
        {
            int? saved = report.ObjectNumber;
            var path = new HashSet<(Dict Entry, bool Clip)>();
            var pending = new Stack<(Dict? Owner, bool Clip, object?[] Items, int Next, int? Number)>();
            pending.Push((null,false,[raw],0,saved));
            try
            {
                while (pending.TryPop(out var frame))
                {
                    Charge();
                    report.ObjectNumber = frame.Number;
                    if (frame.Next == frame.Items.Length)
                    {
                        if (frame.Owner != null) path.Remove((frame.Owner,frame.Clip));
                        continue;
                    }
                    pending.Push((frame.Owner,frame.Clip,frame.Items,frame.Next+1,frame.Number));
                    bool clip = frame.Owner != null && (frame.Clip || Value(frame.Owner,"S") is "MR");
                    string section = clip ? "13.2.4" : "13.2.3";
                    if (file.Resolve(frame.Items[frame.Next]) is not Dict { Stream:null } d)
                    {
                        Error(section,"MediaDictionary","Expected a rendition or media clip dictionary.");
                        continue;
                    }
                    if (path.Contains((d,clip)))
                    {
                        report.Add(section,"MediaCycle","Circular media reference. Traversal stopped.","Limitation");
                        continue;
                    }
                    if (!media.Add((d,clip))) continue;
                    report.ObjectNumber = d.Number ?? frame.Number;
                    object? Get(string name) => Value(d,name);
                    void Require(bool valid, string name, string part = ".1")
                    {
                        if (!valid) Error(section + part,"MediaParameter",$"Missing or invalid /{name} in media dictionary.");
                    }
                    void Descend(object?[] children)
                    {
                        path.Add((d,clip));
                        pending.Push((d,clip,children,0,report.ObjectNumber));
                    }
                    Require(Get("Type") == null || Get("Type") as string == (clip ? "MediaClip" : "Rendition"), "Type");
                    multimedia.Rendition(d,clip);
                    if (Get("N") is byte[] title) file.CheckedText(title);
                    else Require(Get("N") == null,"N");
                    foreach (string key in new[] { "MH", "BE" })
                        Require(Get(key) is null or Dict { Stream:null },key);
                    switch (clip,Get("S"))
                    {
                        case (false,"SR"):
                            if (Get("R") is object?[] choices) Descend(choices);
                            else Require(false,"R",".3");
                            break;
                        case (false,"MR"):
                            if (Get("C") is { } entry) Descend([entry]);
                            Require(Get("P") is Dict { Stream:null } || Get("P") == null && Get("C") != null,"P",".2");
                            Require(Get("SP") is null or Dict { Stream:null },"SP",".2");
                            break;
                        case (true,"MCS"):
                            Descend([Get("D")]);
                            break;
                        case (true,"MCD"):
                            var data = Get("D");
                            bool form = data is Dict { Stream:not null } x && Value(x,"Subtype") is "Form";
                            if (data is Dict { Stream:null } spec) file.NoteFileSpec(spec,report.ObjectNumber);
                            else Require(form,"D",".2");
                            Require(Get("CT") == null || !form && Ascii(Get("CT")),"CT",".2");
                            Require(Get("P") is null or Dict { Stream:null },"P",".2");
                            break;
                        default:
                            Require(false,"S");
                            break;
                    }
                }
            }
            finally { report.ObjectNumber = saved; }
        }

        void Embedded(object? source)
        {
            var path = new HashSet<Dict>();
            for (;;)
            {
                Charge();
                if (file.Dictionary(source) is not { Stream: null } d || !path.Add(d))
                {
                    Error("12.6.4.4", "EmbeddedTarget", "Invalid or circular embedded target dictionary.");
                    return;
                }
                var name = Value(d, "N");
                var page = Value(d, "P");
                var annot = Value(d, "A");
                bool valid=file.ValidEmbeddedStep(Value(d,"R"),name,page,annot);
                if (annot is byte[] text) file.CheckedText(text);
                if (!valid) Error("12.6.4.4", "EmbeddedTarget", "Inconsistent R, N, P or A entries in target dictionary.");
                if ((source = Value(d,"T")) == null) return;
            }
        }
    }
}
