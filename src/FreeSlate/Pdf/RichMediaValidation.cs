namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // Validate PDF ownership and object contracts without loading any media,
    // resolving a link, interpreting an application state or playing a sound.
    sealed partial class MediaChecks(PdfFile file,CancellationToken token)
    {
        readonly PdfDiagnostics report=file.diagnostics!;
        readonly bool modern=file.Version=="2.0";
        readonly HashSet<Dict> settings=[];
        readonly Dictionary<Dict,RichScope> contents=[];
        readonly HashSet<Dict> streams=[],trees=[],annotations=[],measurements=[];
        readonly List<(Dict Owner,Dict Target,int? Page)> targets=[];
        int budget=1_000_000;
        long remaining=32_000_000;

        void Charge(int depth=0)
        {
            token.ThrowIfCancellationRequested();
            if (--budget<0 || depth>96) throw new InvalidDataException("Media validation limit.");
        }
        object? Value(Dict d,string k) => file.Resolve(d.Get(k));
        void Error(Dict d,string clause,string code,string detail)
        {
            int? saved=report.ObjectNumber;
            report.ObjectNumber=d.Number??saved;
            report.Add(clause,"media."+code,detail);
            report.ObjectNumber=saved;
        }
        void Need(Dict d,string clause,string key,bool ok)
        {
            if (!ok) Error(d,clause,"parameter",$"Missing or invalid /{key} in a multimedia object.");
        }
        string Text(byte[] s)
        {
            if ((remaining-=s.Length)<0) throw new InvalidDataException("Media text budget.");
            return file.CheckedText(s);
        }
        void Type(Dict d,string clause,string name,bool required=false)
        {
            object? actual=Value(d,"Type");
            Need(d,clause,"Type",!required && actual==null || actual is string label && label==name);
        }
        Dict? Dictionary(Dict parent,string clause,string key,bool required=false,bool indirect=false)
        {
            Charge();
            var value=Value(parent,key);
            if (value==null && !required) return null;
            if (value is not Dict { Stream:null } d)
            {
                Need(parent,clause,key,false);
                return null;
            }
            if (indirect && parent.Get(key) is not Reference)
                Error(parent,clause,"reference",$"/{key} requires an indirect reference.");
            return d;
        }
        object?[] Items(Dict parent,string clause,string key,bool required=false)
        {
            var value=Value(parent,key);
            if (value is object?[] array) return array;
            if (value!=null || required) Need(parent,clause,key,false);
            return [];
        }
        IEnumerable<Dict> Objects(Dict d,string clause,string key,bool indirect=false,bool nonempty=false)
        {
            var items=Items(d,clause,key);
            if (nonempty && items.Length==0)
                Error(d,clause,"empty",$"/{key} requires a nonempty array.");
            foreach (var raw in items)
            {
                Charge();
                if (indirect && raw is not Reference)
                    Error(d,clause,"reference",$"/{key} requires indirect entries.");
                if (file.Resolve(raw) is Dict { Stream:null } item) yield return item;
                else Need(d,clause,key,false);
            }
        }
        void Optional(Dict d,string clause,string key,Func<object,bool> test)
        {
            if (Value(d,key) is { } v) Need(d,clause,key,test(v));
        }
        void Flags(Dict d,string clause,params string[] keys)
        {
            foreach (var k in keys) Optional(d,clause,k,v=>v is bool);
        }
        void Strings(Dict d,string clause,params string[] keys)
        {
            foreach (var k in keys)
                if (Value(d,k) is byte[] data) Text(data);
                else Need(d,clause,k,Value(d,k)==null);
        }
        bool Vector(object? value,int n,bool color=false)
        {
            if (value is not object?[] list || list.Length!=n) return false;
            foreach (var item in list)
            {
                Charge();
                if (file.Resolve(item) is not double a || color && a is <0 or >1) return false;
            }
            return true;
        }

        IEnumerable<(byte[] Key,object? Raw)> Names(Dict d,string k,string clause)
        {
            var root=Dictionary(d,clause,k);
            if (root==null) yield break;
            if (trees.Add(root)) file.CheckLookupTree(root,false,k,token);
            var pending=new Stack<Dict>();
            var seen=new HashSet<Dict>();
            pending.Push(root);
            while (pending.TryPop(out var entry))
            {
                if (!seen.Add(entry)) continue;
                foreach (var kid in Objects(entry,"7.9.6","Kids")) pending.Push(kid);
                var a=file.Array(entry.Get("Names"));
                for (int i=0;i+1<a.Length;i+=2)
                {
                    Charge();
                    if (file.Resolve(a[i]) is byte[] name) yield return (name,a[i+1]);
                }
            }
        }

        // EC3 #163. Settings are per annotation. A complete content graph
        // may be shared, including the configuration and instance objects.
        sealed class RichScope
        {
            internal readonly HashSet<Dict> Configs=[],Instances=[],Views=[],Assets=[],Step=[];
        }

        internal void Page(List<Dict> local,Dict page)
        {
            Dictionary<string,Dict>? named=null;
            foreach (var d in local)
            {
                Charge();
                annotations.Add(d);
                if (Value(d,"Subtype") is "3D" && Value(d,"NM") is byte[] name)
                    (named??=new(StringComparer.Ordinal)).TryAdd(Text(name),d);
            }
            foreach (var d in local)
            {
                Charge();
                report.ObjectNumber=d.Number??page.Number;
                switch (Value(d,"Subtype"))
                {
                    case "RichMedia" when modern: Rich(d); break;
                    case "3D": Artwork(d); break;
                    case "Movie": Movie(d); break;
                    case "Sound" when Value(d,"Sound") is Dict { Stream:not null } s: Sound(s); break;
                }
                if (Value(d,"ExData") is Dict { Stream:null } extra)
                {
                    if (Value(extra,"Subtype") is "Markup3D")
                    {
                        const string c="13.6.6";
                        Type(extra,c,"ExData",true);
                        if (Value(extra,"3DA") is byte[] target)
                            Need(extra,c,"3DA",named?.ContainsKey(Text(target))==true);
                        else if (Dictionary(extra,c,"3DA",true) is { } a)
                        {
                            Need(extra,c,"3DA",Value(a,"Subtype") is "3D");
                            targets.Add((extra,a,report.Page));
                        }
                        if (Dictionary(extra,c,"3DV",true) is { } view) View(view,null,null);
                        Optional(extra,c,"MD5",v=>v is byte[] { Length:16 });
                    }
                    if (modern && Value(extra,"Subtype") is "3DM")
                    {
                        const string c="13.6.7.4";
                        Type(extra,c,"ExData",true);
                        Need(d,c,"Subtype",Value(d,"Subtype") is "Projection");
                        if (Dictionary(extra,c,"M3DREF",true,true) is { } m)
                        {
                            Need(m,c,"S",m.Get("S") is Reference && Value(m,"S")==d);
                            targets.Add((extra,m,report.Page));
                        }
                    }
                }
            }
        }

        internal void Finish()
        {
            foreach (var (owner,target,page) in targets)
            {
                Charge();
                report.Page=page;
                report.ObjectNumber=owner.Number;
                bool measure=Value(owner,"Subtype") is "3DM";
                if (!(measure?measurements:annotations).Contains(target))
                    Error(owner,measure?"13.6.7.4":"13.6.6","target","Unreachable 3D comment target.");
            }
        }

        void Rich(Dict annotation)
        {
            const string c="13.7.2";
            ArtworkMetadata(annotation,"13.7.2.1");
            if (Value(annotation,"AP") is not Dict ap || Value(ap,"N") is not Dict { Stream:not null })
                Error(annotation,c,"normal","A RichMedia annotation requires a normal appearance stream.");
            if (Dictionary(annotation,c,"RichMediaContent",true) is not { } content) return;
            if (!contents.TryGetValue(content,out var scope))
            {
                scope=new();
                contents[content]=scope;
                ReadContent(content,scope);
            }
            if (Dictionary(annotation,c,"RichMediaSettings") is not { } setup) return;
            if (!settings.Add(setup))
                Error(setup,"13.7.2.2.1","sharedSettings","A RichMediaSettings object cannot be shared across annotations.");
            Type(setup,c,"RichMediaSettings");
            if (Dictionary(setup,c,"Deactivation") is { } end)
            {
                Type(end,"13.7.2.2.3","RichMediaDeactivation");
                Optional(end,"13.7.2.2.3","Condition",v=>v is "PC" or "PI" or "XD");
            }
            if (Dictionary(setup,c,"Activation") is not { } begin) return;
            const string a="13.7.2.2.2";
            Type(begin,a,"RichMediaActivation");
            Optional(begin,a,"Condition",v=>v is "PO" or "PV" or "XA");
            if (Dictionary(begin,a,"View",indirect:true) is { } view) Need(begin,a,"View",scope.Views.Contains(view));
            if (Dictionary(begin,a,"Configuration",indirect:true) is { } config)
                Need(begin,a,"Configuration",scope.Configs.Contains(config));
            foreach (var script in Objects(begin,a,"Scripts",true))
            {
                if (!scope.Assets.Contains(script))
                    Error(begin,a,"script","An activation script must belong to the Assets name tree.");
                else CheckAsset(script,script,a,"Script");
            }
            if (Dictionary(begin,a,"Animation") is { } animation) Animation(animation,true);
            if (Dictionary(begin,a,"Presentation") is { } show)
            {
                Type(show,"13.7.2.2.5","RichMediaPresentation");
                Presentation(show,true);
            }
        }

        void ReadContent(Dict d,RichScope scope)
        {
            const string c="13.7.2.3.1", config="13.7.2.3.3", instance="13.7.2.3.4";
            Type(d,c,"RichMediaContent");
            foreach (var (key,raw) in Names(d,"Assets",c))
            {
                const string clause="13.7.2.3.2";
                if (file.Resolve(raw) is not Dict { Stream:null } spec)
                {
                    Need(d,clause,"Assets",false);
                    continue;
                }
                scope.Assets.Add(spec);
                string name=Text(key);
                if (!AssetName(name) || Value(spec,"F") is not byte[] f || Value(spec,"UF") is not byte[] u ||
                    Text(f)!=name || Text(u)!=name)
                    Error(spec,clause,"assetName","Expected matching relative asset key, F and UF names.");
                if (Value(spec,"EF") is not Dict { Stream:null } ef ||
                    Value(ef,"F") is not Dict { Stream:not null } && Value(ef,"UF") is not Dict { Stream:not null })
                    Error(spec,clause,"assetStream","Expected an embedded RichMedia file.");
            }
            var names=new HashSet<string>(StringComparer.Ordinal);
            foreach (var cfg in Objects(d,c,"Configurations",true,true))
            {
                Type(cfg,config,"RichMediaConfiguration");
                scope.Configs.Add(cfg);
                Optional(cfg,config,"Subtype",v=>v is "3D" or "Video" or "Sound");
                if (Value(cfg,"Name") is byte[] raw)
                {
                    if (!names.Add(Text(raw))) Error(cfg,config,"configurationName","Duplicate RichMedia configuration name.");
                }
                else Need(cfg,config,"Name",Value(cfg,"Name")==null);
                foreach (var item in Objects(cfg,config,"Instances",true))
                {
                    if (!scope.Instances.Add(item)) continue;
                    Type(item,instance,"RichMediaInstance");
                    var kind=Value(item,"Subtype");
                    Need(item,instance,"Subtype",kind is "3D" or "Video" or "Sound");
                    // EC3 #58. An instance may reference an asset outside the
                    // name tree. Only scripts require an entry in that tree.
                    if (Dictionary(item,instance,"Asset",true,true) is not { } asset) continue;
                    Type(asset,instance,"Filespec");
                    file.NoteFileSpec(asset,item.Number);
                    if (kind is string subtype) CheckAsset(item,asset,instance,subtype,scope);
                }
            }
            foreach (var view in Objects(d,c,"Views",true))
            {
                if (!scope.Views.Add(view)) continue;
                View(view,scope,null);
            }
        }

        // EC3 #58, #59. Scripts and playable instances have different
        // roles. Check both EF variants, even when UF masks F locally.
        // Never load a script or rely on a filename extension. A generic
        // binary type supplies no independent evidence of the codec.
        void CheckAsset(Dict owner,Dict asset,string clause,string expected,RichScope? scope=null)
        {
            if (Value(asset,"EF") is not Dict files) return;
            foreach (string key in new[]{"UF","F"})
            {
                Charge();
                if (Value(files,key) is not Dict { Stream:not null } stream ||
                    Value(stream,"Subtype") is not string mime) continue;
                if (mime.Length>1024) { Need(stream,clause,"Subtype",false); continue; }
                string label=mime.ToLowerInvariant();
                if (expected=="3D")
                {
                    if (ArtworkFormats.StepMime(label)) scope?.Step.Add(owner);
                    else if (label is "application/prc" or "application/vnd.prc" or "application/vnd.u3d" or
                        "application/step" or "application/stp" or "model/stp" || label.StartsWith("model/step",StringComparison.Ordinal))
                        Error(stream,"13.6.4.7","modelMime","Use the registered U3D, PRC or STEP media type.");
                }
                string? known=label switch
                {
                    "application/prc" or "application/vnd.prc" or "application/vnd.u3d" => "3D",
                    "text/javascript" or "application/javascript" or "text/ecmascript" or
                    "application/ecmascript" or "application/x-javascript" or "text/x-javascript" => "Script",
                    "application/pdf" or "application/zip" => "Other",
                    _ => label.Split('/',2)[0] switch
                    {
                        "audio"=>"Sound", "video"=>"Video", "model"=>"3D", "image"=>"Other", _=>null
                    }
                };
                if (known==null || known==expected) continue;
                if (expected=="Script")
                    Error(owner,clause,"scriptKind","The activation asset has a non-script media type.");
                else
                    Error(owner,clause,"assetKind","Instance subtype and asset media type differ.");
                return;
            }
        }

        static bool AssetName(string name)
        {
            if (name.Length is <1 or >255 || name.EndsWith('.')) return false;
            for (int i=0;i<name.Length;i++)
            {
                char c=name[i];
                if (char.IsAsciiLetterOrDigit(c) || "-._~!$&'()+,;=@/?#".Contains(c)) continue;
                if (c!='%' || i+2>=name.Length || !char.IsAsciiHexDigit(name[++i]) ||
                    !char.IsAsciiHexDigit(name[++i])) return false;
            }
            return Uri.TryCreate(name,UriKind.Relative,out _);
        }

        void Animation(Dict d,bool rich)
        {
            string c=rich?"13.7.2.2.4":"13.6.3.2";
            Type(d,c,rich?"RichMediaAnimation":"3DAnimationStyle");
            Optional(d,c,"Subtype",v=>v is "None" or "Linear" or "Oscillating");
            Optional(d,c,rich?"PlayCount":"PC",file.IsInteger);
            Optional(d,c,rich?"Speed":"TM",v=>v is >0d);
        }

        void Presentation(Dict d,bool rich)
        {
            string c=rich?"13.7.2.2.5":"13.6.2";
            Optional(d,c,"Style",v=>v is "Embedded" or "Windowed");
            Flags(d,c,"Transparent");
            if (rich) Flags(d,c,"NavigationPane","Toolbar","PassContextClick");
            if (Dictionary(d,c,"Window") is not { } w) return;
            c="13.7.2.2.6";
            Type(w,c,"RichMediaWindow");
            foreach (string key in new[]{"Width","Height"})
            {
                if (Dictionary(w,c,key) is not { } size) continue;
                foreach (string field in new[]{"Default","Min","Max"})
                    Optional(size,c,field,v=>v is >0d);
                double smallest=file.Num(size.Get("Min"),72),largest=file.Num(size.Get("Max"),key=="Width"?576:432);
                double requested=file.Num(size.Get("Default"),key=="Width"?288:216);
                Need(w,c,key,requested>=smallest && requested<=largest);
            }
            if (Dictionary(w,c,"Position") is not { } pos) return;
            Type(pos,c,"RichMediaPosition");
            foreach (string field in new[]{"HAlign","VAlign"})
                Optional(pos,c,field,v=>v is "Near" or "Far" or "Center");
            foreach (string field in new[]{"HOffset","VOffset"}) Optional(pos,c,field,v=>v is double);
        }
    }
}
