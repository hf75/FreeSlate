namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    sealed partial class MediaChecks
    {
        // EC3 issue 284 extends these two entries to RichMedia annotations.
        void ArtworkMetadata(Dict d,string c)
        {
            if (modern && Dictionary(d,c,"3DU") is { } units)
            {
                const string section="13.6.7.2";
                Strings(units,section,"TU","UU","DU");
                foreach (string prefix in new[]{"T","U","D"})
                    foreach (string suffix in new[]{"Sm","Sn"})
                        Optional(units,section,prefix+suffix,v=>v is >0d && Value(units,prefix+"U") is byte[]);
            }
            if (modern) Dictionary(d,c,"GEO");
        }

        void Artwork(Dict d)
        {
            const string c="13.6.2";
            if (Value(d,"AP") is not Dict { Stream:null } ap || Value(ap,"N") is not Dict n ||
                n.Stream==null && (Value(d,"AS") is not string state || Value(n,state) is not Dict { Stream:not null }))
                Error(d,c,"normal","A 3D annotation requires a usable normal appearance.");
            Flags(d,c,"3DI");
            if (Value(d,"3DB") is { } box)
            {
                bool valid=Vector(box,4);
                if (valid && file.Rectangle(d.Get("Rect")) is [var x,var y,var r,var t] &&
                    file.Rectangle(box) is [var a,var b,var l,var h])
                {
                    double w=Math.Abs(r-x)*.5,v=Math.Abs(t-y)*.5;
                    valid=Math.Max(Math.Abs(a),Math.Abs(l))<=w && Math.Max(Math.Abs(b),Math.Abs(h))<=v;
                }
                Need(d,c,"3DB",valid);
            }
            if (Dictionary(d,c,"3DA") is { } activate)
            {
                Optional(activate,c,"A",v=>v is "XA" or "PO" or "PV");
                Optional(activate,c,"D",v=>v is "XD" or "PC" or "PI");
                Optional(activate,c,"AIS",v=>v is "I" or "L");
                Optional(activate,c,"DIS",v=>v is "U" or "I" or "L");
                Flags(activate,c,"TB","NP");
                if (modern) Presentation(activate,false);
            }
            ArtworkMetadata(d,c);
            if (Value(d,"3DD") is not Dict source) return;
            if (source.Stream==null)
            {
                Type(source,"13.6.3.3","3DRef");
                if (Value(source,"3DD") is not Dict { Stream:not null } shared)
                {
                    Need(source,"13.6.3.3","3DD",false);
                    return;
                }
                source=shared;
            }
            const string stream="13.6.3.1";
            string? subtype=Value(source,"Subtype") as string;
            if (streams.Add(source))
            {
                Type(source,stream,"3D");
                Need(source,stream,"Subtype",subtype!=null);
                if (modern && subtype!=null && ArtworkFormats.Step(subtype))
                    Error(source,"13.6.4.7","stepAnnotation","STEP models require a RichMedia instance.");
                else if (subtype is not (null or "U3D" or "PRC"))
                {
                    var previous=report.ObjectNumber;
                    report.ObjectNumber=source.Number;
                    report.Add(stream,"media.format","Unrecognised 3D stream format. The normal appearance is used.","Limitation");
                    report.ObjectNumber=previous;
                }
                foreach (var view in Objects(source,stream,"VA")) View(view,null,subtype);
                Selector(source,source,"DV",subtype,false);
                Optional(source,stream,"OnInstantiate",v=>v is Dict { Stream:not null });
                if (Dictionary(source,stream,"AN") is { } animation) Animation(animation,false);
                if (Value(source,"Resources")!=null)
                {
                    if (modern) report.Advise("ArtworkResources","The 3D Resources entry is deprecated in PDF 2.0.",
                        source.Number,stream);
                    foreach (var (key,_) in Names(source,"Resources",stream)) Text(key);
                }
                if (modern && Value(source,"ColorSpace") is { } cs)
                    Need(source,stream,"ColorSpace",cs is "DeviceRGB" || cs is object?[] colors && colors.Length==2 &&
                        (file.Resolve(colors[0]) is "CalRGB" && file.Resolve(colors[1]) is Dict {Stream:null} ||
                         file.Resolve(colors[0]) is "ICCBased" && file.Resolve(colors[1]) is Dict {Stream:not null} icc &&
                         Value(icc,"N") is 3d && file.IsInteger(Value(icc,"N"))));
            }
            Selector(d,source,"3DV",subtype,true);
        }

        void Selector(Dict owner,Dict source,string key,string? format,bool annotation)
        {
            const string c="13.6.3.1";
            var value=Value(owner,key);
            if (value is null || annotation && value is "D") return;
            if (value is Dict { Stream:null } view) { View(view,null,format); return; }
            var options=file.Array(source.Get("VA"));
            if (value is "F" or "L" && options.Length>0 ||
                file.IntegerValue(value) && (double)value<options.Length) return;
            if (value is byte[] bytes)
            {
                string requested=Text(bytes);
                foreach (var raw in options)
                {
                    Charge();
                    if (file.Dictionary(raw) is { } item && (Value(item,"IN") ??
                        (modern?Value(item,"XN"):null)) is byte[] id && Text(id)==requested) return;
                }
            }
            Error(owner,annotation?"13.6.2":c,"selector",$"/{key} does not select a 3D view.");
        }

        internal void ActionView(Dict view,Dict target)
        {
            if (Value(target,"Subtype") is "RichMedia" &&
                Dictionary(target,"13.7.2","RichMediaContent",true) is { } content)
            {
                if (!contents.TryGetValue(content,out var scope))
                {
                    scope=new();
                    contents[content]=scope;
                    ReadContent(content,scope);
                }
                View(view,scope,null);
            }
            else
            {
                var data=file.Dictionary(target.Get("3DD"));
                if (data is { Stream:null }) data=file.Dictionary(data.Get("3DD"));
                View(view,null,data==null?null:Value(data,"Subtype") as string);
            }
        }

        void View(Dict d,RichScope? scope,string? format)
        {
            const string c="13.6.4";
            Charge();
            Type(d,c,"3DView");
            Need(d,c,"XN",Value(d,"XN") is byte[]);
            Strings(d,c,"IN","XN");
            object? method=Value(d,"MS");
            Need(d,c,"MS",method is null or "M" || method is "U3D" && format is null or "U3D");
            if (method is "M") Need(d,c,"C2W",Vector(Value(d,"C2W"),12));
            if (method is "U3D")
            {
                var path=Value(d,"U3DPath");
                var names=path as object?[] ?? [path];
                bool ok=names.Length>0;
                foreach (var raw in names)
                {
                    Charge();
                    if (file.Resolve(raw) is byte[] s) Text(s); else ok=false;
                }
                Need(d,c,"U3DPath",ok);
                if (ok && path is object?[])
                    report.Advise("ArtworkPath","Prefer one text string for a U3D view path when possible.",
                        d.Number,"13.6.4.1");
            }
            Optional(d,c,"CO",v=>v is >=0d);
            var projection=Dictionary(d,c,"P");
            if (projection!=null) Projection(projection);
            if (Value(d,"O") is { } overlay)
                Need(d,c,"O",method is "M" or "U3D" && projection!=null && overlay is Dict { Stream:not null } form &&
                    Value(form,"Subtype") is "Form" && Value(form,"Type") is null or "XObject");
            if (Dictionary(d,c,"BG") is { } bg)
            {
                const string section="13.6.4.3";
                Type(bg,section,"3DBG");
                Optional(bg,section,"Subtype",v=>v is "SC");
                Optional(bg,section,"CS",v=>v is "DeviceRGB");
                Optional(bg,section,"C",v=>Vector(v,3,true));
                Flags(bg,section,"EA");
            }
            if (Dictionary(d,c,"RM") is { } mode) RenderMode(mode);
            if (Dictionary(d,c,"LS") is { } light)
            {
                const string l="13.6.4.5";
                Type(light,l,"3DLightingScheme");
                Need(light,l,"Subtype",Value(light,"Subtype") is "Artwork" or "None" or "White" or
                    "Day" or "Night" or "Hard" or "Primary" or "Blue" or "Red" or "Cube" or "CAD" or "Headlamp");
            }
            foreach (var cut in Objects(d,c,"SA"))
            {
                const string s="13.6.4.6";
                Type(cut,s,"3DCrossSection");
                var axes=Items(cut,s,"O",true);
                Need(cut,s,"O",axes.Length==3 && axes.All(k=>file.Resolve(k) is null or double) &&
                    axes.Count(k=>file.Resolve(k)==null)==1);
                Optional(cut,s,"C",v=>Vector(v,3));
                Optional(cut,s,"PO",v=>v is >=0d and <=1d);
                Optional(cut,s,"PC",Rgb);
                Optional(cut,s,"IC",Rgb);
                Flags(cut,s,"IV");
                if (modern) Flags(cut,s,"ST","SC","PV");
            }
            Flags(d,c,"NR");
            Nodes(Items(d,c,"NA"),scope,0,[]);
            if (modern) foreach (var measure in Objects(d,c,"MA")) Measure(measure);
            if (scope==null) return;
            const string rich="13.7.2.3.5";
            Optional(d,rich,"Snapshot",v=>v is Dict { Stream:not null } image &&
                Value(image,"Subtype") is "Image" && Value(image,"Type") is null or "XObject");
            foreach (var param in Objects(d,rich,"Params")) ViewData(param,scope,true);
        }

        void Projection(Dict d)
        {
            const string c="13.6.4.2";
            var mode=Value(d,"Subtype");
            Need(d,c,"Subtype",mode is "P" or "O");
            Optional(d,c,"CS",v=>v is "XNF" or "ANF");
            if (Value(d,"CS") is "XNF")
            {
                object? n=Value(d,"N")??(mode is "O"?0d:null);
                Need(d,c,"N",mode is "P"?n is >0d:n is >=0d);
                Optional(d,c,"F",v=>v is double f && (n is not double a || f>=a));
            }
            if (mode is "P")
            {
                Need(d,c,"FOV",Value(d,"FOV") is >=0d and <=180d);
                Optional(d,c,"PS",v=>v is >0d or "W" or "H" or "Min" or "Max");
            }
            else
            {
                Optional(d,c,"OS",v=>v is >0d);
                Optional(d,c,"OB",v=>v is "W" or "H" or "Min" or "Max" or "Absolute");
            }
        }

        bool Rgb(object? value)
        {
            if (value is not object?[] {Length:4} v || file.Resolve(v[0]) is not "DeviceRGB") return false;
            for (int i=1;i<4;i++) if (file.Resolve(v[i]) is not (>=0d and <=1d)) return false;
            return true;
        }

        void RenderMode(Dict d)
        {
            const string c="13.6.4.4";
            Type(d,c,"3DRenderMode");
            Need(d,c,"Subtype",Value(d,"Subtype") is string t && PdfArtworkMode.Known(t));
            Optional(d,c,"AC",Rgb);
            Optional(d,c,"FC",v=>v is "BG" || Rgb(v));
            Optional(d,c,"O",v=>v is >=0d and <=1d);
            Optional(d,c,"CV",v=>v is >=0d and <=180d);
        }

        void Nodes(object?[] items,RichScope? scope,int depth,HashSet<object?[]> active)
        {
            const string c="13.6.4.7";
            Charge(depth);
            if (!active.Add(items))
            {
                report.Add(c,"media.nodeCycle","Cycle in a 3D node array.");
                return;
            }
            foreach (var raw in items)
            {
                Charge();
                var v=file.Resolve(raw);
                if (v is object?[] nested) { Nodes(nested,scope,depth+1,active); continue; }
                if (v is not Dict { Stream:null } node)
                {
                    report.Add(c,"media.node","Expected a node dictionary or array.");
                    continue;
                }
                Type(node,c,"3DNode");
                Need(node,c,"N",Value(node,"N") is byte[]);
                Strings(node,c,"N");
                Optional(node,c,"O",o=>o is >=0d and <=1d);
                Optional(node,c,"M",m=>Vector(m,12));
                Flags(node,c,"V");
                if (modern)
                {
                    if (Dictionary(node,c,"RM") is { } mode) RenderMode(mode);
                    ViewData(node,scope,false);
                    if (scope!=null && Value(node,"Instance") is Dict target && scope.Step.Contains(target) &&
                        Value(node,"N") is byte[] key && !Guid.TryParse(Text(key),out _))
                        Error(node,c,"stepIdentifier","A STEP node requires a unique AP 242 identifier.");
                }
            }
            active.Remove(items);
        }

        void ViewData(Dict d,RichScope? scope,bool parameter)
        {
            string c=parameter?"13.7.2.3.6":"13.6.4.7";
            object? value=Value(d,"Data");
            if (!parameter && value==null && Value(d,"Instance")==null) return;
            if (parameter || value!=null)
            {
                Need(d,c,"Data",value is byte[] or Dict { Stream:not null });
                if (value is byte[] data) Text(data);
            }
            if (Dictionary(d,c,"Instance",parameter || value!=null,true) is { } id && scope?.Instances.Contains(id)!=true)
                Error(d,c,"instance","The state must identify an instance of this annotation.");
        }

        void Measure(Dict d)
        {
            if (!measurements.Add(d)) return;
            const string common="13.6.7.3.1";
            Type(d,common,"3DMeasure");
            var kind=Value(d,"Subtype");
            string? clause=kind switch
            {
                "LD3"=>"13.6.7.3.2","PD3"=>"13.6.7.3.3","AD3"=>"13.6.7.3.4",
                "RD3"=>"13.6.7.3.5","3DC"=>"13.6.7.3.6",_=>null
            };
            if (clause==null) { Need(d,common,"Subtype",false); return; }
            Strings(d,clause,"TRL","N1","N2","UT");
            void Point(string name) => Need(d,clause,name,Vector(Value(d,name),3));
            Point("A1");
            Point("TP");
            Optional(d,clause,"TS",v=>v is >0d);
            Optional(d,clause,"C",v=>Vector(v,3,true));
            if (kind is "3DC")
                Optional(d,clause,"TB",v=>v is object?[] {Length:2} box && box.All(x=>file.IntegerValue(file.Resolve(x),1)));
            else
            {
                Point("AP");
                Point("A2");
                Point("TY");
                if (kind is "AD3" or "RD3") Point("TX");
                if (kind is "PD3" or "AD3") Point("D1");
                if (kind is "AD3") { Point("D2"); Flags(d,clause,"DR"); }
                else
                {
                    Need(d,clause,"U",Value(d,"U") is byte[]);
                    Strings(d,clause,"U");
                }
                if (kind is "RD3")
                {
                    if (Value(d,"A3")!=null || Value(d,"A4")!=null) { Point("A3"); Point("A4"); }
                    Optional(d,clause,"EL",v=>v is double);
                    Flags(d,clause,"SC","R");
                }
                Need(d,clause,"V",Value(d,"V") is double);
                Optional(d,clause,"P",v=>file.IntegerValue(v));
            }
            if (Dictionary(d,clause,"S",indirect:true) is not { } link) return;
            if (Value(link,"Subtype") is not "Projection" || Value(link,"ExData") is not Dict extra ||
                Value(extra,"Subtype") is not "3DM" || Value(extra,"M3DREF")!=d)
                Error(d,"13.6.7.4","projection","Measurement and projection must reference each other.");
            targets.Add((d,link,report.Page));
        }
    }
}
