using System.Globalization;
using FreeSlate.Pdf;
using FreeSlate.Rendering;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    /// <summary>Inspect an annotation without opening the model or any embedded script.
    /// For RichMedia the optional indexes select a configuration and a 3D instance.</summary>
    public PdfArtwork Artwork(int index, int? configuration = null, int? instance = null) =>
        new ArtworkReader(this,index).Read(configuration,instance);

    sealed class ArtworkReader(PdfDocument doc,int index,Dict? selected=null)
    {
        Dict? selectedInstance=selected;
        readonly PdfFile file = doc.file;
        readonly bool modern = doc.file.Version == "2.0";
        int work = 250000;
        long remaining = 16L*1024*1024;
        void Count()
        {
            if (--work < 0) throw new InvalidDataException("3D dictionary entry limit.");
        }
        string Text(object? o)
        {
            string s = file.Text(o);
            if ((remaining -= s.Length) < 0) throw new InvalidDataException("3D text limit.");
            return s;
        }

        string? Label(Dict? d,string key) => file.Resolve(d?.Get(key)) is byte[] data ? Text(data) : null;
        double? Num(Dict? d,string key) => file.Resolve(d?.Get(key)) is double v && double.IsFinite(v) ? v : null;
        string Name(Dict? d,string key,string def = "") => file.Name(d?.Get(key),def);
        bool? Flag(Dict? d,string key) => file.Resolve(d?.Get(key)) as bool?;
        double Value(object? o) => file.Resolve(o) is double d && double.IsFinite(d)
            ? d : throw new InvalidDataException("3D vector component.");
        PdfPoint3 Point(object?[] a,int i=0) => new(Value(a[i]),Value(a[i+1]),Value(a[i+2]));
        PdfPoint3 Point(Dict? d,string key,PdfPoint3 fallback=default) =>
            file.Array(d?.Get(key)) is {Length:3} a ? Point(a) : fallback;
        PdfPoint3? Color(Dict d,string key) => file.Array(d.Get(key)) is {Length:4} a &&
            file.Name(a[0]) == "DeviceRGB" ? Point(a,1).Rgb : null;
        PdfMatrix3? Matrix(Dict d,string key) => file.Array(d.Get(key)) is {Length:12} a
            ? new(Point(a),Point(a,3),Point(a,6),Point(a,9)) : null;
        PdfArtworkBox Bounds(object? raw,PdfArtworkBox fallback)
        {
            if (file.Array(raw) is not {Length:4} a) return fallback;
            double x = Value(a[0]), y = Value(a[1]), r = Value(a[2]), t = Value(a[3]);
            return new(Math.Min(x,r),Math.Min(y,t),Math.Max(x,r),Math.Max(y,t));
        }

        PdfArtworkUnits Units(Dict? units)
        {
            // 13.6.7.2. An override replaces the specified components.
            // Display scaling composes with the result, once only.
            string label = "Model Units";
            double m = 1, n = 1;
            foreach (var tag in new[]{"T","U","D"})
            {
                if (Label(units,tag+"U") is not { } l) continue;
                label = l;
                if (Num(units,tag+"Sm") is double a) m = tag=="D" ? a*m : a;
                if (Num(units,tag+"Sn") is double b) n = tag=="D" ? b*n : b;
            }
            if (!double.IsFinite(m/n) || !(m>0 && n>0)) throw new InvalidDataException("3D unit scale.");
            return new(m,n,label);
        }

        PdfArtworkMeasurement Measure(Dict d)
        {
            string kind = Name(d,"Subtype");
            var suffix = Label(d,"UT") ?? "";
            bool degrees = Flag(d,"DR") ?? true;
            var units = kind == "AD3" ? degrees ? "°" : "rad" : Label(d,"U") ?? "";
            var amount = Num(d,"V");
            int precision = (int)Math.Clamp(Num(d,"P") ?? 3,0,99);
            string label = kind=="3DC" || amount==null ? suffix :
                amount.Value.ToString($"F{precision}",CultureInfo.InvariantCulture)+
                (units is "" or "°" ? "" : " ")+units+suffix;
            var geometry = new Dictionary<string,PdfPoint3>();
            foreach (var key in new[]{"AP","A2","A3","A4","D1","D2","TX","TY"})
                if (file.Array(d.Get(key)) is {Length:3} a) geometry[key] = Point(a);
            var comment = file.Dictionary(d.Get("S"));
            var data = file.Dictionary(comment?.Get("ExData"));
            if (Name(comment,"Subtype")!="Projection" || Name(data,"Subtype")!="3DM" ||
                file.Dictionary(data?.Get("M3DREF")) != d) comment = null;
            var tb = file.Array(d.Get("TB"));
            int? Size(int i) => tb.Length==2 && Value(tb[i]) is >0 and <=100000 ? (int)Value(tb[i]) : null;
            return new(d.Number,kind,Text(d.Get("TRL")),Point(d,"A1"),Point(d,"TP"),
                Num(d,"TS") is double size and >0 ? size : 12,Point(d,"C",PdfPoint3.White).Rgb,label)
            {
                Geometry=geometry.AsReadOnly(),FirstNode=kind=="RD3" ? null : Label(d,"N1"),
                SecondNode=kind=="3DC" ? null : Label(d,"N2"),Radius=Flag(d,"R") ?? true,
                CommentObject=comment?.Number,Comment=Label(comment,"Contents"),Columns=Size(0),Rows=Size(1),
                Extension=Num(d,"EL") ?? 60,ShowArc=Flag(d,"SC") ?? false, Degrees=degrees,
                Value=amount,Units=units,Suffix=suffix,Precision=precision
            };
        }

        PdfProjection3 Projection(Dict? d)
        {
            if (d==null) return PdfProjection3.Default;
            bool perspective = Name(d,"Subtype")!="O";
            bool auto = Name(d,"CS")!="XNF";
            double n = auto ? 0 : Num(d,"N") ?? 0;
            double? f = auto ? null : Num(d,"F");
            if (n<0 || perspective && !auto && n<=0 || f<n)
                throw new InvalidDataException("Invalid 3D clipping distance.");
            double? diameter = Num(d,"PS");
            double os = Num(d,"OS") ?? 1;
            return new(perspective,auto,n,f,Math.Clamp(Num(d,"FOV") ?? 90,0,180),
                diameter>0 ? diameter : null, perspective ? Name(d,"PS","W") : Name(d,"OB","Absolute"),os>0 ? os : 1);
        }

        PdfArtworkMode? Mode(Dict? d)
        {
            string mode = Name(d,"Subtype");
            if (d==null || !PdfArtworkMode.Known(mode)) return null;
            var face=Color(d,"FC");
            // An unrecognized colour name uses the host annotation's MK/BG.
            // A missing FC, BG or an unknown colour space keeps the view's BG.
            if (file.Resolve(d.Get("FC")) is string name && name!="BG")
            {
                var values=file.Array(file.Dictionary(doc.MediaOwner(index).Get("MK"))?.Get("BG"));
                if (values.Length is 1 or 3 or 4 && values.All(v=>file.Resolve(v) is >=0d and <=1d))
                {
                    if (values.Length==1) face=PdfPoint3.White*Value(values[0]);
                    else if (values.Length==3) face=Point(values,0);
                    else face=(PdfPoint3.White*(1-Value(values[3]))-Point(values,0)).Rgb;
                }
            }
            return new(mode,Color(d,"AC") ?? default,face,
                Math.Clamp(Num(d,"O") ?? .5,0,1), Num(d,"CV") ?? 45);
        }

        PdfArtworkCut Section(Dict d)
        {
            var a = file.Array(d.Get("O"));
            var axis = PdfPoint3.Right;
            if (a.Length == 3)
            {
                var o = a.Select(file.Resolve).ToArray();
                if (o.Count(x=>x==null)!=1) throw new InvalidDataException("3D section axis.");
                axis = o[0]==null ? PdfPoint3.Right : o[1]==null ? PdfPoint3.Up : PdfPoint3.Forward;
                double Angle(int i) => o[i]==null ? 0 : Value(o[i])%360;
                axis = PdfMatrix3.Rotation(Angle(0),Angle(1),Angle(2)).Vector(axis);
            }
            return new(Point(d,"C"),axis,!modern || Flag(d,"PV")!=false,Math.Clamp(Num(d,"PO") ?? .5,0,1),
                Color(d,"PC") ?? PdfPoint3.White,Flag(d,"IV") ?? modern,Color(d,"IC") ?? PdfPoint3.Up,
                modern && Flag(d,"ST")==true,modern && Flag(d,"SC")==true);
        }

        internal PdfArtworkView View(Dict d)
        {
            Count();
            string xn = Text(d.Get("XN")), ms = Name(d,"MS");
            var camera = ms=="M" ? Matrix(d,"C2W") : null;
            var path = new List<string>();
            if (ms=="U3D")
            {
                var value = file.Resolve(d.Get("U3DPath"));
                foreach (var item in value as object?[] ?? [value])
                {
                    Count();
                    if (path.Count>=256) throw new InvalidDataException("3D path limit.");
                    path.Add(Text(item));
                }
            }
            var p = file.Dictionary(d.Get("P"));
            var bg = file.Dictionary(d.Get("BG"));
            var cuts = new List<PdfArtworkCut>();
            foreach (var raw in file.Array(d.Get("SA")))
            {
                Count();
                if (cuts.Count>=32) throw new InvalidDataException("3D cross-section limit.");
                if (file.Dictionary(raw) is { } section) cuts.Add(Section(section));
            }
            var nodes = new Dictionary<string,PdfArtworkNode>(StringComparer.Ordinal);
            var seen = new HashSet<object?[]>();
            void Walk(object?[] array,int depth)
            {
                if (depth>64 || !seen.Add(array)) throw new InvalidDataException("Cyclic 3D node array.");
                foreach (var raw in array)
                {
                    Count();
                    if (file.Resolve(raw) is object?[] children) Walk(children,depth+1);
                    else if (file.Dictionary(raw) is { } node && Label(node,"N") is { } name)
                    {
                        if (modern && file.Dictionary(node.Get("Instance")) is { } target && target!=selectedInstance)
                            continue;
                        double? opacity = Num(node,"O");
                        nodes[name] = new(name,opacity == null ? null : Math.Clamp(opacity.Value,0,1),
                            Flag(node,"V"),Matrix(node,"M"),modern ? Mode(file.Dictionary(node.Get("RM"))) : null,
                            modern ? file.Dictionary(node.Get("Instance"))?.Number : null) { Source=node };
                    }
                }
                seen.Remove(array);
            }
            Walk(file.Array(d.Get("NA")),0);
            var measures = new List<PdfArtworkMeasurement>();
            if (modern)
                foreach (var raw in file.Array(d.Get("MA")))
                {
                    Count();
                    if (file.Dictionary(raw) is { } md && Name(md,"Subtype") is "LD3" or "PD3" or "AD3" or "RD3" or "3DC")
                        measures.Add(Measure(md));
                }
            string lights = Name(file.Dictionary(d.Get("LS")),"Subtype");
            if (lights is not ("None" or "White" or "Day" or "Night" or "Hard" or "Primary" or "Blue" or "Red"
                or "Cube" or "CAD" or "Headlamp")) lights = "Artwork";
            bool specified = camera!=null || path.Count!=0;
            bool overlay = specified && p!=null && file.Dictionary(d.Get("O")) is { Stream:not null } form &&
                Name(form,"Subtype")=="Form" && form.Get("F")==null;
            return new(d.Number,xn,Label(d,"IN") ?? (modern ? xn : ""),camera,path.AsReadOnly(),
                specified && Num(d,"CO") is >=0 and double co ? co : null, Projection(p),
                Name(bg,"CS","DeviceRGB")=="DeviceRGB" ? Point(bg,"C",PdfPoint3.White).Rgb : PdfPoint3.White,
                Flag(bg,"EA") ?? false,Mode(file.Dictionary(d.Get("RM"))),lights,cuts.AsReadOnly(),
                Flag(d,"NR") ?? false,Array.AsReadOnly(nodes.Values.ToArray()),measures.AsReadOnly(),overlay)
                { Source=d };
        }

        public PdfArtwork Read(int? configuration,int? instance)
        {
            var owner = doc.MediaOwner(index);
            var media = doc.Media[index];
            bool rich = media.Type=="RichMedia";
            if (!rich && media.Type!="3D") throw new ArgumentException("Expected 3D or RichMedia.");
            var info = rich ? doc.RichMedia(index) : null;
            int asset = 0;
            if (info!=null)
            {
                var configs = info.Configurations;
                var items = configs[configuration ?? info.InitialConfiguration ?? 0].Instances;
                var item = instance is int i ? items[i] : items.FirstOrDefault(e=>e.Subtype=="3D");
                if (item?.Subtype!="3D" || item.AssetIndex is not int id)
                    throw new NotSupportedException("No embedded 3D instance.");
                selectedInstance=item.Source;
                asset = id;
            }
            var stream = doc.MediaStream(index,asset);
            var format = Name(stream,"Subtype");
            if (rich) format = format.ToLowerInvariant() switch
            {
                "model/u3d" or "application/vnd.u3d" => "U3D",
                "model/prc" or "application/prc" or "application/vnd.prc" => "PRC",
                "model/step" => "STEP", "model/step+xml" => "STEP-XML",
                "model/step+zip" => "STEP-ZIP", "model/step-xml+zip" => "STEP-XML-ZIP",
                "model/gltf-binary" => "GLB", _ => format
            };
            var reference = !rich && file.Dictionary(owner.Get("3DD")) is { Stream:null } target ? target : null;
            var rect = Bounds(owner.Get("Rect"),default);
            var entire = new PdfArtworkBox(-rect.Width/2,-rect.Height/2,rect.Width/2,rect.Height/2);
            var box = rich ? entire : Bounds(owner.Get("3DB"),entire);
            if (!rect.Valid || !box.Valid || !entire.Contains(box.Left,box.Bottom) || !entire.Contains(box.Right,box.Top))
                throw new InvalidDataException("Invalid 3D view box.");

            var views = new List<PdfArtworkView>();
            var ids = new Dictionary<Dict,int>();
            var names = new Dictionary<string,int>(StringComparer.Ordinal);
            int Add(Dict d)
            {
                int i = views.Count;
                var view = View(d);
                views.Add(view);
                ids.TryAdd(d,i);
                if (view.InternalName.Length!=0 || file.Resolve(d.Get("IN"))!=null) names.TryAdd(view.InternalName,i);
                return i;
            }
            var container = rich ? file.Dictionary(owner.Get("RichMediaContent")) : stream;
            foreach (var raw in file.Array(container?.Get(rich ? "Views" : "VA")))
                Add(file.Dictionary(raw) ?? throw new InvalidDataException("Invalid 3D view."));
            int presets = views.Count;
            int? Select(object? raw,int? fallback)
            {
                var value = file.Resolve(raw);
                return value switch
                {
                    Dict { Stream:null } d => ids.TryGetValue(d,out int k) ? k : Add(d),
                    "F" when presets>0 => 0, "L" when presets>0 => presets-1,
                    double f when f<presets && file.IntegerValue(value) => (int)f,
                    byte[] b when names.TryGetValue(Text(b),out int id) && id<presets => id,
                    _ => fallback
                };
            }
            int? first = presets==0 ? null : 0;
            int? standard = rich ? first : Select(stream.Get("DV"),first);
            int? initial = rich ? info!.InitialView : Select(owner.Get("3DV"),standard);
            var comments = new List<PdfArtworkComment>();
            string? nm = Label(owner,"NM");
            if (!rich)
                for (int page = 0; page<doc.pages.Count; page++)
                {
                    var all = file.Array(doc.pages[page].Page.Get("Annots"));
                    for (int i=0;i<all.Length;i++)
                    {
                        Count();
                        var a = file.Dictionary(all[i]);
                        if (file.Dictionary(a?.Get("ExData")) is not { } link || Name(link,"Subtype")!="Markup3D") continue;
                        var source = file.Resolve(link.Get("3DA"));
                        if (source!=owner && !(source is byte[] data && media.Page==page+1 && nm==Text(data))) continue;
                        if (file.Dictionary(link.Get("3DV")) is not { } d) continue;
                        comments.Add(new(page+1,i,Text(a!.Get("Contents")),ids.TryGetValue(d,out int k) ? k : Add(d),a.Number)
                            { Checksum = file.Resolve(link.Get("MD5")) as byte[] });
                    }
                }
            var active = file.Dictionary(owner.Get("3DA"));
            var presentation = info?.PresentationFor(configuration ?? info.InitialConfiguration ?? 0) ?? new PdfRichPresentation(
                modern && Name(active,"Style")=="Windowed" ? "Windowed" : "Embedded",
                modern && Flag(active,"Transparent")==true,Flag(active,"NP") ?? false,
                Flag(active,"TB") ?? true,false,doc.MediaGeometry(modern ? file.Dictionary(active?.Get("Window")) : null));
            var animation = info?.Animation ?? AnimationStyle(file,file.Dictionary(stream.Get("AN")),false);
            var resources = new List<PdfArtworkResource>();
            // ISO 32000-2 EC3 issue 362 retires the 3D stream name tree.
            // RichMedia assets and the view Params array remain independent.
            if (!rich && !file.IgnoreLegacyFormsAndMedia)
                foreach (var (name,value) in doc.Pairs(stream.Get("Resources"),"Names"))
                {
                    Count();
                    resources.Add(doc.DescribeArtworkResource(Text(name),value));
                }
            var space = file.Resolve(stream.Get("ColorSpace"));
            return new(index,asset,format,reference?.Number,rect,box,Flag(owner,"3DI") ?? true,
                info?.Activation ?? Name(active,"A","XA"),info?.Deactivation ?? Name(active,"D","PI"),
                Name(active,"AIS","L"),Name(active,"DIS","U"),presentation,animation,
                Units(modern ? file.Dictionary(owner.Get("3DU")) : null),standard,initial,presets,
                views.AsReadOnly(),comments.AsReadOnly())
            {
                Shared=reference, RichSource=selectedInstance, Stream=stream, Resources=resources.AsReadOnly(),
                ResourceNames=Array.AsReadOnly(resources.Select(r=>r.Name).ToArray()),
                HasScript=info?.ScriptAssets.Count>0 || file.Dictionary(stream.Get("OnInstantiate"))!=null,
                ColorSpace=file.Name(space is object?[] list ? list.FirstOrDefault() : space,"DeviceRGB")
            };
        }
    }

    internal PageScene? ArtworkOverlay(PdfArtwork art,PdfArtworkView view)
    {
        CheckExtraction();
        if (!view.Overlay || file.Dictionary(view.Source?.Get("O")) is not { Stream:not null } d) return null;
        file.CheckAssetGrant(d);
        return MediaArtwork(d,Media[art.MediaIndex].Page);
    }
}
