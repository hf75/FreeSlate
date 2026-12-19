using System.Text;
using FreeSlate.Html;
using FreeSlate.Rendering;

namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    // Only the formatting operators in DA are eligible. Text-showing
    // operators and other content from an untrusted string are never replayed.
    sealed record LabelPaint(State Colors, Dict Parameters)
    {
        internal LabelPaint() : this(new State(Matrix.Identity,[]), new Dict()) {}
        internal LabelPaint Saved() => new(Colors with {}, ObjectPlan.Copy(Parameters));
    }

    void LabelColor(LabelStyle style, string op, List<object?> args)
    {
        bool stroke=char.IsUpper(op[0]);
        var channels=(style.Paint ??= new()).Colors;
        var resources=style.Resources;
        var previous=colorResources;
        try
        {
            colorResources=file.Dictionary(resources.Get("ColorSpace"));
            if (op is "CS" or "cs")
            {
                if (args is not [string key]) return;
                var space=BuiltInSpace(key) ? key : Resource(resources,"ColorSpace",key) ?? key;
                SetColor(channels,stroke,space,InitialSamples(space),SpaceName(space)=="Pattern" ? new Dict() : null);
            }
            else
            {
                object? space=op switch
                {
                    "g" or "G" => "DeviceGray", "RG" or "rg" => "DeviceRGB",
                    "k" or "K" => "DeviceCMYK", _ => stroke ? channels.StrokeSpace : channels.FillSpace
                };
                var pattern = op is "scn" or "SCN" && args.LastOrDefault() is string name ?
                    Resource(resources,"Pattern",name) as Dict : null;
                SetColor(channels,stroke,space,args.OfType<double>().ToArray(),pattern);
            }
            if (stroke) style.Stroke=channels.Stroke;
            else style.Color=channels.Fill;
        }
        finally { colorResources=previous; }
    }

    LabelStyle LabelSettings(LabelStyle style, Dict gs)
    {
        var parameters=(style.Paint ??= new()).Parameters;
        // A later OP with no op also changes non-stroking overprint.
        if (file.Resolve(gs.Get("OP")) is bool stroke && file.Resolve(gs.Get("op"))==null)
            parameters["op"]=stroke;
        foreach (var (key,value) in gs)
        {
            if (key is not ("LC" or "LJ" or "ML" or "D" or "RI" or "OP" or "op" or "OPM" or
                "BG" or "BG2" or "UCR" or "UCR2" or "TR" or "TR2" or "HT" or "FL" or "SM" or "SA" or
                "BM" or "SMask" or "CA" or "ca" or "AIS" or "UseBlackPtComp" or "HTO") || file.Resolve(value)==null)
                continue;
            parameters[key]=value;
        }
        style.Width=Math.Max(0,file.Num(gs.Get("LW"),style.Width));
        if (file.Array(gs.Get("Font")) is [var face,var size] && file.Dictionary(face) is { } definition)
        {
            style=style with { Font=ValueFont(definition,style.Editing) };
            style.Size=Math.Abs(file.Num(size,style.Size));
        }
        return style;
    }

    void ApplyLabelPaint(State state, LabelStyle style)
    {
        if (style.Paint is not { } paint) return;
        var c=paint.Colors;
        if (paint.Parameters.Count>0) Extended(state,paint.Parameters,style.Resources,inText:true);
        if (c.FillSource!=null && style.Color==c.Fill)
        {
            state.FillSpace=c.FillSpace;
            state.FillInk=c.FillInk;
            state.FillSource=c.FillSource;
            state.Pattern=c.Pattern;
        }
        if (c.StrokeSource!=null && style.Stroke==c.Stroke)
        {
            state.StrokeSpace=c.StrokeSpace;
            state.StrokeInk=c.StrokeInk;
            state.StrokeSource=c.StrokeSource;
            state.StrokePattern=c.StrokePattern;
        }
    }

    // Remap selected resources without changing a same-named entry in an
    // existing appearance. All references belong to the same input PDF.
    sealed class SavedPaint(PdfFile file,Dict resources)
    {
        readonly Dictionary<string,Dict> maps=[];
        readonly Dictionary<(string Kind,object Item),string> names=[];
        int next;

        string ResourceName(string kind, object item)
        {
            if (names.TryGetValue((kind,item),out var cached)) return cached;
            if (!maps.TryGetValue(kind,out var map))
            {
                map=maps[kind]=ObjectPlan.Copy(file.Dictionary(resources.Get(kind)));
                resources[kind]=map;
            }
            string key;
            do key="FsPaint"+(++next).ToString(System.Globalization.CultureInfo.InvariantCulture);
            while (map.ContainsKey(key));
            map.Add(key,item is Dict { Number:not null } d ? file.ReferenceTo(d) : item);
            return names[(kind,item)]=PdfFile.PdfName(key);
        }

        internal string Icon(Reference form) => ResourceName("XObject",form);

        internal void Write(StringBuilder b, SavedLetter letter)
        {
            var paint=letter.Paint;
            if (paint?.Parameters is { Count:>0 } gs)
                b.Append(ResourceName("ExtGState",gs)).Append(" gs\n");
            var c=paint?.Colors;
            Select(false,letter.Fill,c?.Fill,c?.FillSource?.Values,c?.FillSpace,c?.Pattern);
            Select(true,letter.Stroke,c?.Stroke,c?.StrokeSource?.Values,c?.StrokeSpace,c?.StrokePattern);

            void Select(bool stroke,uint rgb,uint? specified,double[]? values,object? space,Dict? pattern)
            {
                if (specified!=rgb || space==null || values==null)
                {
                    b.Append(WidgetPath.Color(rgb)).Append(stroke ? " RG\n" : " rg\n");
                    return;
                }
                var op=space switch
                {
                    "DeviceGray"=>stroke ? "G" : "g", "DeviceRGB"=>stroke ? "RG" : "rg",
                    "DeviceCMYK"=>stroke ? "K" : "k", _=>null
                };
                if (op==null)
                {
                    var name=space is "Pattern" ? "/Pattern" : ResourceName("ColorSpace",space);
                    b.Append(name).Append(stroke ? " CS\n" : " cs\n");
                    if (pattern is { Count:0 }) return;
                    op=stroke ? "SCN" : "scn";
                }
                foreach (double value in values) b.Append(WidgetPath.N(value)).Append(' ');
                if (pattern!=null) b.Append(ResourceName("Pattern",pattern)).Append(' ');
                b.Append(op).Append('\n');
            }
        }
    }
}
