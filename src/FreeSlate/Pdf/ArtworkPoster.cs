using System.Text;
using FreeSlate.Pdf;
using FreeSlate.Rendering;

namespace FreeSlate;

/// <summary>Explicit generation of an inactive 3D annotation's normal appearance.
/// MediaIndex is zero-based. The higher-resolution bitmap is selected for printing,
/// export and viewing at DetailZoom or above. The source PDF is never modified.</summary>
public sealed record PdfArtworkPosterEdit(int MediaIndex,bool ReplaceExisting=false,int ScreenDpi=96,
    int PrintDpi=300,double DetailZoom=1.5)
{
    /// <summary>Optional local decoder for formats outside the native model reader.</summary>
    public Func<string,ReadOnlyMemory<byte>,PdfArtworkModel?>? Decoder { get; init; }

    /// <summary>Optional scene renderer for views with PDF overlays or dimensions.
    /// Return exactly width × height straight RGBA pixels, starting at the top left.
    /// Without it, only the built-in 3D rasterizer is used.</summary>
    public Func<PageScene,int,int,CancellationToken,byte[]>? Rasterize { get; init; }
}

public sealed partial class PdfDocument
{
    void BuildArtworkPoster(ObjectPlan plan,PdfArtworkPosterEdit edit,PdfRevisionEdit changes,
        DateTime utc,CancellationToken token,string target)
    {
        RequireDocumentChange();
        CheckExtraction();
        if (!AccessRights.CanAnnotate) throw new UnauthorizedAccessException("PDF permissions prohibit annotations.");
        if (!RequirementAssessment.CanPresent) throw new NotSupportedException("Document presentation restrictions.");
        if (string.CompareOrdinal(target,"1.6")<0) throw new NotSupportedException("3D requires PDF 1.6 or later.");
        if (changes.SaveLayerChanges || changes.Notes is { Count:>0 } || changes.NoteChanges is { Count:>0 } ||
            changes.Pages is { Count:>0 })
            throw new ArgumentException("Apply page, layer and annotation edits before generating a poster.");
        if (edit.ScreenDpi<=0 || edit.PrintDpi<=edit.ScreenDpi || edit.PrintDpi>9600 ||
            !double.IsFinite(edit.DetailZoom) || edit.DetailZoom is <=1 or >6400)
            throw new ArgumentOutOfRangeException(nameof(edit));
        int index=edit.MediaIndex;
        if (Media[index].Type!="3D") throw new ArgumentException("Expected a 3D annotation.",nameof(edit));
        var owner=MediaOwner(index);
        var page=Page(Media[index].Page).Page;
        var appearance=file.Dictionary(owner.Get("AP"));
        if (file.Resolve(owner.Get("AP"))!=null && appearance is not { Stream:null })
            throw new InvalidDataException("Invalid 3D appearance dictionary.");
        if (!edit.ReplaceExisting && file.Resolve(appearance?.Get("N"))!=null)
            throw new InvalidOperationException("Replacing an existing normal appearance requires explicit permission.");
        if (outputArtwork!=null) throw new InvalidOperationException("Nested 3D output.");
        double unit=file.Num(page.Get("UserUnit"),1);
        var art=Artwork(index) with { OnActivate="I" };
        var rect=art.Rectangle;
        int Pixels(double size,int dpi)
        {
            double count=Math.Ceiling(size*unit*dpi/72);
            if (!(count>0 && count<=8192)) throw new InvalidDataException("3D poster dimension limit.");
            return (int)count;
        }
        Reference Render(PdfArtworkSession session,int dpi)
        {
            token.ThrowIfCancellationRequested();
            int w=Pixels(rect.Width,dpi),h=Pixels(rect.Height,dpi);
            if (w*h>12_000_000) throw new InvalidDataException("3D poster area limit.");
            byte[] pixels;
            if (edit.Rasterize is { } draw)
                pixels=draw(session.Scene(w,h,token),w,h,token);
            else
            {
                if (session.OverlayVisible || session.Measurements.Count!=0)
                    throw new NotSupportedException("The view requires a PDF scene renderer for its overlay or dimensions.");
                pixels=ArtworkInterpreter(session,w,h,token).ArtworkSamples(session,w,h,token);
            }
            if (pixels==null || pixels.Length!=4*w*h) throw new InvalidDataException("Invalid 3D poster raster.");
            return PosterImage(plan,pixels,w,h,token);
        }

        // Do not share any mutable keyframe, camera, script host or node state
        // with sessions that happen to reference the same 3D stream.
        outputArtwork=[];
        try
        {
            var state=new ArtworkInstance();
            using var session=new PdfArtworkSession(this,art,state,false,edit.Decoder) { StaticOutput=true };
            state.Sessions.Add(session);
            outputArtwork.Add(session);
            session.Activate();
            var screen=Render(session,edit.ScreenDpi);
            var detail=Render(session,edit.PrintDpi);
            var properties=PosterLayers(plan,edit,token);
            var form=new Dict
            {
                ["Type"]="XObject",["Subtype"]="Form",["BBox"]=new object[] { 0,0,1,1 },
                ["Resources"]=new Dict { ["Properties"]=properties,
                    ["XObject"]=new Dict { ["Screen"]=screen,["Detail"]=detail } },
                Stream="/OC /Low BDC q /Screen Do Q EMC\n/OC /High BDC q /Detail Do Q EMC\n"u8.ToArray()
            };
            var app=ObjectPlan.Copy(appearance);
            var generated=plan.Add(form);
            var prior=file.Dictionary(app.Get("N"));
            string? selection=null;
            if (prior==null) app["N"]=generated;
            else
            {
                // Preserve the author's alternate states, including rollover
                // and down appearances selected by the original AS value.
                var states=prior.Stream==null ? ObjectPlan.Copy(prior) : new Dict { ["Original"]=app.Get("N") };
                if (states.Count>250000) throw new InvalidDataException("Too many 3D appearance states.");
                string old=file.Name(owner.Get("AS"));
                int suffix=0;
                var alternates=new[] { "R","D" }.Where(k=>file.Dictionary(app.Get(k)) is { Stream:null })
                    .ToDictionary(k=>k,k=>ObjectPlan.Copy(file.Dictionary(app.Get(k))));
                do selection="Poster"+(++suffix).ToString(System.Globalization.CultureInfo.InvariantCulture);
                while (states.ContainsKey(selection) || alternates.Values.Any(a=>a.ContainsKey(selection)));
                states[selection]=generated;
                app["N"]=states;
                foreach (var (key,entries) in alternates)
                {
                    if (entries.TryGetValue(old,out var selected)) entries[selection]=selected;
                    app[key]=entries;
                }
            }
            Dict patch;
            if (owner.Number!=null) patch=plan.Patch(owner);
            else
            {
                var slots=file.Array(page.Get("Annots")).ToArray();
                int slot=Media[index].AnnotationIndex;
                if ((uint)slot>=slots.Length || file.Dictionary(slots[slot])!=owner)
                    throw new InvalidDataException("Cannot locate the 3D annotation.");
                patch=ObjectPlan.Copy(owner);
                slots[slot]=plan.Add(patch);
                plan.Patch(page)["Annots"]=slots;
            }
            patch["AP"]=app;
            if (selection!=null) patch["AS"]=selection;
            patch["M"]=InfoStamp(utc);
        }
        finally
        {
            outputArtwork=null;
            ArtworkComments();
        }
    }

    static Reference PosterImage(ObjectPlan plan,byte[] pixels,int w,int h,CancellationToken token)
    {
        var rgb=new byte[3*w*h];
        byte[]? alpha=null;
        for (int i=0;i<w*h;i++)
        {
            if ((i&65535)==0) token.ThrowIfCancellationRequested();
            rgb[3*i]=pixels[4*i];
            rgb[3*i+1]=pixels[4*i+1];
            rgb[3*i+2]=pixels[4*i+2];
            if (pixels[4*i+3]==255) continue;
            if (alpha==null)
            {
                alpha=new byte[w*h];
                Array.Fill(alpha,(byte)255);
            }
            alpha[i]=pixels[4*i+3];
        }
        Dict Image(byte[] data,string space) => new()
        {
            ["Type"]="XObject",["Subtype"]="Image",["ColorSpace"]=space,
            ["Width"]=w,["Height"]=h,["BitsPerComponent"]=8,["Filter"]="FlateDecode",
            Stream=FilterWriter.Encode(data,[new("FlateDecode")],token)
        };
        var image=Image(rgb,"DeviceRGB");
        if (alpha!=null) image["SMask"]=plan.Add(Image(alpha,"DeviceGray"));
        return plan.Add(image);
    }

    Dict PosterLayers(ObjectPlan plan,PdfArtworkPosterEdit edit,CancellationToken token)
    {
        var original=file.Dictionary(file.Catalog.Get("OCProperties"));
        if (file.Resolve(file.Catalog.Get("OCProperties"))!=null &&
            (original is not { Stream:null } || file.Dictionary(original.Get("D")) is not { Stream:null } ||
             file.Resolve(original.Get("OCGs")) is not object?[]))
            throw new InvalidDataException("Invalid optional content properties.");
        var props=ObjectPlan.Copy(original);
        object?[] Items(Dict d,string key) => file.Resolve(d.Get(key)) switch
        {
            null=>[],object?[] { Length:<=250000 } items=>items,
            _=>throw new InvalidDataException("Invalid optional content list.")
        };
        Reference Group(bool detail)
        {
            string label=detail ? "Detail" : "Screen";
            string state=detail ? "ON" : "OFF";
            return plan.Add(new Dict
            {
                ["Type"]="OCG",["Name"]=Encoding.ASCII.GetBytes($"3D {edit.MediaIndex+1} {label}"),
                ["Usage"]=new Dict
                {
                    ["Zoom"]=new Dict { [detail ? "min" : "max"]=edit.DetailZoom },
                    ["Print"]=new Dict { ["PrintState"]=state },["Export"]=new Dict { ["ExportState"]=state }
                }
            });
        }
        var low=Group(false);
        var high=Group(true);
        object[] pair=[low,high];
        var rules=new[] { "View","Print","Export" }.Select(name=>(object)plan.Add(new Dict
        {
            ["Event"]=name,["Category"]=new object[] { name=="View" ? "Zoom" : name },["OCGs"]=pair
        })).ToArray();
        long remaining=1_000_000;
        Reference Config(Dict? source)
        {
            token.ThrowIfCancellationRequested();
            if (source?.Stream!=null) throw new InvalidDataException("Invalid layer configuration.");
            var config=ObjectPlan.Copy(source);
            void Append(string key,params object[] extra)
            {
                var array=Items(config,key);
                if ((remaining-=array.Length+extra.Length)<0) throw new InvalidDataException("3D poster layer limit.");
                config[key]=array.Concat(extra).ToArray();
            }
            Append("ON",low);
            Append("OFF",high);
            Append("Locked",pair);
            Append("AS",rules);
            return plan.Add(config);
        }
        props["OCGs"]=Items(props,"OCGs").Concat(pair).ToArray();
        props["D"]=Config(file.Dictionary(props.Get("D")));
        if (props.ContainsKey("Configs"))
            props["Configs"]=Items(props,"Configs").Select(item=>(object)Config(file.Dictionary(item) ??
                throw new InvalidDataException("Invalid optional content configuration."))).ToArray();
        plan.Patch(file.Catalog)["OCProperties"]=plan.Add(props);
        return new() { ["Low"]=low,["High"]=high };
    }
}
