using FreeSlate.Html;
using FreeSlate.Pdf;
using FreeSlate.Rendering;

namespace FreeSlate
{
    public sealed partial class PdfArtworkSession
    {
        /// <summary>Render the active annotation, including its view overlay
        /// and 3D measurements, into a retained scene measured in points.</summary>
        public PageScene Scene(int width,int height,CancellationToken token=default)
        {
            EnsureActive();
            return document.ArtworkScene(this,width,height,token);
        }

        public byte[] ReadNodeData(string name)
        {
            EnsureActive();
            return document.NodeData(this,state.NodeKey(name));
        }
    }

    public sealed partial class PdfDocument
    {
        internal byte[] NodeData(PdfArtworkSession session,string name)
        {
            CheckExtraction();
            int index=session.Artwork.MediaIndex;
            if (Media[index].Type!="RichMedia" || !session.Nodes.TryGetValue(name,out var node) ||
                file.Dictionary(node.Source?.Get("Instance")) is not { } target || session.Artwork.RichSource!=target ||
                !RichMedia(index).Configurations.SelectMany(c=>c.Instances).Any(i=>i.Source==target))
                throw new InvalidDataException("Unknown RichMedia instance.");
            if (file.Resolve(node.Source!.Get("Data")) is byte[] data) return data.ToArray();
            if (file.Dictionary(node.Source.Get("Data")) is not { Stream:not null } d || d.Get("F")!=null)
                throw new InvalidDataException("Missing local node data.");
            file.CheckAssetGrant(d);
            return DecodeMedia(d).ToArray();
        }

        internal PageScene ArtworkScene(PdfArtworkSession session,int width,int height,CancellationToken token) =>
            ArtworkInterpreter(session,width,height,token).Render(Media[session.Artwork.MediaIndex].Page).Scene;

        Interpreter ArtworkInterpreter(PdfArtworkSession session,int width,int height,CancellationToken token)
        {
            CheckExtraction();
            var rect=session.Artwork.Rectangle;
            int number=Media[session.Artwork.MediaIndex].Page;
            double[] crop=[0,0,rect.Width,rect.Height];
            var page=new PdfPage(new(),Page(number).Resources,rect.Width,rect.Height,
                new(1,0,0,-1,-rect.Left,rect.Top),crop,crop,0);
            return new Interpreter(file,fonts,hidden,page,_=>null)
            {
                ArtworkFrame=(session,width,height,token),ShadingDpi=ShadingDpi,
                SelectedOutputIntent=OutputIntentIndex,ProofProfile=ProofProfile,UseInkMixingHints=UseInkMixingHints
            };
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        internal readonly Dictionary<(int Page,int Index),PdfArtworkSession> ActiveArtwork=[];
        internal bool StaticArtworkOutput;
    }

    sealed partial class Interpreter
    {
        internal (PdfArtworkSession Active,int Width,int Height,CancellationToken Token)? ArtworkFrame { get; init; }

        Func<uint,uint>? ArtworkTransform(object space)
        {
            if (space is "DeviceRGB" && DefaultSpace(3)==null && ProofProfile==null && OutputProfile(3)==null)
                return null;
            var cache=new Dictionary<uint,uint>();
            double[] channels=new double[3];
            return key=>
            {
                if (cache.TryGetValue(key,out uint color)) return color;
                channels[0]=(key>>16)/255d;
                channels[1]=((key>>8)&255)/255d;
                channels[2]=(key&255)/255d;
                color=Color(space,channels)&0xffffff;
                if (cache.Count<65536) cache[key]=color;
                return color;
            };
        }

        internal byte[] ArtworkSamples(PdfArtworkSession active,int width,int height,CancellationToken token)
        {
            var art=active.Artwork;
            // The profile on a 3D stream describes the model, not the colours
            // of a PDF view. Convert both to the same space before blending.
            var space=file.Resolve(art.Stream?.Get("ColorSpace")) ?? "DeviceRGB";
            var viewColor=ArtworkTransform("DeviceRGB");
            var modelColor=space is "DeviceRGB" ? viewColor : ArtworkTransform(space);
            return new ArtworkRaster(active,width,height,token,modelColor,viewColor).Render();
        }

        void ActiveFrame(State s,PdfArtworkSession active,int width,int height,CancellationToken token)
        {
            var art=active.Artwork;
            var rect=art.Rectangle;
            var box=art.Box;
            var data=ArtworkSamples(active,width,height,token);
            var m=s.Ctm.Then(new(rect.Width,0,0,-rect.Height,rect.Left,rect.Top));
            Emit(s,new VectorImage(m,Metafiles.Png.Encode(width,height,data),false,true,1));
            if (active.OverlayVisible && file.Dictionary(active.Current!.Source?.Get("O")) is { Stream:not null } overlay)
            {
                file.CheckAssetGrant(overlay);
                double scale=active.Magnification;
                var state=s with { Ctm=s.Ctm.Then(new(scale,0,0,scale,rect.X+box.X,rect.Y+box.Y)) };
                Form(Clip(state,[new(Rect(rect.Left,rect.Bottom,rect.Width,rect.Height),s.Ctm)]),overlay,page.Resources);
            }
            var clipped=Clip(s,[new(Rect(rect.X+box.Left,rect.Y+box.Bottom,box.Width,box.Height),s.Ctm)]);
            foreach (var measure in active.Measurements)
            {
                token.ThrowIfCancellationRequested();
                new ArtworkDimension(this,clipped,page.Resources,active,measure).Paint();
            }
        }

    }
}
