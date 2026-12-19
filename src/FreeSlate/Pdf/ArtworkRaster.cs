namespace FreeSlate.Pdf;

/// <summary>Bounded CPU rasterizer for an active 3D annotation. All clipping
/// is done in 3D, before division by camera Z. Translucent fragments are
/// depth sorted per pixel, never by the painter's order of the input mesh.</summary>
sealed partial class ArtworkRaster
{
    readonly PdfArtworkSession session;
    readonly PdfArtworkModel model;
    readonly PdfArtworkView? view;
    readonly PdfArtworkBox box;
    readonly PdfProjection3 projection;
    readonly PdfMatrix3 inverse;
    readonly ArtworkLight lights;
    readonly PdfArtworkCut[] cuts;
    readonly int width,height;
    readonly double sx,sy,cx,cy,mag,near;
    readonly int xmin,xmax,ymin,ymax;
    readonly byte[] pixels;
    readonly double[] depth;
    readonly List<Fragment> translucent=[];
    readonly CancellationToken token;
    readonly PdfPoint3 bg;
    readonly Func<uint,uint>? modelColor,viewColor;
    long remaining=250_000_000;
    readonly record struct Fragment(int Index,double Depth,uint Color,double Alpha);
    readonly record struct Vertex(PdfPoint3 World,PdfPoint3 Camera,PdfPoint3 Bary)
    {
        internal Vertex Lerp(Vertex v,double t) =>
            new(World+(v.World-World)*t,Camera+(v.Camera-Camera)*t,Bary+(v.Bary-Bary)*t);
    }
    readonly record struct Screen(double X,double Y,double Z,double W,PdfPoint3 Bary);
    readonly record struct Paint(PdfPoint3 A,PdfPoint3 B,PdfPoint3 C,double Alpha,
        PdfArtworkMesh? Mesh=null,int I=0,int J=0,int K=0,bool Hidden=false);
    readonly record struct Stroke(Vertex A,Vertex B,PdfPoint3 From,PdfPoint3 To,double Alpha,bool Model=false,double? EndAlpha=null,bool Removed=false);
    readonly List<Stroke> strokes=[];
    readonly List<(PdfPoint3 A,PdfPoint3 B)>[] crossings;
    byte[]? cap;
    int capLeft,capRight,capTop,capBottom;
    bool capPass;
    readonly bool transparent;
    public ArtworkRaster(PdfArtworkSession session,int width,int height,CancellationToken token,
        Func<uint,uint>? modelColor=null,Func<uint,uint>? viewColor=null)
    {
        if (width is <=0 or >8192 || height is <=0 or >8192 || (long)width*height>12_000_000)
            throw new ArgumentOutOfRangeException(nameof(width));
        this.session=session;
        this.modelColor=modelColor;
        this.viewColor=viewColor;
        this.width=width;
        this.height=height;
        this.token=token;
        token.ThrowIfCancellationRequested();
        model=session.Model!;
        view=session.Current;
        inverse=session.Camera.Inverse();
        projection=session.Projection;
        near=session.Near;
        lights=new(view?.Lights ?? "Artwork",model,session.Camera);
        cuts=view?.Cuts.ToArray() ?? [];
        crossings=cuts.Select(_=>new List<(PdfPoint3,PdfPoint3)>()).ToArray();
        bg=view?.Background ?? PdfPoint3.White;
        transparent=session.Artwork.Presentation.Transparent;
        var rect=session.Artwork.Rectangle;
        box=session.Artwork.Box;
        mag=session.Magnification;
        sx=width/rect.Width;
        sy=height/rect.Height;
        cx=width*.5+box.X*sx;
        cy=height*.5-box.Y*sy;
        if (!double.IsFinite(sx+sy+mag+cx+cy)) throw new InvalidDataException("Invalid 3D target.");
        static int Edge(double x,int n) => Math.Clamp((int)Math.Ceiling(x-.5),0,n);
        xmin=Edge(cx-.5*box.Width*sx,width);
        xmax=Edge(cx+.5*box.Width*sx,width);
        ymin=Edge(cy-.5*box.Height*sy,height);
        ymax=Edge(cy+.5*box.Height*sy,height);
        depth=new double[width*height];
        pixels=new byte[4*width*height];
        Array.Fill(depth,double.PositiveInfinity);
        if (!transparent)
        {
            uint rgb=Color(bg,false);
            bool entire=view?.Entire==true;
            for (int y=entire ? 0 : ymin;y<(entire ? height : ymax);y++)
                for (int x=entire ? 0 : xmin;x<(entire ? width : xmax);x++) Set(y*width+x,rgb);
        }
    }

    void Charge(long work)
    {
        token.ThrowIfCancellationRequested();
        if (work<0 || (remaining-=work)<0) throw new InvalidDataException("3D raster work limit.");
    }
    static uint Byte(double d) => (uint)(Math.Clamp(d,0,1)*255+.5);
    uint Color(PdfPoint3 p,bool material)
    {
        uint rgb=(Byte(p.X)<<16)|(Byte(p.Y)<<8)|Byte(p.Z);
        return (material ? modelColor : viewColor)?.Invoke(rgb) ?? rgb;
    }
    void Set(int i,uint color)
    {
        i*=4;
        pixels[i]=(byte)(color>>16);
        pixels[i+1]=(byte)(color>>8);
        pixels[i+2]=(byte)color;
        pixels[i+3]=255;
    }

    void Plot(int index,double z,PdfPoint3 c,double alpha,bool material)
    {
        if (z>depth[index] || !double.IsFinite(z) || !(alpha>0)) return;
        if (alpha>=1)
        {
            depth[index]=z;
            Set(index,Color(c,material));
        }
        else
        {
            if (translucent.Count>=6_000_000) throw new InvalidDataException("3D transparency limit.");
            translucent.Add(new(index,z,Color(c,material),alpha));
        }
    }

    void Resolve()
    {
        token.ThrowIfCancellationRequested();
        translucent.Sort(static (a,b)=>
        {
            int byIndex=a.Index.CompareTo(b.Index);
            return byIndex==0 ? b.Depth.CompareTo(a.Depth) : byIndex;
        });
        foreach (var f in translucent)
        {
            if (f.Depth>depth[f.Index]) continue;
            int k=f.Index*4;
            double rest=pixels[k+3]*(1-f.Alpha)/255,alpha=f.Alpha+rest;
            for (int i=0;i<3;i++)
            {
                double channel=(byte)(f.Color>>(16-8*i));
                pixels[k+i]=(byte)((channel*f.Alpha+pixels[k+i]*rest)/alpha+.5);
            }
            pixels[k+3]=(byte)Byte(alpha);
        }
    }

    Vertex VertexAt(PdfPoint3 world,PdfPoint3 bary=default) => new(world,inverse.Point(world),bary);
    Screen Project(Vertex a)
    {
        var p=a.Camera;
        double w=projection.Perspective ? 1/Math.Max(p.Z,near) : 1;
        return new(cx+p.X*mag*sx*w,cy-p.Y*mag*sy*w,p.Z,w,a.Bary*w);
    }

    // Signed distance to frustum half-spaces. In perspective the width
    // and height of a Z slice grow linearly with Z.
    double Plane(Vertex a,int i)
    {
        var p=a.Camera;
        double z=projection.Perspective ? p.Z : 1;
        return i switch
        {
            0=>p.Z-near,1=>projection.Far is double far ? far-p.Z : 1,
            2=>box.Width*.5*z+mag*p.X,3=>box.Width*.5*z-mag*p.X,
            4=>box.Height*.5*z+mag*p.Y,5=>box.Height*.5*z-mag*p.Y,
            _=>-cuts[i-6].Distance(a.World)
        };
    }

    void Line(Stroke line,bool section=false)
    {
        var (a,b,from,to,alpha,material,endAlpha,removed)=line;
        double low=0,high=1;
        for (int i=0;i<6+cuts.Length;i++)
        {
            if (i>=6 && (section || removed && cuts[i-6].Transparent)) continue;
            double p=Plane(a,i),q=Plane(b,i);
            if (p<0 && q<0) return;
            if (p<0) low=Math.Max(low,p/(p-q));
            else if (q<0) high=Math.Min(high,p/(p-q));
        }
        if (low>high) return;
        var u=Project(a.Lerp(b,low));
        var v=Project(a.Lerp(b,high));
        int size=(int)Math.Ceiling(Math.Max(Math.Abs(v.X-u.X),Math.Abs(v.Y-u.Y)));
        if (size<0 || size>16384) return;
        Charge(size+1);
        for (int i=0;i<=size;i++)
        {
            double t=size==0 ? 0 : i/(double)size;
            int x=(int)Math.Floor(u.X+(v.X-u.X)*t),y=(int)Math.Floor(u.Y+(v.Y-u.Y)*t);
            if (x<xmin || x>=xmax || y<ymin || y>=ymax) continue;
            double w=(1-t)*u.W+t*v.W;
            double z=projection.Perspective ? 1/w : u.Z+(v.Z-u.Z)*t;
            double ratio=low+(high-low)*t*v.W/w;
            double opacity=alpha+((endAlpha??alpha)-alpha)*ratio;
            if (removed && !IsRemoved(a.World+(b.World-a.World)*ratio)) continue;
            Plot(y*width+x,z-1e-6*Math.Max(1,Math.Abs(z)),from+(to-from)*ratio,opacity,material);
        }
    }

    static PdfPoint3 Interpolate(PdfPoint3 w,PdfPoint3 a,PdfPoint3 b,PdfPoint3 c) => a*w.X+b*w.Y+c*w.Z;
    static (PdfPoint3 Color,double Alpha) Pixel(Paint paint,PdfPoint3 w)
    {
        var rgb=Interpolate(w,paint.A,paint.B,paint.C);
        double opacity=paint.Alpha;
        if (paint.Mesh is not { } m) return (rgb,opacity);
        int a=paint.I,b=paint.J,c=paint.K;
        if (m.Alpha.Count>0) opacity*=w.X*m.Alpha[a]+w.Y*m.Alpha[b]+w.Z*m.Alpha[c];
        static (PdfPoint3 Color,double Alpha) Sample(PdfArtworkTexture tex,PdfPoint3 uv,int repeat)
        {
            static int Coordinate(double x,int n,bool tile)
            {
                if (tile) x-=Math.Floor(x);
                return Math.Clamp((int)(x*n),0,n-1);
            }
            int u=Coordinate(uv.X,tex.Width,(repeat&1)!=0);
            int v=tex.Height-1-Coordinate(uv.Y,tex.Height,(repeat&2)!=0);
            var pixel=tex.Rgba.Span.Slice((v*tex.Width+u)*4,4);
            return (new(pixel[0]/255d,pixel[1]/255d,pixel[2]/255d),pixel[3]/255d);
        }
        if (m.Texture!=null && m.TexCoords.Count>0)
        {
            var uv=m.TexCoords;
            var (color,alpha)=Sample(m.Texture,Interpolate(w,uv[a],uv[b],uv[c]),3);
            rgb=rgb.Times(color);
            opacity*=alpha;
        }
        foreach (var layer in m.Layers)
        {
            var uv=layer.Coordinates;
            var (color,alpha)=Sample(layer.Texture,Interpolate(w,uv[a],uv[b],uv[c]),layer.Repeat);
            if (layer.Alpha) opacity*=alpha;
            double factor=layer.Constant ?? alpha;
            color*=layer.Intensity;
            rgb=layer.Operation switch
            {
                1=>rgb+color,2=>color,3=>rgb*(1-factor)+color*factor,_=>rgb.Times(color)
            };
        }
        return (rgb+m.Emissive,opacity);
    }

    void Triangle(Vertex a,Vertex b,Vertex c,Paint paint,bool surface=true)
    {
        Charge(1);
        Span<Vertex> first=stackalloc Vertex[42];
        Span<Vertex> second=stackalloc Vertex[42];
        first[0]=a;
        first[1]=b;
        first[2]=c;
        int n=3;
        for (int i=0;i<6+(surface ? cuts.Length : 0);i++)
        {
            if (ghost && i>=6 && cuts[i-6].Transparent) continue;
            var prev=first[n-1];
            double d=Plane(prev,i);
            int k=0;
            for (int j=0;j<n;j++)
            {
                var current=first[j];
                double f=Plane(current,i);
                if (f<0 != d<0) second[k++]=prev.Lerp(current,d/(d-f));
                if (f>=0) second[k++]=current;
                prev=current;
                d=f;
            }
            if (k<3) return;
            n=k;
            var tmp=first;
            first=second;
            second=tmp;
        }
        var p=Project(first[0]);
        for (int i=2;i<n;i++)
            Fill(p,Project(first[i-1]),Project(first[i]),paint,surface);
    }

    static double Edge(Screen a,Screen b,double x,double y) =>
        (b.X-a.X)*(y-a.Y)-(b.Y-a.Y)*(x-a.X);
    static bool Open(Screen a,Screen b) => a.Y>b.Y || a.Y==b.Y && a.X<b.X;
    void Fill(Screen a,Screen b,Screen c,Paint paint,bool surface)
    {
        double area=Edge(a,b,c.X,c.Y);
        if (!double.IsFinite(area) || Math.Abs(area)<1e-10) return;
        if (area<0) { (b,c)=(c,b); area=-area; }
        int x0=Math.Max(xmin,(int)Math.Floor(Math.Min(a.X,Math.Min(b.X,c.X))));
        int y0=Math.Max(ymin,(int)Math.Floor(Math.Min(a.Y,Math.Min(b.Y,c.Y))));
        int x1=Math.Min(xmax,(int)Math.Ceiling(Math.Max(a.X,Math.Max(b.X,c.X))));
        int y1=Math.Min(ymax,(int)Math.Ceiling(Math.Max(a.Y,Math.Max(b.Y,c.Y))));
        if (x1<=x0 || y1<=y0) return;
        Charge((long)(x1-x0)*(y1-y0)*(1+(paint.Mesh?.Layers.Count ?? 0)));
        if (capPass)
        {
            capLeft=Math.Min(capLeft,x0);
            capRight=Math.Max(capRight,x1);
            capTop=Math.Min(capTop,y0);
            capBottom=Math.Max(capBottom,y1);
        }
        for (int y=y0;y<y1;y++)
        {
            if ((y&63)==0) token.ThrowIfCancellationRequested();
            for (int x=x0;x<x1;x++)
            {
                double px=x+.5,py=y+.5;
                double u=Edge(b,c,px,py),v=Edge(c,a,px,py),r=Edge(a,b,px,py);
                if (u<0 || v<0 || r<0 || u==0 && Open(b,c) || v==0 && Open(c,a) || r==0 && Open(a,b)) continue;
                int index=y*width+x;
                if (capPass) { cap![index]^=1; continue; }
                double t=u*a.W+v*b.W+r*c.W;
                double z=projection.Perspective ? area/t : (a.Z*u+b.Z*v+c.Z*r)/area;
                if (z>depth[index]) continue;
                if (transparent && paint.Hidden)
                {
                    // Occlude rear edges without introducing an opaque fill
                    // into a transparent HiddenWireframe presentation.
                    depth[index]=z;
                    pixels.AsSpan(index*4,4).Clear();
                    continue;
                }
                var w=(a.Bary*u+b.Bary*v+c.Bary*r)*(1/t);
                var (color,alpha)=Pixel(paint,w);
                if (surface && ghost && !IsRemoved(Unproject(px,py,z))) continue;
                Plot(index,z,color,alpha,paint.Mesh!=null);
            }
        }
    }
    bool ghost;
    bool IsRemoved(PdfPoint3 point)
    {
        foreach (var cut in cuts)
            if (cut.Transparent && cut.Distance(point)>0) return true;
        return false;
    }
    PdfPoint3 Unproject(double x,double y,double z)
    {
        double s=(projection.Perspective ? z : 1)/mag;
        return session.Camera.Point(new((x-cx)*s/sx,(cy-y)*s/sy,z));
    }
}
