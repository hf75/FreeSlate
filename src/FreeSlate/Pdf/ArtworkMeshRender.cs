namespace FreeSlate.Pdf;

sealed partial class ArtworkRaster
{
    readonly record struct Outline(Vertex A,Vertex B,PdfPoint3 Normal,bool Front,bool Show,bool Boundary);

    internal byte[] Render()
    {
        bool hasRemoved=cuts.Any(c=>c.Transparent);
        bool hasEdges=cuts.Any(c=>c.Intersection || c.Cap);
        var removed=new PdfArtworkMode("Transparent",default,null,.5,45);
        var poses=session.Poses();
        double diameter=session.SectionExtent(token);
        for (int i=0;i<model.Parts.Count;i++)
        {
            var part=model.Parts[i];
            var pose=poses[i];
            if (!pose.Visible || part.Meshes.Count==0) continue;
            var mode=pose.Mode ?? view?.Mode ?? PdfArtworkMode.Solid;
            foreach (var list in crossings) list.Clear();
            double minX=double.PositiveInfinity,minY=minX,minZ=minX,maxX=-minX,maxY=-minX,maxZ=-minX;
            bool boxMode=mode.Type.Contains("BoundingBox",StringComparison.Ordinal);
            foreach (var source in part.Meshes)
            {
                Charge(1);
                var mesh=source.At(session.Time,mag*Math.Max(sx,sy));
                if (hasEdges && mesh.Stride==3)
                {
                    // Intersect the actual node geometry even in box or vertex mode.
                    var ids=mesh.Indices;
                    PdfPoint3 Point(int index) => pose.World.Point(mesh.Positions[ids[index]]);
                    for (int k=0;k<ids.Count;k+=3)
                        Intersections(Point(k),Point(k+1),Point(k+2));
                }
                if (hasRemoved)
                {
                    ghost=true;
                    Draw(mesh,pose,removed,false);
                    ghost=false;
                }
                if (!boxMode) Draw(mesh,pose,mode,false);
                if (boxMode)
                    foreach (var p in mesh.Positions)
                    {
                        minX=Math.Min(minX,p.X); maxX=Math.Max(maxX,p.X);
                        minY=Math.Min(minY,p.Y); maxY=Math.Max(maxY,p.Y);
                        minZ=Math.Min(minZ,p.Z); maxZ=Math.Max(maxZ,p.Z);
                    }
            }
            if (boxMode && maxX>=minX)
            {
                var corners=Enumerable.Range(0,8).Select(j=>new PdfPoint3((j&1)==0 ? minX : maxX,
                    (j&2)==0 ? minY : maxY,(j&4)==0 ? minZ : maxZ)).ToArray();
                int[] cells=[0,2,3,0,3,1, 4,5,7,4,7,6, 0,1,5,0,5,4, 2,6,7,2,7,3,
                    0,4,6,0,6,2, 1,3,7,1,7,5];
                Draw(new(corners,cells,mode.Face ?? bg),pose,mode,true);
            }
            for (int k=0;k<cuts.Length;k++)
                if (cuts[k].Cap && crossings[k].Count!=0) Cap(cuts[k],crossings[k],part.Meshes[0].Diffuse,pose.Opacity ?? 1);
            for (int k=0;k<cuts.Length;k++)
                if (cuts[k].Intersection)
                {
                    var color=cuts[k].Edge;
                    foreach (var (a,b) in crossings[k])
                        Line(new(VertexAt(a),VertexAt(b),color,color,1),true);
                }
        }
        foreach (var section in cuts)
            if (section.Plane && section.Opacity>0 && diameter>0)
                PlaneSurface(section,diameter);
        foreach (var stroke in strokes) Line(stroke);
        Resolve();
        return pixels;
    }

    void StrokeEdge(Vertex a,Vertex b,PdfPoint3 from,PdfPoint3 to,double opacity=1,bool material=false,double? endOpacity=null)
    {
        if (strokes.Count>=1_000_000) throw new InvalidDataException("3D line limit.");
        strokes.Add(new(a,b,from,to,opacity,material,endOpacity,ghost));
    }

    void Draw(PdfArtworkMesh mesh,PdfArtworkPose pose,PdfArtworkMode mode,bool bounding)
    {
        var m=pose.World;
        int n=mesh.Positions.Count;
        double alpha=pose.Opacity ?? mesh.Opacity;
        string type=mode.Type;
        if (!(alpha>0) || n==0) return;
        Charge(mesh.Indices.Count+3L*n);
        var verts=new Vertex[n];
        for (int j=0;j<n;j++)
        {
            var p=m.Point(mesh.Positions[j]);
            if (!p.Finite) throw new InvalidDataException("Invalid 3D position.");
            verts[j]=VertexAt(p);
        }
        PdfMatrix3? inverseWorld=null;
        if (mesh.Normals.Count!=0)
            try { inverseWorld=m.Inverse(); }
            catch (InvalidDataException) { /* Projected or collapsed geometry uses face normals. */ }
        PdfPoint3 Shade(int i,PdfPoint3 normal)
        {
            var rgb=mesh.Colors.Count!=0 ? mesh.Colors[i] : mesh.Diffuse;
            if (!mesh.Lit) return rgb;
            if (inverseWorld is PdfMatrix3 map)
            {
                var local=mesh.Normals[i];
                var v=new PdfPoint3(local.Dot(map.X),local.Dot(map.Y),local.Dot(map.Z)).Normal;
                if (v!=default) normal=v.Dot(normal)<0 ? v*-1 : v;
            }
            var lit=lights.Scale(verts[i].World,normal);
            if (type=="ShadedIllustration") lit+=PdfPoint3.White*.35;
            return rgb.Times(lit)+lights.AddedAmbient;
        }
        double VertexOpacity(int i) => mesh.Alpha.Count>0 ? alpha*mesh.Alpha[i] : alpha;
        if (mesh.Stride==1 || type is "Vertices" or "ShadedVertices")
        {
            // Indexed faces may share a translucent vertex. Paint it once.
            var painted=new bool[n];
            foreach (int i in mesh.Indices)
            {
                if (painted[i]) continue;
                painted[i]=true;
                var color=type=="Vertices" ? mode.Auxiliary : Shade(i,session.Camera.Z.Normal*-1);
                double opacity=type=="Transparent" ? mode.Opacity : 1;
                StrokeEdge(verts[i],verts[i],color,color,opacity*VertexOpacity(i),type!="Vertices");
            }
            return;
        }
        if (mesh.Stride==2)
        {
            for (int j=0;j<mesh.Indices.Count;j+=2)
            {
                int a=mesh.Indices[j],b=mesh.Indices[j+1];
                var normal=session.Camera.Z.Normal*-1;
                if (type is "Wireframe" or "SolidWireframe" or "TransparentWireframe" or "HiddenWireframe"
                    or "Illustration" or "ShadedIllustration" or "SolidOutline")
                    StrokeEdge(verts[a],verts[b],mode.Auxiliary,mode.Auxiliary);
                else
                {
                    double opacity=type=="Transparent" ? mode.Opacity : 1;
                    StrokeEdge(verts[a],verts[b],Shade(a,normal),Shade(b,normal),
                        opacity*VertexOpacity(a),true,opacity*VertexOpacity(b));
                }
            }
            return;
        }
        if (bounding && type!="TransparentBoundingBox")
            for (int i=0;i<8;i++)
                for (int bit=1;bit<=4;bit*=2)
                    if ((i&bit)==0) StrokeEdge(verts[i],verts[i+bit],mode.Auxiliary,mode.Auxiliary);
        bool drawEdges=type is "Wireframe" or "ShadedWireframe" or "SolidWireframe" or "TransparentWireframe" or "HiddenWireframe";
        bool outline=type is "Illustration" or "ShadedIllustration" or "SolidOutline";
        var edges=new Dictionary<(PdfPoint3,PdfPoint3),Outline>();
        bool hidden=type=="HiddenWireframe";
        double crease=Math.Cos(Math.Clamp(mode.Crease,0,180)*Math.PI/180);
        var ids=mesh.Indices;
        for (int j=0;j<ids.Count;j+=3)
        {
            int ia=ids[j],ib=ids[j+1],ic=ids[j+2];
            var a=verts[ia] with { Bary=PdfPoint3.Right };
            var b=verts[ib] with { Bary=PdfPoint3.Up };
            var c=verts[ic] with { Bary=PdfPoint3.Forward };
            var normal=(b.World-a.World).Cross(c.World-a.World).Normal;
            if (normal==default) continue;
            bool front=normal.Dot(projection.Perspective ? a.World-session.Camera.Origin : session.Camera.Z)<0;
            if (outline)
            {
                Border(a,b,normal,front);
                Border(b,c,normal,front);
                Border(c,a,normal,front);
            }
            if (hidden && !front || mesh.Sides==(front ? 2 : 1) || mesh.Sides==0) continue;
            if (!front) normal*=-1;
            var ca=Shade(ia,normal);
            var cb=Shade(ib,normal);
            var cc=Shade(ic,normal);
            if (drawEdges)
            {
                if (type!="ShadedWireframe") EdgeLines(mode.Auxiliary,mode.Auxiliary,mode.Auxiliary);
                else EdgeLines(ca,cb,cc);
            }
            if (type is "Wireframe" or "ShadedWireframe" or "BoundingBox") continue;
            double opacity=type.StartsWith("Transparent",StringComparison.Ordinal) ? alpha*mode.Opacity : alpha;
            if (type=="Illustration" || bounding || hidden)
            {
                var face=hidden ? bg : mode.Face ?? bg;
                Triangle(a,b,c,new(face,face,face,hidden ? 1 : opacity,Hidden:hidden));
            }
            else Triangle(a,b,c,new(ca,cb,cc,opacity,mesh,ia,ib,ic));

            void EdgeLines(PdfPoint3 x,PdfPoint3 y,PdfPoint3 z)
            {
                bool shaded=type=="ShadedWireframe";
                StrokeEdge(a,b,x,y,material:shaded);
                StrokeEdge(b,c,y,z,material:shaded);
                StrokeEdge(c,a,z,x,material:shaded);
            }
        }
        foreach (var edge in edges.Values)
            if (edge.Show || edge.Boundary && edge.Front)
                StrokeEdge(edge.A,edge.B,mode.Auxiliary,mode.Auxiliary);

        void Border(Vertex a,Vertex b,PdfPoint3 normal,bool front)
        {
            static bool Before(PdfPoint3 a,PdfPoint3 b) =>
                a.X!=b.X ? a.X<b.X : a.Y!=b.Y ? a.Y<b.Y : a.Z<b.Z;
            var key=Before(a.World,b.World) ? (a.World,b.World) : (b.World,a.World);
            if (edges.TryGetValue(key,out var old))
            {
                bool show=old.Front!=front || front && old.Normal.Dot(normal)<=crease;
                edges[key]=old with { Show=old.Show || show,Boundary=false };
            }
            else
            {
                if (edges.Count>=1_000_000) throw new InvalidDataException("3D edge limit.");
                edges[key]=new(a,b,normal,front,false,true);
            }
        }
    }

    void Intersections(PdfPoint3 a,PdfPoint3 b,PdfPoint3 c)
    {
        Charge(cuts.Length);
        for (int i=0;i<cuts.Length;i++)
        {
            var plane=cuts[i];
            if (!plane.Intersection && !plane.Cap) continue;
            double da=plane.Distance(a),db=plane.Distance(b),dc=plane.Distance(c);
            if ((da>0)==(db>0) && (db>0)==(dc>0)) continue;
            PdfPoint3 p=a,q=b,r=c;
            double u=da,v=db,w=dc;
            if ((da>0)==(db>0)) (p,r,u,w)=(r,p,w,u);
            else if ((da>0)==(dc>0)) (p,q,u,v)=(q,p,v,u);
            var first=p+(q-p)*(u/(u-v));
            var last=p+(r-p)*(u/(u-w));
            if (first==last) continue;
            if (crossings[i].Count>=1_000_000) throw new InvalidDataException("3D section size.");
            crossings[i].Add((first,last));
        }
    }

    // XOR a fan from each section edge to a common point on the plane.
    // The parity rule handles concave loops, disconnected parts and holes.
    void Cap(PdfArtworkCut cut,List<(PdfPoint3 A,PdfPoint3 B)> lines,PdfPoint3 color,double alpha)
    {
        cap??=new byte[width*height];
        capLeft=width;
        capTop=height;
        capRight=capBottom=0;
        capPass=true;
        var pivot=VertexAt(cut.Center);
        foreach (var (a,b) in lines)
            Triangle(pivot,VertexAt(a),VertexAt(b),default,false);
        capPass=false;
        if (capRight<=capLeft || capBottom<=capTop) return;
        Charge((long)(capRight-capLeft)*(capBottom-capTop)*cuts.Length);
        for (int y=capTop;y<capBottom;y++)
            for (int x=capLeft;x<capRight;x++)
            {
                int i=y*width+x;
                if (cap[i]==0) continue;
                cap[i]=0;
                var origin=Unproject(x+.5,y+.5,0);
                var direction=Unproject(x+.5,y+.5,1)-origin;
                double z=-cut.Distance(origin)/cut.Normal.Dot(direction);
                if (!double.IsFinite(z) || z<near || z>projection.Far) continue;
                var p=origin+direction*z;
                if (cuts.Any(c=>c!=cut && !c.Transparent && c.Distance(p)>0)) continue;
                Plot(i,z,color,alpha,true);
            }
    }

    void PlaneSurface(PdfArtworkCut cut,double diameter)
    {
        var u=cut.Normal.Cross(Math.Abs(cut.Normal.X)<.7 ? PdfPoint3.Right : PdfPoint3.Up).Normal*(diameter*.5);
        var v=cut.Normal.Cross(u);
        var a=VertexAt(cut.Center-u-v,PdfPoint3.Right);
        var b=VertexAt(cut.Center+u-v,PdfPoint3.Right);
        var c=VertexAt(cut.Center+u+v,PdfPoint3.Right);
        var d=VertexAt(cut.Center-u+v,PdfPoint3.Right);
        var paint=new Paint(cut.Color,cut.Color,cut.Color,cut.Opacity);
        Triangle(a,b,c,paint,false);
        Triangle(a,c,d,paint,false);
    }
}
