namespace FreeSlate.Pdf;

sealed partial class PrcReader
{
    // One status per triangle. Some producers allocate three times the
    // necessary space and pad the remaining entries with zeros.
    List<PdfArtworkMesh> Compressed(PrcBits b)
    {
        b.Bit();
        b.Bit();
        double tolerance=b.Number();
        if (tolerance<=0) throw new InvalidDataException("Invalid PRC quantization.");
        var origin=new PdfPoint3(b.Float(),b.Float(),b.Float());
        var delta=b.Deltas();
        var edges=b.Array(2);
        var faces=b.Indices();
        int total=faces.Length;
        if (total==0 || edges.Length!=total && edges.Length!=total*3 ||
            edges.Take(total).Any(x=>(uint)x>3) || edges.Skip(total).Any(x=>x!=0))
            throw new InvalidDataException("Invalid PRC triangle count.");
        Budget(total*3);
        int faceCount=faces.Max()+1;
        if (faceCount<=0 || faceCount>1_000_000 || faces.Any(x=>x<0))
            throw new InvalidDataException("Invalid PRC face index.");
        bool[] flag=b.Flags(b.Count(total*3));
        int refs=flag.Count(x=>x);
        // The compression flag is implicit here. Older files use a
        // literal array at the three-reference boundary. Only consider
        // this alternative when a packed three-value array cannot be read.
        int checkpoint=b.Position;
        int[] reference;
        try { reference=b.Indices(refs>=3); }
        catch (InvalidDataException) when (refs==3)
        {
            b.Position=checkpoint;
            reference=b.Indices(false);
        }
        if (reference.Length!=refs || delta.Length!=(flag.Length-refs)*3)
            throw new InvalidDataException("Inconsistent PRC point counts.");
        double crease=0;
        bool[] reversed=[];
        NormalMap? stored=null;
        if (b.Bit())
        {
            reversed=b.Flags(total);
            crease=b.Number();
            b.Get(8);
        }
        else
        {
            int width=(int)b.Get(8);
            if (width is <1 or >16) throw new InvalidDataException("Invalid PRC normal precision.");
            var bits=b.Flags(b.Count(32_000_000));
            var angles=b.Array(width,true);
            stored=new(b.Flags(faceCount),bits,angles,width);
        }
        bool[] colored=[];
        int[] colors=[];
        if (b.Bit())
        {
            colored=b.Flags(faceCount);
            colors=b.Array(8);
        }
        bool[] many=b.Bit()?b.Flags(faceCount):[];
        var styles=b.Array(16,true);
        var texture=b.Bit()?null:new UvMap(b,faceCount,total*3);
        if (b.Bit()) b.Array(8);
        var positions=new PdfPoint3[delta.Length/3];
        int vertex=0,read=0,refAt=0;
        int Point(PdfMatrix3 frame)
        {
            if (read>=flag.Length) throw new InvalidDataException("Short PRC point list.");
            if (flag[read++])
            {
                int k=Next(reference,ref refAt);
                if ((uint)k>=vertex) throw new InvalidDataException("PRC forward point reference.");
                return k;
            }
            int offset=vertex*3;
            var p=frame.Origin+frame.X*(tolerance*delta[offset])+
                frame.Y*(tolerance*delta[offset+1])+frame.Z*(tolerance*delta[offset+2]);
            positions[vertex]=p;
            return vertex++;
        }

        static (int,int) Pair(int a,int b) => a<b?(a,b):(b,a);
        Stack<(int A,int B,int Other)> pending=[];
        HashSet<(int,int)> boundary=[];
        PdfPoint3[] p=new PdfPoint3[total*3];
        PdfPoint3[] n=stored==null ? [] : new PdfPoint3[p.Length];
        int[] indices=new int[p.Length];
        int[] ids=stored==null?new int[p.Length]:[];
        PdfPoint3[] uv=texture==null?[]:new PdfPoint3[p.Length];
        int channels=0, component=0;
        if (colored.Length!=0)
        {
            int entries=faces.Count(f=>colored[f])*3;
            if (entries==0 || colors.Length%entries!=0 || (channels=colors.Length/entries) is not (3 or 4))
                throw new InvalidDataException("Invalid PRC colour data.");
        }
        PdfPoint3[] rgb=channels!=0 ? new PdfPoint3[p.Length] : [];
        double[] alpha=channels==4 ? new double[p.Length] : [];
        for (int i=0;i<total;i++)
        {
            int face=faces[i];
            int a,c,d;
            while (pending.TryPeek(out var top) && !boundary.Contains(Pair(top.A,top.B)))
                pending.Pop();
            if (pending.TryPop(out var enter))
            {
                (a,c)=Pair(enter.A,enter.B);
                d=Point(Apex(positions[a],positions[c],positions[enter.Other]));
            }
            else
            {
                a=Point(PdfMatrix3.Identity with { Origin=origin });
                c=Point(PdfMatrix3.Identity with { Origin=positions[a] });
                (a,c)=Pair(a,c);
                d=Point(PdfMatrix3.Identity with { Origin=(positions[a]+positions[c])*.5 });
            }
            int j=i*3;
            p[j]=positions[a];
            p[j+1]=positions[c];
            p[j+2]=positions[d];
            if (texture!=null)
            {
                uv[j]=texture.Read(face,a);
                uv[j+1]=texture.Read(face,c);
                uv[j+2]=texture.Read(face,d);
            }
            bool flip;
            if (stored!=null)
            {
                var frame=NormalFrame(p[j],p[j+1],p[j+2]);
                n[j]=stored.Read(face,a,frame);
                n[j+1]=stored.Read(face,c,frame);
                n[j+2]=stored.Read(face,d,frame);
                var normal=(p[j+2]-(p[j]+p[j+1])*.5).Cross(p[j+1]-p[j]);
                flip=normal.Dot(n[j])<0;
            }
            else
            {
                ids[j]=a; ids[j+1]=c; ids[j+2]=d;
                flip=reversed[i];
            }
            if (channels>0)
            {
                for (int k=j;k<j+3;k++)
                {
                    rgb[k]=colored[face]?new(colors[component++]/255d,colors[component++]/255d,colors[component++]/255d):DefaultColor;
                    if (channels==4) alpha[k]=colored[face]?colors[component++]/255d:1;
                }
            }
            indices[j]=flip?j:j+1;
            indices[j+1]=flip?j+1:j;
            indices[j+2]=j+2;
            void Edge(int u,int v,int opposite,bool visit)
            {
                var key=Pair(u,v);
                if (!boundary.Remove(key) && visit)
                {
                    boundary.Add(key);
                    pending.Push((u,v,opposite));
                }
            }
            boundary.Remove(Pair(a,c));
            if (flip) (a,c)=(c,a);
            Edge(c,d,a,(edges[i]&1)!=0);
            Edge(a,d,c,(edges[i]&2)!=0);
        }
        if (read!=flag.Length || refAt!=reference.Length || vertex!=positions.Length)
            throw new InvalidDataException("Unused PRC geometry.");
        stored?.End();
        texture?.End();
        List<PdfArtworkMesh> meshes=[new(p,indices,DefaultColor) { Normals=n, Colors=rgb, Alpha=alpha, TexCoords=uv }];
        if (stored==null) Smooth(meshes,[ids],crease);
        triangleFaces[meshes]=faces;
        if (styles.Length!=0)
        {
            int[] map=new int[faceCount];
            int[] order=new int[faceCount];
            foreach (int i in faces) order[i]++;
            int start=0;
            for (int i=0;i<faceCount;i++)
            {
                map[i]=start;
                if (order[i]==0 && styles.Length!=faceCount) continue;
                start+=many.Length>0 && many[i]?order[i]:1;
            }
            if (start==styles.Length)
            {
                int[] paint=new int[total];
                for (int i=0;i<total;i++)
                {
                    int f=faces[i];
                    paint[i]=styles[map[f]];
                    if (many.Length>0 && many[f]) map[f]++;
                }
                triangleStyles[meshes]=paint;
            }
            else warnings.Add("Unsupported PRC style array.");
        }
        return meshes;
    }
}
