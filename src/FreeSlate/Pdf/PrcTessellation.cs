namespace FreeSlate.Pdf;

sealed partial class PrcReader
{
    static int Next(int[] values,ref int i)
    {
        if ((uint)i>=values.Length) throw new InvalidDataException("Short PRC index array.");
        return values[i++];
    }

    static (PdfPoint3[] Colors,double[] Alpha) Colors(PrcBits b,int n,bool? hasAlpha=null)
    {
        bool rgba=hasAlpha??b.Bit();
        if (b.Bit()) throw new NotSupportedException("Reserved PRC colour compression.");
        var colors=new PdfPoint3[n];
        double[] alpha=rgba ? new double[n] : [];
        for (int i=0;i<n;i++)
        {
            if (i==0 || !b.Bit())
            {
                colors[i]=new(b.Get(8)/255d,b.Get(8)/255d,b.Get(8)/255d);
                if (rgba) alpha[i]=b.Get(8)/255d;
            }
            else
            {
                colors[i]=colors[i-1];
                if (rgba) alpha[i]=alpha[i-1];
            }
        }
        return (colors,alpha);
    }

    List<PdfArtworkMesh> Wires(PrcBits b)
    {
        b.Bit();
        var p=Points(b);
        int[] wires=b.Integers();
        List<PdfPoint3> path=[];
        List<int> segments=[];
        for (int i=0;i<wires.Length;)
        {
            int header=Next(wires,ref i);
            int count=header&0x0FFFFFFF;
            bool closed=(header&0x10000000)!=0, continuous=(header&0x20000000)!=0;
            if (count==0 || count>wires.Length-i || (header>>30)!=0)
                throw new InvalidDataException("Invalid PRC wire run.");
            Budget(count+(closed?1:0));
            int start=path.Count;
            for (int j=0;j<count+(closed?1:0);j++)
            {
                var point=j==count ? path[start] : At(p,Next(wires,ref i));
                if (path.Count>0 && (j!=0 || continuous))
                {
                    segments.Add(path.Count-1);
                    segments.Add(path.Count);
                }
                path.Add(point);
            }
        }
        PdfPoint3[] color=[];
        double[] alpha=[];
        if (b.Bit())
        {
            bool rgba=b.Bit(), segment=b.Bit();
            // The segment/vertex selector is specific to standalone wires.
            (color,alpha)=Colors(b,segment?segments.Count/2:path.Count,rgba);
            if (segment)
            {
                path=segments.Select(k=>path[k]).ToList();
                segments=Enumerable.Range(0,path.Count).ToList();
                color=color.SelectMany(c=>new[]{c,c}).ToArray();
                alpha=alpha.SelectMany(a=>new[]{a,a}).ToArray();
            }
        }
        if (segments.Count==0) return [];
        return [new(path,segments,new(.18,.18,.18),1,2) { Colors=color, Alpha=alpha, Lit=false }];
    }

    // Offsets address scalar coordinates, not triples. Texture coordinates
    // are pairs. A shared point may have several normals, colours or UVs.
    List<PdfArtworkMesh> Faces(PrcBits b)
    {
        b.Bit();
        var points=Points(b);
        b.Bit();
        b.Bit();
        bool recalc=b.Bit();
        double crease=0;
        if (recalc) { b.Get(8); crease=b.Number(); }
        var normals=Points(b);
        var wires=b.Integers();
        var triangles=b.Integers();
        int faces=b.Count(250000);
        List<PdfArtworkMesh> result=[];
        List<int[]> identities=[];
        List<int> paints=[];
        List<(int Mesh,int[] Indices)> texture=[];
        for (int f=0;f<faces;f++)
        {
            b.Expect(174);
            int[] styles=b.Integers();
            int wireStart=b.Count(wires.Length);
            int[] wireSizes=b.Integers();
            foreach (int size in wireSizes)
            {
                int count=size&0x3FFF;
                if (count>wires.Length-wireStart) throw new InvalidDataException("Short PRC contour.");
                for (int j=0;j<count;j++) At(points,wires[wireStart++]);
            }
            uint mask=b.UInt();
            int index=b.Count(triangles.Length);
            var sizes=b.Integers();
            int maps=b.Count(64);
            if ((mask&~0xEEEEu)!=0) throw new NotSupportedException("Unknown PRC primitive.");
            List<int> uv=[], ids=[];
            List<PdfPoint3> p=[], n=[];
            List<int> indices=[];
            int cursor=0;
            for (int bit=1;bit<16;bit++)
            {
                if ((mask&(1u<<bit))==0) continue;
                int type=bit&3;
                int count=Next(sizes,ref cursor);
                bool one=(bit&4)!=0;
                bool textured=bit>=8;
                if (count>vertices || textured && maps==0)
                    throw new InvalidDataException("Invalid PRC face count or texture.");
                for (int i=0;i<count;i++)
                {
                    int run=type==1 ? 3 : Next(sizes,ref cursor);
                    bool single=one && (type==1 || (run&0x40000000)!=0);
                    run&=0x3FFFFFFF;
                    if (run<3) throw new InvalidDataException("Short PRC primitive.");
                    Budget(run);
                    int start=p.Count;
                    PdfPoint3 normal=default;
                    for (int j=0;j<run;j++)
                    {
                        if (!recalc)
                        {
                            if (!single || j==0) normal=At(normals,Next(triangles,ref index));
                            n.Add(normal);
                        }
                        if (textured)
                        {
                            uv.Add(Next(triangles,ref index));
                            for (int m=1;m<maps;m++) Next(triangles,ref index);
                        }
                        else uv.Add(-1);
                        int point=Next(triangles,ref index);
                        p.Add(At(points,point));
                        if (recalc) ids.Add(point);
                        if (j<2) continue;
                        int a=type==2?start:start+j-2, c=start+j-1;
                        if (type==3 && j%2==1) (a,c)=(c,a);
                        indices.Add(a);
                        indices.Add(c);
                        indices.Add(start+j);
                    }
                }
            }
            if (cursor!=sizes.Length) throw new InvalidDataException("Unused PRC face sizes.");
            PdfPoint3[] colors=[];
            double[] alpha=[];
            if (b.Bit()) (colors,alpha)=Colors(b,p.Count);
            if (styles.Length>0) b.UInt();
            if (indices.Count==0) continue;
            if (uv.Any(u=>u>=0)) texture.Add((result.Count,uv.ToArray()));
            if (recalc) identities.Add(ids.ToArray());
            paints.Add(styles.FirstOrDefault());
            result.Add(new(p,indices,colors.Length==0?DefaultColor:new(1,1,1))
            {
                Colors=colors, Alpha=alpha, Normals=n
            });
        }
        var tex=Points(b,2);
        foreach (var (mesh,offsets) in texture)
        {
            var coordinates=offsets.Select(u=>u<0?default:At(tex,u,2)).ToArray();
            result[mesh]=result[mesh] with { TexCoords=coordinates };
        }
        if (recalc) Smooth(result,identities,crease);
        faceStyles[result]=paints.ToArray();
        return result;
    }
}
