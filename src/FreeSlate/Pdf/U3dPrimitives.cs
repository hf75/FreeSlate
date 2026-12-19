namespace FreeSlate.Pdf;

sealed partial class U3dReader
{
    // 9.6.2, 9.6.3. A line ends at the newest position, but both ends
    // use the new normal pool and each can have distinct attributes.
    void Primitives(U3dBits b,Geometry g)
    {
        b.Word();
        int start=b.Count(g.MaxPositions),end=b.Count(g.MaxPositions);
        if (start!=g.Points.Count || start>end) throw new InvalidDataException("Invalid U3D primitive range.");
        Charge(end);
        var used=new Dictionary<int,List<Corner>>();
        void Link(Corner c)
        {
            if (!used.TryGetValue(c.Position,out var list)) used[c.Position]=list=[];
            list.Add(c);
        }
        foreach (var face in g.Faces) foreach (var c in face.Corners) Link(c);
        for (int p=start;p<end;p++)
        {
            int split=b.Index(Math.Max(1,p));
            g.Points.Add((p==0 ? default : g.Points[split])+Delta(b,49,50,g.Quant[0]));
            int normals=Number(b,53,65536),first=g.Directions.Count;
            var adjacent=used.GetValueOrDefault(split) ?? [];
            Charge(normals+adjacent.Count);
            var mean=Mean(adjacent.Select(c=>c.Normal),g.Directions).Normal;
            for (int j=0;j<normals;j++) g.Directions.Add(mean+Delta(b,54,55,g.Quant[1]));
            int n=Number(b,17,g.MaxFaces-g.Faces.Count);
            Charge(n*2L);
            int added=g.Faces.Count;
            for (int i=0;i<n;i++)
            {
                // The original IFX encoders reuse the point/line count histogram for the material.
                int slot=Number(b,legacy ? 17 : 1,g.Layers.Length-1);
                var layer=g.Layers[slot];
                var vertices=g.Kind==0x36 ? new Corner[]{new(p)} : [new(b.Index(p)),new(p)];
                for (int j=0;j<vertices.Length;j++)
                {
                    ref var c=ref vertices[j];
                    int normal=Number(b,58,Math.Max(normals-1,0));
                    if (normals>0) c.Normal=first+normal;
                    if (layer.Textures!=0) c.Uv=new int[layer.Textures];
                    for (int field=0;field<2+layer.Textures;field++)
                    {
                        if (!Used(layer,field)) continue;
                        var pool=Pool(g,field);
                        int type=Math.Min(2,field);
                        if (Number(b,legacy && type<2 ? 60 : 60+type,3,8)==0)
                        {
                            Charge(adjacent.Count+1);
                            var prediction=Mean(adjacent.Select(a=>Channel(a,field)),pool);
                            pool.Add(prediction+Delta(b,legacy && type<2 ? 54 : 6+type,type==2 ? 13 : 9,g.Quant[type==2 ? 2 : 3+type],true));
                        }
                        if (pool.Count==0) throw new InvalidDataException("Missing U3D primitive attribute.");
                        Set(ref c,field,pool.Count-1);
                    }
                }
                g.Faces.Add(new(slot,vertices));
            }
            for (int i=added;i<g.Faces.Count;i++)
                foreach (var c in g.Faces[i].Corners) Link(c);
        }
    }
}
