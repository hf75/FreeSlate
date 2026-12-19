namespace FreeSlate.Pdf;

sealed partial class U3dReader
{
    readonly record struct Layer(int Flags,int Textures,int Source);
    sealed class Geometry(int kind,bool normals,int limit,int vertices,Layer[] layers,double[] quant)
    {
        public readonly int Kind=kind, MaxFaces=limit, MaxPositions=vertices;
        public readonly bool Normals=normals;
        public readonly Layer[] Layers=layers;
        public readonly double[] Quant=quant;
        public readonly List<PdfPoint3> Points=[], Directions=[], Diffuse=[], Specular=[], Uv=[];
        public readonly List<Face> Faces=[];
        public Bone[] Bones=[];
    }
    sealed record Face(int Material,Corner[] Corners);
    struct Corner(int position)
    {
        public int Position=position, Normal=-1, Diffuse=-1, Specular=-1;
        public int[]? Uv;
    }

    Geometry Declaration(U3dBits b,int kind)
    {
        b.Word();
        uint flags=b.Word();
        int limit=b.Count(),vertices=b.Count(),normals=b.Count(12_000_000);
        b.Word(); b.Word(); b.Word();
        var layers=new Layer[b.Count(65536)];
        Charge(layers.Length+1);
        for (int i=0;i<layers.Length;i++)
        {
            int attributes=b.Count(3),depth=b.Count(8);
            for (int t=0;t<depth;t++) b.Count(4);
            layers[i]=new(attributes,depth,b.Count());
        }
        if (kind==0x31) { b.Count(); b.Count(); }
        b.Bytes(12);
        double[] quant=[b.Real(),b.Real(),b.Real(),b.Real(),b.Real()];
        b.Bytes(12);
        return new(kind,kind==0x31 ? (flags&1)==0 : normals!=0,limit,vertices,layers,quant)
        { Bones=b.Remaining>=4 ? Skeleton(b) : [] };
    }

    void Base(U3dBits b,Geometry g)
    {
        if (g.Kind!=0x31 || g.Points.Count!=0) throw new InvalidDataException("Unexpected base mesh.");
        b.Word();
        int faces=b.Count(g.MaxFaces), positions=b.Count(g.MaxPositions), normals=b.Count(12_000_000);
        int diffuse=b.Count(),specular=b.Count(),tex=b.Count();
        Charge(1L*faces*3+positions+normals+diffuse+specular+tex);
        if ((positions+(long)normals)*12+(diffuse+specular+(long)tex)*16>b.Remaining)
            throw new InvalidDataException("Short U3D base mesh.");
        for (int i=0;i<positions;i++) g.Points.Add(b.Point());
        for (int i=0;i<normals;i++) g.Directions.Add(b.Point());
        for (int i=0;i<diffuse;i++) g.Diffuse.Add(b.Quad());
        for (int i=0;i<specular;i++) g.Specular.Add(b.Quad());
        for (int i=0;i<tex;i++) g.Uv.Add(b.Quad());
        for (int i=0;i<faces;i++)
        {
            int material=(int)b.Symbol(1);
            if ((uint)material>=g.Layers.Length) throw new InvalidDataException("Unknown U3D shading ID.");
            var layer=g.Layers[material];
            var corners=new Corner[3];
            for (int j=0;j<3;j++)
            {
                var c=new Corner(b.Index(positions));
                if (g.Normals) c.Normal=b.Index(normals);
                if ((layer.Flags&1)!=0) c.Diffuse=b.Index(diffuse);
                if ((layer.Flags&2)!=0) c.Specular=b.Index(specular);
                if (layer.Textures!=0)
                {
                    c.Uv=new int[layer.Textures];
                    for (int k=0;k<c.Uv.Length;k++) c.Uv[k]=b.Index(tex);
                }
                corners[j]=c;
            }
            g.Faces.Add(new(material,corners));
        }
    }

    void Meshes(Geometry g,string[]? uses,int sides,string node,List<PdfArtworkMesh> meshes)
    {
        int stride=g.Kind==0x31 ? 3 : g.Kind==0x36 ? 1 : 2;
        Charge(g.Faces.Count*(long)stride+1);
        foreach (var group in g.Faces.GroupBy(f=>f.Material))
        {
            var layer=g.Layers[group.Key];
            var id=uses?.ElementAtOrDefault(layer.Source) ?? uses?.ElementAtOrDefault(group.Key) ?? "";
            var shader=shaders.GetValueOrDefault(id);
            var material=materials.GetValueOrDefault(shader?.Material ?? id) ??
                new Material(PdfPoint3.White*.75,default,1);
            var xyz=new List<PdfPoint3>();
            var positions=new List<int>();
            var rgb=new List<PdfPoint3>();
            var normals=new List<PdfPoint3>();
            var uv=Enumerable.Range(0,layer.Textures).Select(_=>new List<PdfPoint3>()).ToArray();
            var indices=new List<int>();
            var unique=new Dictionary<(int P,int N,int C,int T),int>();
            foreach (var element in group)
                foreach (var c in element.Corners)
                {
                    int t=c.Uv is {Length:>0} ? c.Uv[0] : -1;
                    var key=(c.Position,c.Normal,c.Diffuse,t);
                    if (!unique.TryGetValue(key,out int index) || layer.Textures>1)
                    {
                        index=xyz.Count;
                        unique[key]=index;
                        positions.Add(c.Position);
                        xyz.Add(g.Points[c.Position]);
                        if (c.Normal>=0) normals.Add(g.Directions[c.Normal].Normal);
                        if (c.Diffuse>=0 && ((shader?.Flags ?? 4)&4)!=0) rgb.Add(g.Diffuse[c.Diffuse]);
                        if (t>=0) for (int j=0;j<uv.Length;j++) uv[j].Add(g.Uv[c.Uv![j]]);
                    }
                    indices.Add(index);
                }
            var mesh=new PdfArtworkMesh(xyz.AsReadOnly(),indices.AsReadOnly(),material.Diffuse,material.Opacity,stride)
            {
                Sides=sides, Emissive=material.Emissive,
                Colors=rgb.Count==xyz.Count ? rgb.AsReadOnly() : [],
                Normals=normals.Count==xyz.Count ? normals.AsReadOnly() : [],
                TexCoords=uv.Length>0 && uv[0].Count==xyz.Count ? uv[0].AsReadOnly() : [],
                Layers=Layers(shader,xyz,uv), Lit=((shader?.Flags ?? 1)&1)!=0
            };
            meshes.Add(Modify(mesh,node,positions.ToArray(),g.Bones));
        }
    }
}
