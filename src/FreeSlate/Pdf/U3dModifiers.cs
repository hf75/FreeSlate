namespace FreeSlate.Pdf;

sealed partial class U3dReader
{
    sealed record Bone(string Name,int Parent,double Length,PdfMatrix3 Rest);
    readonly record struct Weight(int Joint,double Value);
    sealed record Division(uint Flags,int Depth,double Tension,double Error);
    readonly Dictionary<string,Division> divisions=[];
    readonly Dictionary<string,Weight[][]> skin=[];

    Bone[] Skeleton(U3dBits b)
    {
        int n=b.Count(16384);
        Charge(n*10L);
        var bones=new Bone[n];
        var names=new Dictionary<string,int>();
        for (int i=0;i<n;i++)
        {
            string name=b.Name(),parent=b.Name();
            int id=parent=="" ? -1 : names.GetValueOrDefault(parent,-2);
            if (id==-2 || !names.TryAdd(name,i)) throw new InvalidDataException("Invalid U3D skeleton hierarchy.");
            uint mask=b.Word();
            double length=b.Real();
            var position=b.Point();
            double w=b.Real();
            var q=b.Point();
            if ((mask&1)!=0) b.Bytes(8);
            if ((mask&2)!=0) b.Bytes(32);
            b.Bytes(24); // IK constraints do not alter authored key frames.
            if (id>=0) position+=PdfPoint3.Right*bones[id].Length;
            PdfArtworkPart part=new(name,null,PdfMatrix3.Identity,[])
                { Frames=[new(0,position,PdfPoint3.White,q.X,q.Y,q.Z,w)] };
            bones[i]=new(name,id,length,part.At(0));
        }
        return bones;
    }

    void Weights(string name,U3dBits b)
    {
        b.Word(); b.Word();
        double unit=b.Real();
        int n=b.Count();
        Charge(n);
        var data=skin[name]=new Weight[n][];
        for (int i=0;i<n;i++)
        {
            int count=Number(b,1,256);
            Charge(count);
            var row=data[i]=new Weight[count];
            for (int j=0;j<count;j++) row[j]=new(Number(b,2,16383),1);
            double sum=0;
            for (int j=0;j<count;j++)
            {
                double weight=j+1==count ? 1-sum : unit*b.Symbol(3);
                row[j]=row[j] with { Value=weight };
                sum+=weight;
            }
        }
    }

    PdfArtworkMesh Modify(PdfArtworkMesh mesh,string node,int[] positions,Bone[] bones)
    {
        if (divisions.TryGetValue(node,out var division) && mesh.Stride!=3) division=null;
        if (!skin.TryGetValue(node,out var weights) || bones.Length==0 || !skeletal.Contains(node))
            return division==null ? mesh : mesh with { Modifier=(_,size)=>Subdivide(mesh,division,size) };
        if (positions.Any(p=>p>=weights.Length || weights[p].Any(w=>w.Joint>=bones.Length)))
            throw new InvalidDataException("Invalid U3D vertex weights.");
        var tracks=new PdfArtworkPart[bones.Length];
        var rest=new PdfMatrix3[bones.Length];
        var bind=new PdfMatrix3[bones.Length];
        double first=double.PositiveInfinity,last=double.NegativeInfinity;
        for (int i=0;i<bones.Length;i++)
        {
            var bone=bones[i];
            rest[i]=bone.Parent<0 ? bone.Rest : bone.Rest.Then(rest[bone.Parent]);
            bind[i]=rest[i].Inverse();
            var frames=Frames(node,bone.Name);
            tracks[i]=new(bone.Name,null,PdfMatrix3.Identity,[]) { Frames=frames };
            if (frames.Count>0)
            {
                first=Math.Min(first,frames[0].Time);
                last=Math.Max(last,frames[^1].Time);
            }
        }
        PdfArtworkMesh Skin(double time,double size)
        {
            var actual=new PdfMatrix3[bones.Length];
            var delta=new PdfMatrix3[bones.Length];
            for (int i=0;i<bones.Length;i++)
            {
                var joint=bones[i];
                var matrix=tracks[i].At(time).Then(joint.Rest);
                actual[i]=joint.Parent<0 ? matrix : matrix.Then(actual[joint.Parent]);
                delta[i]=bind[i].Then(actual[i]);
            }
            var xyz=new PdfPoint3[mesh.Positions.Count];
            var normals=new PdfPoint3[mesh.Normals.Count];
            for (int i=0;i<positions.Length;i++)
            {
                var values=weights[positions[i]];
                if (values.Length==0)
                {
                    xyz[i]=mesh.Positions[i];
                    if (i<normals.Length) normals[i]=mesh.Normals[i];
                    continue;
                }
                foreach (var value in values)
                {
                    var matrix=delta[value.Joint];
                    xyz[i]+=matrix.Point(mesh.Positions[i])*value.Value;
                    if (i<normals.Length) normals[i]+=matrix.Vector(mesh.Normals[i])*value.Value;
                }
                if (i<normals.Length) normals[i]=normals[i].Normal;
            }
            var deformed=mesh with { Positions=Array.AsReadOnly(xyz),Normals=Array.AsReadOnly(normals) };
            return division==null ? deformed : Subdivide(deformed,division,size);
        }
        return mesh with { Modifier=Skin,Range=last>=first ? (first,last) : null };
    }

    // Share each edge midpoint. For adaptive subdivision stop the whole
    // level when every projected edge is flat within the error tolerance.
    // This leaves no cracks between adjacent faces.
    static PdfArtworkMesh Subdivide(PdfArtworkMesh mesh,Division division,double size)
    {
        for (int level=0;level<division.Depth;level++)
        {
            if (mesh.Indices.Count>750000 || mesh.Positions.Count>1000000)
                throw new InvalidDataException("U3D subdivision limit.");
            var vertices=mesh.Positions.ToList();
            var normals=mesh.Normals.ToList();
            var colors=mesh.Colors.ToList();
            var coords=mesh.TexCoords.ToList();
            var alpha=mesh.Alpha.ToList();
            var data=mesh.Layers.Select(t=>t.Coordinates.ToList()).ToArray();
            var midpoints=new Dictionary<(int,int),int>();
            var result=new List<int>(mesh.Indices.Count*4);
            double maximum=0;
            int Mid(int a,int b)
            {
                if (a>b) (a,b)=(b,a);
                if (midpoints.TryGetValue((a,b),out int id)) return id;
                var mid=(vertices[a]+vertices[b])*.5;
                if (normals.Count>0)
                {
                    var v=vertices[b]-vertices[a];
                    var offset=(normals[b]*normals[b].Dot(v)-normals[a]*normals[a].Dot(v))*
                        (.125*Math.Clamp(division.Tension,0,1));
                    mid+=offset;
                    maximum=Math.Max(maximum,offset.Length*size);
                    normals.Add((normals[a]+normals[b]).Normal);
                }
                id=vertices.Count;
                midpoints.Add((a,b),id);
                vertices.Add(mid);
                if (colors.Count>0) colors.Add((colors[a]+colors[b])*.5);
                if (coords.Count>0) coords.Add((coords[a]+coords[b])*.5);
                if (alpha.Count>0) alpha.Add((alpha[a]+alpha[b])*.5);
                foreach (var list in data) list.Add((list[a]+list[b])*.5);
                return id;
            }
            for (int j=0;j<mesh.Indices.Count;j+=3)
            {
                int a=mesh.Indices[j],b=mesh.Indices[j+1],c=mesh.Indices[j+2];
                int x=Mid(a,b),y=Mid(b,c),z=Mid(c,a);
                result.AddRange([a,x,z, x,b,y, z,y,c, x,y,z]);
            }
            if ((division.Flags&2)!=0 && maximum<=division.Error) break;
            mesh=mesh with
            {
                Positions=vertices.AsReadOnly(),Normals=normals.AsReadOnly(),Indices=result.AsReadOnly(),
                Colors=colors.AsReadOnly(),TexCoords=coords.AsReadOnly(),Alpha=alpha.AsReadOnly(),
                Layers=Array.AsReadOnly(mesh.Layers.Select((layer,i)=>layer with { Coordinates=data[i].AsReadOnly() }).ToArray())
            };
        }
        return mesh;
    }
}
