namespace FreeSlate.Pdf;

// ECMA-363 9.6.1.3. Split, move and append are three distinct phases.
// All local indices are computed against the old adjacency, not against
// partially updated attributes of the same resolution step.
sealed partial class U3dReader
{
    static int Number(U3dBits b,int context,int max,int bits=32)
    {
        uint value=b.Symbol(context,bits);
        return max>=0 && value<=max ? (int)value :
            throw new InvalidDataException($"U3D context {context} value {value} exceeds {max}.");
    }

    static PdfPoint3 Delta(U3dBits b,int sign,int first,double step,bool four=false)
    {
        int mask=Number(b,sign,four ? 15 : 7,8);
        double Read(int bit) => ((mask&(1<<bit))==0 ? step : -step)*b.Symbol(first+bit);
        var p=new PdfPoint3(Read(0),Read(1),Read(2));
        if (four) Read(3);
        return p;
    }

    static List<PdfPoint3> Pool(Geometry g,int field) =>
        field switch { 0=>g.Diffuse,1=>g.Specular,_=>g.Uv };
    static int Channel(Corner c,int field) => field switch
    {
        0=>c.Diffuse,1=>c.Specular,_=>c.Uv!=null && field-2<c.Uv.Length ? c.Uv[field-2] : -1
    };
    static void Set(ref Corner c,int field,int value)
    {
        if (field==0) c.Diffuse=value;
        else if (field==1) c.Specular=value;
        else c.Uv![field-2]=value;
    }
    static bool Used(Layer layer,int field) => field>=2 || (layer.Flags&(1<<field))!=0;

    static PdfPoint3 Mean(IEnumerable<int> indices,List<PdfPoint3> values)
    {
        int n=0;
        PdfPoint3 p=default;
        foreach (var index in indices)
            if (index>=0) { p+=values[index]; n++; }
        return n==0 ? default : p*(1d/n);
    }

    void Refine(U3dBits b,Geometry g)
    {
        b.Word();
        int start=b.Count(g.MaxPositions),end=b.Count(g.MaxPositions);
        if (start!=g.Points.Count || start>end) throw new InvalidDataException("Invalid U3D resolution range.");
        Charge(end);
        var incident=new List<HashSet<int>>(end);
        for (int i=0;i<end;i++) incident.Add([]);
        void Link(int face)
        {
            foreach (var c in g.Faces[face].Corners) incident[c.Position].Add(face);
        }
        for (int i=0;i<g.Faces.Count;i++) Link(i);
        var previous=new int[10,3];
        for (int position=start;position<end;position++)
        {
            int split=position==0 ? Number(b,2,0) : b.Index(position);
            var prior=incident[split].OrderDescending().ToArray();
            Charge(prior.Length);
            var local=new Dictionary<(int,int),int[]>();
            int[] Indices(int at,int field)
            {
                if (local.TryGetValue((at,field),out var values)) return values;
                Charge(incident[at].Count);
                var used=new HashSet<int>();
                foreach (var id in incident[at])
                    foreach (var c in g.Faces[id].Corners)
                        if (c.Position==at && Channel(c,field) is >=0 and int value) used.Add(value);
                return local[(at,field)]=used.OrderDescending().ToArray();
            }

            int[] first=[g.Diffuse.Count,g.Specular.Count,g.Uv.Count];
            for (int field=0;field<3;field++)
            {
                int count=Number(b,3+field,65535,16);
                if (count==0) continue;
                Charge(count);
                var pool=Pool(g,field);
                var baseValue=Mean(Indices(split,field),pool);
                for (int k=0;k<count;k++)
                    pool.Add(baseValue+Delta(b,6+field,field==2 ? 13 : 9,g.Quant[field==2 ? 2 : 3+field],true));
            }

            int added=Number(b,17,g.MaxFaces-g.Faces.Count);
            Charge(3L*added);
            var thirds=new SortedSet<int>();
            var left=new HashSet<int>();
            var right=new HashSet<int>();
            foreach (var id in prior)
                foreach (var c in g.Faces[id].Corners)
                    if (c.Position!=split) thirds.Add(c.Position);
            var addedFaces=new Face[added];
            for (int k=0;k<added;k++)
            {
                int slot=Number(b,1,g.Layers.Length-1);
                int orientation=Number(b,18,2,8);
                int kind=Number(b,19,2,8);
                if (orientation==0 || kind==0) throw new InvalidDataException("Invalid U3D face orientation.");
                int other;
                if (kind==1)
                {
                    int j=Number(b,20,thirds.Count-1);
                    Charge(j);
                    other=thirds.Reverse().ElementAt(j);
                }
                else
                {
                    other=b.Index(position);
                    thirds.Add(other);
                }
                (orientation==1 ? left : right).Add(other);
                var corners=new Corner[]{new(split),new(position),new(other)};
                if (orientation==2) (corners[0],corners[1])=(corners[1],corners[0]);
                addedFaces[k]=new(slot,corners);
            }
            var moves=new List<(int Face,int Index)>();
            var staySet=new HashSet<int>();
            var moveSet=new HashSet<int>();
            foreach (var id in prior)
            {
                var c=g.Faces[id].Corners;
                int j=Array.FindIndex(c,k=>k.Position==split);
                int next=c[(j+1)%3].Position,prev=c[(j+2)%3].Position;
                int predict=legacy ?
                    right.Contains(next) ? 1 : right.Contains(prev) ? 2 : left.Contains(next) ? 2 : left.Contains(prev) ? 1 : 0 :
                    left.Contains(next) || right.Contains(prev) ? 1 :
                    left.Contains(prev) || right.Contains(next) ? 2 : 0;
                if (predict==0)
                {
                    bool m=moveSet.Contains(next) || moveSet.Contains(prev);
                    bool s=staySet.Contains(next) || staySet.Contains(prev);
                    if (legacy ? m||s : m!=s) predict=m ? 3 : 4;
                }
                bool move=Number(b,21+predict,1,8)!=0;
                var set=move ? moveSet : staySet;
                set.Add(next);
                set.Add(prev);
                if (move) moves.Add((id,j));
            }
            var changed=new List<(int Id,int Index,Corner Corner)>();
            foreach (var (id,j) in moves)
            {
                var face=g.Faces[id];
                var layer=g.Layers[face.Material];
                var c=face.Corners[j];
                c.Position=position;
                if (c.Uv!=null) c.Uv=c.Uv.ToArray();
                for (int field=0;field<2+layer.Textures;field++)
                {
                    if (!Used(layer,field)) continue;
                    int fieldId=Math.Min(field,2),ctx=26+5*fieldId;
                    int change=Number(b,ctx,2,8);
                    if (change==2) continue;
                    var pool=Pool(g,field);
                    int type=Number(b,ctx+1,3,8);
                    int value=type switch
                    {
                        1=>first[fieldId]+Number(b,ctx+2,pool.Count-first[fieldId]-1),
                        2=>Local(b,ctx+3,Indices(split,field)),
                        3=>Number(b,ctx+4,pool.Count-1),
                        _=>throw new InvalidDataException("Invalid U3D attribute type.")
                    };
                    Set(ref c,field,value);
                }
                changed.Add((id,j,c));
            }
            foreach (var face in addedFaces)
            {
                var layer=g.Layers[face.Material];
                var corners=face.Corners;
                if (layer.Textures!=0)
                    for (int i=0;i<3;i++) corners[i].Uv=new int[layer.Textures];
                for (int field=0;field<2+layer.Textures;field++)
                {
                    if (!Used(layer,field)) continue;
                    int ctx=field<2 ? 41 : 45;
                    int mask=Number(b,ctx,7,8);
                    for (int i=0;i<3;i++)
                    {
                        int k=i==2 || corners[0].Position==split ? i : 1-i;
                        int value=previous[field,i];
                        if ((mask&(1<<i))==0)
                        {
                            int type=Number(b,ctx+1,3,8);
                            value=type switch
                            {
                                2=>Local(b,ctx+2,Indices(i==2 ? corners[k].Position : split,field)),
                                3=>Number(b,ctx+3,Pool(g,field).Count-1),
                                _=>throw new InvalidDataException("Invalid U3D attribute index type.")
                            };
                        }
                        if ((uint)value>=Pool(g,field).Count) throw new InvalidDataException("Missing U3D attribute.");
                        previous[field,i]=value;
                        Set(ref corners[k],field,value);
                    }
                }
            }

            foreach (var (id,j,c) in changed)
            {
                g.Faces[id].Corners[j]=c;
                incident[split].Remove(id);
                incident[position].Add(id);
            }
            foreach (var face in addedFaces)
            {
                g.Faces.Add(face);
                Link(g.Faces.Count-1);
            }
            var point=position==0 ? default : g.Points[split];
            g.Points.Add(point+Delta(b,49,50,g.Quant[0]));
            if (g.Normals)
            {
                var around=new SortedSet<int>();
                foreach (var id in incident[position])
                    foreach (var c in g.Faces[id].Corners) around.Add(c.Position);
                foreach (var p in around.Reverse()) NormalUpdate(b,g,p,incident[p]);
            }
        }
        static int Local(U3dBits bits,int context,int[] values) => values[Number(bits,context,values.Length-1)];
    }

    void NormalUpdate(U3dBits b,Geometry g,int position,HashSet<int> incident)
    {
        int count=Number(b,53,4096);
        Charge(incident.Count+count);
        if (incident.Count==0 && count==0) return;
        var faces=incident.OrderDescending().ToArray();
        var normals=new List<(PdfPoint3 Normal,int Weight)>();
        foreach (var face in faces)
        {
            var c=g.Faces[face].Corners;
            var a=g.Points[c[0].Position];
            var v=(g.Points[c[1].Position]-a).Cross(g.Points[c[2].Position]-a);
            normals.Add((v.Normal,1));
        }
        if (count==0) throw new InvalidDataException("Empty U3D normal pool.");
        PdfPoint3[] predicted;
        if (legacy)
        {
            // Deployed IFX streams encode a quaternion residual relative to
            // representatives selected by farthest-first traversal.
            Charge((long)count*normals.Count);
            predicted=new PdfPoint3[count];
            var closest=new double[normals.Count];
            Array.Fill(closest,-2);
            int next=0;
            for (int k=0;k<count;k++)
            {
                if (normals.Count==0) break;
                var seed=predicted[k]=normals[next].Normal;
                double best=2;
                for (int j=0;j<closest.Length;j++)
                {
                    closest[j]=Math.Max(closest[j],seed.Dot(normals[j].Normal));
                    if (closest[j]<best) { next=j; best=closest[j]; }
                }
            }
            int[] used=new int[count];
            foreach (var (n,_) in normals)
            {
                int k=0;
                for (int i=1;i<count;i++) if (n.Dot(predicted[i])>n.Dot(predicted[k])) k=i;
                int weight=++used[k];
                predicted[k]=weight==1 ? n : Average(predicted[k],n,1d/weight,true);
            }
        }
        else
        {
            while (normals.Count>count)
            {
                int a=0,d=1;
                double dot=-2;
                Charge(normals.Count*(long)normals.Count/2);
                for (int i=0;i<normals.Count;i++)
                    for (int j=i+1;j<normals.Count;j++)
                    {
                        double cosine=normals[i].Normal.Dot(normals[j].Normal);
                        if (cosine>dot) { dot=cosine; a=i; d=j; }
                    }
                var (v,w)=normals[a];
                var (u,k)=normals[d];
                normals[a]=(Average(v,u,k/(double)(w+k),false),w+k);
                normals.RemoveAt(d);
            }
            predicted=normals.Select(x=>x.Normal).ToArray();
        }
        static PdfPoint3 Average(PdfPoint3 a,PdfPoint3 b,double t,bool shortest)
        {
            double dot=Math.Clamp(a.Dot(b),-1,1);
            if (shortest && dot<0) { b*=-1; dot*=-1; }
            double angle=Math.Acos(dot);
            return (Math.Abs(dot)<.9999999 ? a*Math.Sin((1-t)*angle)+b*Math.Sin(t*angle) :
                a*(1-t)+b*t).Normal;
        }
        int first=g.Directions.Count;
        for (int i=0;i<count;i++)
        {
            var n=i<predicted.Length ? predicted[i] : default;
            if (legacy)
            {
                int signs=Number(b,54,15,8);
                double Q(int k) => g.Quant[1]*b.Symbol(55+k)*((signs&(2<<k))==0 ? 1 : -1);
                var q=new PdfPoint3(Q(0),Q(1),Q(2));
                double w=Math.Sqrt(Math.Max(0,1-q.Dot(q)))*((signs&1)==0 ? 1 : -1);
                g.Directions.Add((n*w+n.Cross(q)).Normal);
            }
            else g.Directions.Add((n+Delta(b,54,55,g.Quant[1])).Normal);
        }
        foreach (var face in faces)
        {
            var c=g.Faces[face].Corners;
            int k=Array.FindIndex(c,p=>p.Position==position);
            c[k].Normal=first+Number(b,58,count-1);
        }
    }
}
