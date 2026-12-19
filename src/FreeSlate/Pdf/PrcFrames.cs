namespace FreeSlate.Pdf;

sealed partial class PrcReader
{
    // PRC's working positions are doubles. Length alone rounds the sum of
    // squares before taking the square root. A different rounding of an
    // almost collinear triangle can select a different traversal branch.
    static PdfPoint3 Unit(PdfPoint3 v)
    {
        double squared=(float)v.Dot(v);
        if (!double.IsFinite(squared)) throw new InvalidDataException("Invalid PRC frame.");
        if (squared<1.4210854715202004e-14) return default;
        double n=squared;
        for (int i=0;i<100;i++)
        {
            double next=.5*(n+squared/n);
            if (next==n) break;
            n=next;
        }
        return new(v.X/n,v.Y/n,v.Z/n);
    }

    static PdfPoint3 Orthogonal(PdfPoint3 axis)
    {
        var x=Unit(axis);
        var z=Unit(x.Cross(new(0,1,0)));
        return z==default ? Unit(x.Cross(new(1,0,0))) : z;
    }

    static PdfMatrix3 Apex(PdfPoint3 a,PdfPoint3 b,PdfPoint3 opposite)
    {
        var origin=(a+b)*.5;
        var x=Unit(a-b);
        var z=Unit((opposite-origin).Cross(x));
        if (z==default) z=Orthogonal(x);
        var y=Unit(z.Cross(x));
        if (y.Dot(origin-opposite)>0)
        {
            y*=-1;
            z*=-1;
        }
        return new(x,y,z,origin);
    }

    static (PdfPoint3 X,PdfPoint3 Z) NormalFrame(PdfPoint3 a,PdfPoint3 b,PdfPoint3 c)
    {
        var u=Unit(b-a);
        var v=Unit(c-a);
        var w=Unit(c-b);
        static double Score(PdfPoint3 a,PdfPoint3 b)
        {
            // Comparing the absolute dot products directly loses ties on
            // symmetric faces. Choose the closest angle after rounding.
            double dot=Unit(a).Dot(Unit(b));
            return Math.Abs(dot)>1-1e-12 ? Math.PI/2 : Math.Abs(Math.Acos(dot)-Math.PI/2);
        }
        double x=Score(u,v),y=Score(u*-1,w),z=Score(v,w);
        (PdfPoint3 axis,PdfPoint3 normal)=x<y && x<z ? (u,u.Cross(v)) :
            y<z ? (w,u.Cross(w)) : (v*-1,v.Cross(w));
        normal=Unit(normal);
        return (axis,normal==default ? Orthogonal(axis) : normal);
    }

    // Recalculate along shared topological edges. Vertex aliases with the
    // same XYZ are not necessarily joined. Duplicating the output corners
    // keeps hard edges and per-face attributes separate. The sorted edge
    // list bounds the work at non-manifold vertices to O(N log N).
    static void Smooth(List<PdfArtworkMesh> meshes,List<int[]> identities,double crease)
    {
        int count=meshes.Sum(m=>m.Indices.Count);
        if (count==0) return;
        if (count>4_000_000) throw new InvalidDataException("PRC corner count limit.");
        var ids=new int[count];
        var sets=new int[count];
        var edge=new int[count];
        var areas=new PdfPoint3[count/3];
        int offset=0;
        for (int k=0;k<meshes.Count;k++)
        {
            var mesh=meshes[k];
            var p=mesh.Positions;
            var t=mesh.Indices;
            for (int j=0;j<t.Count;j++)
            {
                ids[offset+j]=identities[k][t[j]];
                edge[offset+j]=offset+j;
                if (j%3!=0) continue;
                PdfPoint3 a=p[t[j]],b=p[t[j+1]],c=p[t[j+2]];
                areas[(offset+j)/3]=(b-a).Cross(c-a);
            }
            offset+=t.Count;
        }
        static int Following(int i) => i%3==2 ? i-2 : i+1;
        ulong Key(int i)
        {
            int a=ids[i], b=ids[Following(i)];
            return ((ulong)(uint)Math.Min(a,b)<<32)|(uint)Math.Max(a,b);
        }
        int Root(int a)
        {
            while (sets[a]>=0)
            {
                int next=sets[a];
                if (sets[next]>=0) sets[a]=sets[next];
                a=next;
            }
            return a;
        }
        void Join(int a,int b)
        {
            a=Root(a); b=Root(b);
            if (a==b) return;
            if (sets[a]<sets[b]) (a,b)=(b,a);
            sets[b]+=sets[a];
            sets[a]=b;
        }
        Array.Fill(sets,-1);
        Array.Sort(edge,(a,b)=>Key(a).CompareTo(Key(b)));
        double limit=Math.Cos(Math.Clamp(crease,0,180)*Math.PI/180);
        for (int i=0;i<edge.Length;)
        {
            int start=i++;
            ulong key=Key(edge[start]);
            while (i<edge.Length && Key(edge[i])==key) i++;
            if (i-start!=2) continue;
            int a=edge[start], b=edge[start+1];
            if (ids[a]!=ids[Following(b)] || ids[b]!=ids[Following(a)]) continue;
            PdfPoint3 u=areas[a/3].Normal, v=areas[b/3].Normal;
            if (u==default || v==default || u.Dot(v)<=limit) continue;
            Join(a,Following(b));
            Join(Following(a),b);
        }
        var sums=new PdfPoint3[count];
        for (int i=0;i<count;i++) sums[Root(i)]+=areas[i/3];
        offset=0;
        for (int k=0;k<meshes.Count;k++)
        {
            var m=meshes[k];
            var t=m.Indices;
            T[] Copy<T>(IReadOnlyList<T> src) => src.Count==0 ? [] : t.Select(i=>src[i]).ToArray();
            var normals=new PdfPoint3[t.Count];
            for (int i=0;i<t.Count;i++) normals[i]=sums[Root(offset++)].Normal;
            meshes[k]=m with { Normals=normals, Positions=Copy(m.Positions),
                Indices=Enumerable.Range(0,t.Count).ToArray(), Alpha=Copy(m.Alpha),
                Colors=Copy(m.Colors), TexCoords=Copy(m.TexCoords) };
        }
    }

    sealed class NormalMap(bool[] planar,bool[] bits,int[] angles,int width)
    {
        int position,number;
        readonly Dictionary<int,List<PdfPoint3>> local=[];
        readonly HashSet<int> shared=[];
        readonly Dictionary<int,PdfPoint3> planes=[];
        bool NextBit() => position<bits.Length ? bits[position++] :
            throw new InvalidDataException("Missing PRC normal flag.");
        double Angle()
        {
            int scale=(1<<width)-1;
            if (number>=angles.Length || (uint)angles[number]>scale)
                throw new InvalidDataException("Invalid PRC normal angle.");
            return angles[number++]*(Math.PI/2)/scale;
        }
        internal PdfPoint3 Read(int face,int v,(PdfPoint3 X,PdfPoint3 Z) frame)
        {
            if (planes.TryGetValue(face,out var known)) return known;
            bool reuse=false;
            int index=0;
            if (!local.TryGetValue(v,out var normals))
            {
                if (!NextBit()) shared.Add(v);
                local[v]=normals=[];
            }
            else if (shared.Contains(v)) reuse=true;
            else if (NextBit())
            {
                reuse=true;
                // PRC normal indices grow by a bit for each pair of
                // stored normals after the first two (LSB first). At six
                // normals this takes four bits, unlike a binary array index.
                int count=normals.Count<=2 ? 1 : 1+normals.Count/2;
                if (count>bits.Length-position) throw new InvalidDataException("Short PRC normal reference.");
                for (int j=0;j<count;j++)
                    if (NextBit())
                    {
                        if (j>=31) throw new InvalidDataException("Long PRC normal reference.");
                        index|=1<<j;
                    }
                if (index>=normals.Count) throw new InvalidDataException("Invalid PRC normal reference.");
            }
            PdfPoint3 n;
            if (reuse) n=normals[normals.Count-1-index];
            else
            {
                var x=frame.X;
                var z=NextBit() ? frame.Z*-1 : frame.Z;
                var y=Unit(z.Cross(x));
                if (NextBit()) x*=-1;
                if (NextBit()) y*=-1;
                var (st,ct)=Math.SinCos(Angle());
                var (sp,cp)=Math.SinCos(Angle());
                n=x*(ct*cp)+y*(st*cp)+z*sp;
                normals.Add(n);
            }
            if (planar[face]) planes.Add(face,n);
            return n;
        }
        internal void End()
        {
            if (position!=bits.Length || number!=angles.Length)
                throw new InvalidDataException("Unused PRC normal data.");
        }
    }
}
