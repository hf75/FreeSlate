namespace FreeSlate.Pdf;

sealed partial class U3dReader
{
    readonly Dictionary<string,Dictionary<string,PdfArtworkKey[]>> motions=[];
    readonly Dictionary<string,List<(string Name,double Offset,double Speed)>> mixers=[];

    void Motion(string name,U3dBits b)
    {
        int count=b.Count(65536);
        double dt=b.Real(),dr=b.Real();
        var tracks=motions[name]=[];
        Charge(count);
        for (int i=0;i<count;i++)
        {
            string target=b.Name();
            int samples=b.Count(1_000_000);
            Charge(12L*samples);
            double dp=b.Real(),ds=b.Real();
            var frames=new PdfArtworkKey[samples];
            double t=0,w=1;
            PdfPoint3 origin=default,q=default,scale=default;
            for (int j=0;j<samples;j++)
            {
                if (j==0 || j==samples-1)
                {
                    bool relative=legacy && j!=0;
                    double time=b.Real();
                    var p=b.Point();
                    double rw=b.Real();
                    var v=b.Point();
                    var s=b.Point();
                    if (legacy && j==0) s+=PdfPoint3.White;
                    if (relative)
                    {
                        t+=time;
                        origin+=p;
                        Rotate(rw,v);
                        scale+=s;
                    }
                    else (t,origin,w,q,scale)=(time,p,rw,v,s);
                }
                else
                {
                    t+=(Number(b,1,1,8)==0 ? dt : -dt)*b.Symbol(2);
                    origin+=Vector(3,dp);
                    var signs=Number(b,5,15,8);
                    double Get(int bit) => dr*b.Symbol(6)*((signs&(2<<bit))==0 ? 1 : -1);
                    var v=new PdfPoint3(Get(0),Get(1),Get(2));
                    Rotate(Math.Sqrt(Math.Max(0,1-v.Dot(v)))*((signs&1)==0 ? 1 : -1),v);
                    scale+=Vector(7,ds);
                }
                double length=Math.Sqrt(q.Dot(q)+w*w);
                if (length==0 || !double.IsFinite(length)) throw new InvalidDataException("Invalid U3D key rotation.");
                q*=1/length;
                w/=length;
                frames[j]=new(t,origin,scale,q.X,q.Y,q.Z,w);
            }
            tracks[target]=frames;
            void Rotate(double r,PdfPoint3 v)
            {
                (w,q)=(w*r-q.Dot(v),v*w+q*r+q.Cross(v));
            }
            PdfPoint3 Vector(int ctx,double step)
            {
                int signs=Number(b,ctx,7,8);
                double Get(int sign) => b.Symbol(ctx+1)*((signs&sign)==0 ? step : -step);
                return new(Get(1),Get(2),Get(4));
            }
        }
    }

    readonly HashSet<string> skeletal=[];

    void Animation(string node,U3dBits b)
    {
        b.Word();
        uint flags=b.Word();
        double scale=b.Real();
        if ((flags&4)==0) skeletal.Add(node);
        int n=b.Count(65536);
        var list=mixers[node]=[];
        for (int i=0;i<n;i++)
        {
            var name=b.Name();
            b.Word();
            double offset=b.Real(),speed=b.Real();
            if (speed*scale!=0) list.Add((name,offset/1000,speed*scale));
        }
    }

    IReadOnlyList<PdfArtworkKey> Frames(string node,string? bone=null)
    {
        if (skeletal.Contains(node)!=(bone!=null)) return [];
        if (!mixers.TryGetValue(node,out var list)) return [];
        var result=new SortedDictionary<double,PdfArtworkKey>();
        double start=0;
        foreach (var (name,offset,speed) in list)
        {
            if (!motions.TryGetValue(name,out var tracks) || tracks.Count==0) continue;
            if (bone!=null && !tracks.ContainsKey(bone)) continue;
            var samples=tracks.GetValueOrDefault(bone ?? node) ?? tracks.Values.First();
            if (samples.Length==0) continue;
            Charge(samples.Length);
            foreach (var key in samples)
            {
                double t=start+offset+(speed>0 ? key.Time : key.Time-samples[^1].Time)/speed;
                result[t]=key with { Time=t };
            }
            start=result.Last().Key;
        }
        return Array.AsReadOnly(result.Values.ToArray());
    }
}
