namespace FreeSlate.Pdf;

// Optional display fallback for PRC parts which contain analytic curves,
// surfaces or control nets but no precomputed tessellation. Keep the
// representation item's coordinate system and material in the assembly.
sealed partial class PrcReader
{
    static int Small(PrcBits b) => checked((int)b.Get((int)b.Get(5)));

    static Net CompressedNet(PrcBits b,double tolerance)
    {
        int du=(int)b.Get(5),dv=(int)b.Get(5);
        if (du is 0 or >16 || dv is 0 or >16) throw new InvalidDataException("Invalid PRC spline degree.");
        void Multiplicity(int degree)
        {
            if (b.Get(16)!=2) throw new NotSupportedException("Multiple compressed PRC spline spans.");
            int width=32-System.Numerics.BitOperations.LeadingZeroCount((uint)degree+1);
            if (b.Bit() || b.Get(width)!=degree+1 || !b.Bit())
                throw new NotSupportedException("Non-clamped compressed PRC patch.");
        }
        Multiplicity(du);
        Multiplicity(dv);
        if (b.Get(2)!=0) throw new NotSupportedException("Closed PRC spline patch.");
        int outer=(int)b.Get(20)+1,inner=(int)b.Get(20)+1;
        if (outer>33 || inner>33) throw new InvalidDataException("PRC spline quantization.");
        int stride=dv+1;
        var points=new Control[(du+1)*stride];
        double Coordinate(int width)
        {
            int sign=b.Bit()?-1:1;
            return sign*tolerance*b.Get(width-1);
        }
        PdfPoint3 Delta(int width) => new(Coordinate(width),Coordinate(width),Coordinate(width));
        points[0]=new(b.Point(),1);
        for (int j=1;j<=dv;j++) points[j]=new(points[j-1].Point+Delta(outer),1);
        for (int i=1;i<=du;i++) points[i*stride]=new(points[(i-1)*stride].Point+Delta(outer),1);
        for (int i=1;i<=du;i++)
        {
            for (int j=1;j<=dv;j++)
            {
                int k=i*stride+j;
                var origin=points[k-stride-1].Point;
                var u=points[k-1].Point-origin;
                var v=points[k-stride].Point-origin;
                var x=u.Normal;
                var z=u.Cross(v).Normal;
                var correction=b.Get(2) switch
                {
                    1=>z*Coordinate(inner),
                    2=>x*Coordinate(inner)+z.Cross(x).Normal*Coordinate(inner),
                    3=>Delta(inner),
                    _=>default
                };
                points[k]=new(origin+u+v+correction,1);
            }
        }
        if (b.Get(3)!=6) throw new NotSupportedException("Nonuniform or rational compressed PRC patch.");
        return new(Basis.Bezier(du),Basis.Bezier(dv),stride,points);
    }

    List<PdfArtworkMesh> CompressedShell(PrcBits b)
    {
        double tolerance=b.Number()/5;
        int bits=Small(b);
        if (!(tolerance>0) || bits>32) throw new InvalidDataException("Invalid PRC shell tolerance.");
        b.Get(bits); b.Get(bits);
        if (!b.Bit()) throw new NotSupportedException("Compound PRC shell.");
        int count=b.Bit()?1:Small(b);
        if (count is <=0 or >100000) throw new InvalidDataException("Invalid PRC shell size.");
        var result=new List<PdfArtworkMesh>(count);
        for (int i=0;i<count;i++)
        {
            if (b.Get(5)!=13) throw new NotSupportedException("Compressed PRC face type.");
            bool forward=b.Bit();
            if (b.Bit()) throw new NotSupportedException("Compressed PRC face trim.");
            result.Add(Patch(CompressedNet(b,tolerance),!forward));
        }
        for (int i=0;i<count;i++) b.Bit();
        for (int i=0;i<count;i++)
            if (b.Bit()) throw new NotSupportedException("Compressed PRC face attributes.");
        return result;
    }

    static void Pointer(PrcBits b,uint expected)
    {
        if (b.Bit() || b.UInt()!=expected || b.Bit())
            throw new NotSupportedException("Shared or attributed PRC topology.");
    }

    static uint GeometryKind(PrcBits b)
    {
        if (b.Bit()) throw new NotSupportedException("Shared PRC geometry.");
        uint type=b.UInt();
        if (b.Bit()) throw new NotSupportedException("Attributed PRC geometry.");
        b.UInt();
        return type;
    }

    PdfArtworkMesh WireBody(PrcBits b)
    {
        Pointer(b,145);
        uint type=GeometryKind(b);
        if (!b.Bit()) throw new NotSupportedException("Parametric 2D wire.");
        if (type==13) return Spline(b);
        if (type!=25) throw new NotSupportedException("PRC curve type.");
        var matrix=b.Bit()?Cartesian(b):PdfMatrix3.Identity;
        b.Number(); b.Number(); b.Number(); b.Number();
        int n=b.Count(1_000_000);
        Budget(n);
        var points=new PdfPoint3[n];
        for (int j=0;j<n;j++) points[j]=matrix.Point(b.Point());
        if (b.Bit()) throw new NotSupportedException("Trimmed PRC polyline.");
        return PathMesh(points);
    }
    static Curve? Guide(PrcBits b)
    {
        if (b.Bit()) throw new NotSupportedException("Shared PRC guide.");
        uint type=b.UInt();
        if (type==0) return null;
        if (type!=13 || b.Bit()) throw new NotSupportedException("PRC guide curve type.");
        b.UInt();
        if (!b.Bit()) throw new NotSupportedException("PRC 2D guide.");
        return ReadCurve(b);
    }

    PdfArtworkMesh Analytic(PrcBits b,uint type)
    {
        if (type is not (77 or 82 or 86 or 88 or 92))
            throw new NotSupportedException("PRC surface type.");
        var matrix=b.Bit()?Cartesian(b):PdfMatrix3.Identity;
        bool swap=b.Bit();
        double minU=b.Number(),minV=b.Number(),maxU=b.Number(),maxV=b.Number();
        double au=b.Number(),av=b.Number(),bu=b.Number(),bv=b.Number();
        Curve? center=null,origin=null,tangent=null;
        if (type==77)
        {
            center=Guide(b)??throw new InvalidDataException("Missing PRC centre curve.");
            origin=Guide(b)??throw new InvalidDataException("Missing PRC origin curve.");
            tangent=Guide(b);
        }
        double radius=type is 77 or 86?0:b.Number(),minor=type==92?b.Number():0;
        if (b.Bit()) { minU=b.Number(); minV=b.Number(); maxU=b.Number(); maxV=b.Number(); }
        PdfPoint3 Eval(double s,double t)
        {
            double u=(minU+(maxU-minU)*s)*au+bu;
            double v=(minV+(maxV-minV)*t)*av+bv;
            if (swap) (u,v)=(v,u);
            double c=Math.Cos(u),d=Math.Sin(u);
            if (center!=null)
            {
                var point=center.Eval(v);
                var radial=origin!.Eval(v)-point;
                var direction=tangent?.Eval(v).Normal??center.Tangent(v);
                return matrix.Point(point+radial*c+direction.Cross(radial)*d);
            }
            return matrix.Point(type switch
            {
                86=>new(u,v,0),
                88=>new(radius*c*Math.Cos(v),radius*d*Math.Cos(v),radius*Math.Sin(v)),
                92=>new((radius+minor*Math.Cos(v))*c,(radius+minor*Math.Cos(v))*d,minor*Math.Sin(v)),
                _=>new(radius*c,radius*d,v)
            });
        }
        int width=type==86 ? 2 : 65, height=type is 86 or 82?2:33;
        if (center!=null)
        {
            width=25;
            height=Math.Min(1025,center.Data.Length*4+1);
            int k=Math.Max(center.Basis.Order,Math.Max(origin!.Basis.Order,tangent?.Basis.Order??0));
            if ((basisWork-=(long)width*height*k*k*4)<0)
                throw new InvalidDataException("PRC swept surface limit.");
        }
        return Grid(swap?height:width,swap?width:height,Eval,swap);
    }

    List<PdfArtworkMesh> Solid(PrcBits b)
    {
        List<PdfArtworkMesh> result=[];
        int groups=b.Count(8192);
        for (int i=0;i<groups;i++)
        {
            Pointer(b,151);
            int shells=b.Count(8192);
            for (int j=0;j<shells;j++)
            {
                Pointer(b,150);
                b.Bit();
                int count=b.Count(65535);
                for (int f=0;f<count;f++)
                {
                    Pointer(b,149);
                    uint type=GeometryKind(b);
                    PdfArtworkMesh face;
                    if (type==80)
                    {
                        var net=SurfaceNet(b);
                        if (b.Bit()) throw new NotSupportedException("Trimmed PRC NURBS.");
                        face=Patch(net,false);
                    }
                    else face=Analytic(b,type);
                    if (b.Bit()) b.Number();
                    if (b.UInt()!=0) throw new NotSupportedException("Trimmed PRC face loops.");
                    b.UInt();
                    uint orientation=b.Get(8);
                    if (orientation==0)
                        face=face with { Indices=face.Indices.Reverse().ToArray(),
                            Normals=face.Normals.Select(n=>n*-1).ToArray() };
                    result.Add(face);
                }
            }
        }
        return result;
    }

    void ExactGeometry(PrcBits b,Structure s)
    {
        b.Expect(306);
        Fields fields=new(b,s);
        fields.Base();
        HashSet<(int,int)> needed=[];
        void Identify(Item item)
        {
            if (item.Geometry==0 && item.Body>0) needed.Add((item.Context,item.Body));
            foreach (var child in item.Children) Identify(child);
        }
        foreach (var group in s.Groups) foreach (var item in group.Items) Identify(item);
        int n=b.Count(65535);
        for (int i=1;i<=n && needed.Count>0;i++)
        {
            b.Expect(141);
            fields.Base();
            b.Get(8);
            b.Number(); b.Number();
            if (b.Bit()) b.Number();
            double scale=b.Bit()?b.Number():1;
            int bodies=b.Count(65535);
            for (int j=1;j<=bodies && needed.Count>0;j++)
            {
                uint type=b.UInt();
                if (b.Bit()) throw new NotSupportedException("Attributed PRC body.");
                uint flags=b.Get(8);
                List<PdfArtworkMesh> meshes=type switch
                {
                    153=>[WireBody(b)],
                    154=>Solid(b),
                    156=>CompressedShell(b),
                    _=>throw new NotSupportedException("PRC body type.")
                };
                if (type==154 && flags!=0) { b.Point(); b.Point(); }
                if (!needed.Remove((i,j))) continue;
                if (scale!=1)
                    for (int k=0;k<meshes.Count;k++)
                        meshes[k]=meshes[k] with { Positions=meshes[k].Positions.Select(p=>p*scale).ToArray() };
                s.Exact.Add((i,j),meshes);
            }
        }
        if (needed.Count>0) throw new InvalidDataException("Missing PRC body.");
    }
}
