namespace FreeSlate.Pdf;

sealed partial class PrcReader
{
    // Weighted coordinates in a rational PRC control net are already
    // homogeneous. Divide only after both basis functions were evaluated.
    readonly record struct Control(PdfPoint3 Point,double W)
    {
        internal Control(PrcBits b,bool rational) : this(b.Point(),rational?b.Number():1) {}
        internal PdfPoint3 Project() => W!=0 && double.IsFinite(W) ?
            Point*(1/W) : throw new InvalidDataException("Invalid rational PRC point.");
    }

    sealed class Basis(int degree,int count,double[] knots)
    {
        internal double Start=>knots[degree];
        internal double End=>knots[count];

        internal static Basis Read(PrcBits b,int degree,int count,int size)
        {
            if (degree is <1 or >16 || count<=degree || size!=degree+count+1)
                throw new InvalidDataException("Invalid PRC spline dimensions.");
            double[] knots=new double[size];
            for (int i=0;i<knots.Length;i++)
            {
                knots[i]=b.Number();
                if (i>0 && knots[i]<knots[i-1]) throw new InvalidDataException("Unsorted PRC knots.");
            }
            if (knots[degree]>=knots[count]) throw new InvalidDataException("Empty PRC spline domain.");
            return new(degree,count,knots);
        }
        internal static Basis Bezier(int degree)
        {
            var knots=new double[2*(degree+1)];
            Array.Fill(knots,1d,degree+1,degree+1);
            return new(degree,degree+1,knots);
        }

        // Nonzero basis functions at a parameter, including the last
        // point of a clamped span. The knot search is logarithmic so
        // repeated or closely spaced knots cannot force a linear scan.
        internal int Evaluate(double at,Span<double> weights)
        {
            int lo=degree,hi=count;
            while (lo+1<hi)
            {
                int mid=(lo+hi)>>1;
                if (knots[mid]>at) hi=mid; else lo=mid;
            }
            weights[0]=1;
            for (int j=1;j<=degree;j++)
            {
                double pending=0;
                for (int r=0;r<j;r++)
                {
                    double left=at-knots[lo+1-j+r],right=knots[lo+1+r]-at;
                    double factor=left+right==0?0:weights[r]/(left+right);
                    weights[r]=pending+right*factor;
                    pending=left*factor;
                }
                weights[j]=pending;
            }
            return lo-degree;
        }
        internal int Order=>degree+1;
    }

    sealed record Net(Basis U,Basis V,int Columns,Control[] Data)
    {
        internal PdfPoint3 Eval(double s,double t)
        {
            Span<double> row=stackalloc double[17],col=stackalloc double[17];
            int a=U.Evaluate(U.Start+s*(U.End-U.Start),row);
            int b=V.Evaluate(V.Start+t*(V.End-V.Start),col);
            PdfPoint3 p=default;
            double w=0;
            for (int i=0;i<U.Order;i++)
                for (int j=0;j<V.Order;j++)
                {
                    double q=row[i]*col[j];
                    var c=Data[(a+i)*Columns+b+j];
                    p+=c.Point*q;
                    w+=c.W*q;
                }
            return new Control(p,w).Project();
        }
    }

    PdfArtworkMesh Grid(int width,int height,Func<double,double,PdfPoint3> sample,bool reverse=false)
    {
        Budget(checked(width*height));
        PdfPoint3[] p=new PdfPoint3[width*height],normals=new PdfPoint3[p.Length];
        int[] indices=new int[(width-1)*(height-1)*6];
        int j=0;
        for (int v=0;v<height;v++)
        {
            for (int u=0;u<width;u++)
            {
                int k=v*width+u;
                p[k]=sample((double)u/(width-1),(double)v/(height-1));
                if (u==0 || v==0) continue;
                int a=k-width-1,c=k-width,d=k-1;
                if (reverse) (c,d)=(d,c);
                indices[j++]=a; indices[j++]=c; indices[j++]=d;
                indices[j++]=d; indices[j++]=c; indices[j++]=k;
            }
        }
        for (int i=0;i<p.Length;i++)
        {
            int u=i%width;
            var du=p[u==width-1?i:i+1]-p[u==0?i:i-1];
            var dv=p[i>=p.Length-width?i:i+width]-p[i<width?i:i-width];
            normals[i]=du.Cross(dv).Normal*(reverse?-1:1);
        }
        return new(p,indices,DefaultColor) { Normals=normals };
    }

    PdfArtworkMesh Patch(Net surface,bool reverse)
    {
        int u=surface.Data.Length/surface.Columns,v=surface.Columns;
        int w=u==2?2:Math.Min(129,1+(u-1)*7);
        int h=v==2?2:Math.Min(129,1+(v-1)*7);
        // Unequal homogeneous weights can concentrate curvature near
        // endpoints. Add samples in the longer direction.
        if (surface.Data.Any(c=>c.W!=1))
        {
            if (v>=u) h=Math.Max(h,31); else w=Math.Max(w,31);
        }
        if ((basisWork-=(long)w*h*surface.U.Order*surface.V.Order)<0)
            throw new InvalidDataException("PRC spline evaluation limit.");
        return Grid(w,h,surface.Eval,reverse);
    }

    long basisWork=96_000_000;
    static Net SurfaceNet(PrcBits b)
    {
        bool rational=b.Bit();
        int du=b.Count(16),dv=b.Count(16);
        int nu=b.Count(65535)+1,nv=b.Count(65535)+1;
        int ku=b.Count(65552)+1,kv=b.Count(65552)+1;
        if ((long)nu*nv>1_000_000) throw new InvalidDataException("PRC control net limit.");
        Control[] points=new Control[nu*nv];
        for (int i=0;i<points.Length;i++) points[i]=new(b,rational);
        var u=Basis.Read(b,du,nu,ku);
        var v=Basis.Read(b,dv,nv,kv);
        b.UInt(); b.UInt();
        return new(u,v,nv,points);
    }

    static PdfArtworkMesh PathMesh(PdfPoint3[] p)
    {
        int[] indices=new int[Math.Max(0,p.Length-1)*2];
        for (int i=1;i<p.Length;i++)
        {
            indices[i*2-2]=i-1;
            indices[i*2-1]=i;
        }
        return new(p,indices,new(.16,.16,.16),1,2) { Lit=false };
    }

    sealed record Curve(Basis Basis,Control[] Data)
    {
        internal PdfPoint3 Eval(double at)
        {
            Span<double> coefficients=stackalloc double[17];
            int start=Basis.Evaluate(at,coefficients);
            PdfPoint3 p=default;
            double weight=0;
            for (int j=0;j<Basis.Order;j++)
            {
                p+=Data[start+j].Point*coefficients[j];
                weight+=Data[start+j].W*coefficients[j];
            }
            return new Control(p,weight).Project();
        }

        internal PdfPoint3 Tangent(double t)
        {
            double step=(Basis.End-Basis.Start)*1e-6;
            return (Eval(Math.Min(Basis.End,t+step))-Eval(Math.Max(Basis.Start,t-step))).Normal;
        }
    }

    static Curve ReadCurve(PrcBits b)
    {
        bool rational=b.Bit();
        int d=b.Count(16),n=b.Count(65535)+1,k=b.Count(65552)+1;
        Control[] points=new Control[n];
        for (int i=0;i<n;i++) points[i]=new(b,rational);
        var basis=Basis.Read(b,d,n,k);
        b.UInt(); b.UInt();
        return new(basis,points);
    }

    PdfArtworkMesh Spline(PrcBits b)
    {
        var curve=ReadCurve(b);
        double begin=curve.Basis.Start,end=curve.Basis.End;
        if (b.Bit()) { begin=b.Number(); end=b.Number(); }
        int count=Math.Min(curve.Data.Length*8,65535);
        if ((basisWork-=(long)count*curve.Basis.Order*curve.Basis.Order)<0)
            throw new InvalidDataException("PRC spline evaluation limit.");
        Budget(count);
        var samples=new PdfPoint3[count];
        for (int i=0;i<count;i++) samples[i]=curve.Eval(begin+(end-begin)*i/(count-1));
        return PathMesh(samples);
    }
}
