namespace FreeSlate.Pdf;

sealed partial class PrcReader
{
    readonly record struct Id(uint A,uint B,uint C,uint D)
    {
        internal Id(PrcBits b) : this(b.UInt(),b.UInt(),b.UInt(),b.UInt()) {}
        internal Id(byte[] input,int start) : this((uint)Header(input,start),(uint)Header(input,start+4),
            (uint)Header(input,start+8),(uint)Header(input,start+12)) {}

        // ISO 14739-1 5.3 identifies a PRC entity within its file
        // structure. The 3D PDF name suffix used by publishing tools
        // packs the four UUID words, entity type and key like PRC UInt.
        internal string? Address(uint type,uint key)
        {
            if (key==0) return null;
            Span<byte> data=stackalloc byte[28]; // 6 * (4 * 9 + 1) bits
            data.Clear();
            int bit=0;
            ReadOnlySpan<uint> fields=[A,B,C,D,type,key];
            foreach (var value in fields)
            {
                for (uint word=value;word!=0;word>>=8)
                {
                    uint octet=256+(word&255);
                    for (int i=8;i>=0;i--,bit++)
                        if ((octet&(1u<<i))!=0) data[bit/8]|=(byte)(128>>(bit%8));
                }
                bit++;
            }
            return Convert.ToHexStringLower(data[..((bit+7)/8)]);
        }
    }
    readonly record struct Label(string Name,int Style,int Flags,uint Key);
    sealed record Product(Label Label,int Part,Id PrototypeFile,int Prototype,Id ExternalFile,int External,
        int[] Children,PdfMatrix3 Matrix,double Unit,bool Suppressed)
    {
        internal readonly Dictionary<(int,int,int),Label> FaceOverrides=[];
    }
    sealed record Item(Label Label,uint Type,int Geometry,int Coordinate,PdfMatrix3 Matrix,int Context,int Body,Item[] Children);
    sealed record Group(Label Label,Item[] Items);

    sealed class Structure(Id id,int number)
    {
        internal readonly Id Id=id;
        internal readonly int Number=number;
        internal readonly List<List<PdfArtworkMesh>> Tess=[];
        internal readonly HashSet<int> Schema=[];
        internal readonly List<Product> Products=[];
        internal readonly List<Group> Groups=[];
        internal readonly List<PdfMatrix3> Coordinates=[PdfMatrix3.Identity];
        internal readonly List<Appearance> Styles=[new(DefaultColor,1)];
        internal readonly Dictionary<(int,int),List<PdfArtworkMesh>> Exact=[];
    }

    sealed class Fields(PrcBits b,Structure? structure=null)
    {
        string name="";
        int style,flags=1;
        internal void Schemas()
        {
            // These declarations describe extension fields. They are data,
            // not programs. Read the bounded token lists and use only the
            // layouts that have a dedicated reader.
            int n=b.Count(2048);
            for (int i=0;i<n;i++)
            {
                int id=b.Count(int.MaxValue);
                b.Integers(8192);
                structure?.Schema.Add(id);
            }
        }
        void Title()
        {
            if (b.Bit()) b.UInt(); else b.Text();
        }
        internal Label Base(bool ids=false,bool graphics=false)
        {
            int attributes=b.Count(8192);
            for (int i=0;i<attributes;i++)
            {
                b.Expect(201); Title();
                int records=b.Count(8192);
                for (int j=0;j<records;j++)
                {
                    Title();
                    switch (b.UInt())
                    {
                        case 1: case 3: b.UInt(); break;
                        case 2: b.Number(); break;
                        case 4: b.Text(); break;
                        default: throw new NotSupportedException("Unsupported PRC attribute.");
                    }
                }
            }
            if (!b.Bit()) name=b.Text()??"";
            uint key=0;
            if (ids) { b.UInt(); b.UInt(); key=b.UInt(); }
            if (graphics)
            {
                if (!b.Bit())
                {
                    b.UInt();
                    style=b.Count(65535);
                    flags=(int)(b.Get(8)|b.Get(8)<<8);
                }
                if (structure?.Schema.Contains(2)==true)
                {
                    int n=b.Count(65535);
                    for (int i=0;i<n;i++)
                    {
                        b.Expect(802);
                        b.UInt(); b.UInt();
                    }
                }
            }
            return new(name,style,flags,key);
        }
        internal void UserData()
        {
            int n=b.Count(b.Available);
            if (n>b.Available) throw new InvalidDataException("Short PRC user data.");
            b.Position+=n;
        }
    }

    static PdfMatrix3 Transform(PrcBits b)
    {
        uint type=b.UInt();
        if (type==207)
        {
            var x=b.Point(); double a=b.Number();
            var y=b.Point(); double c=b.Number();
            var z=b.Point(); double d=b.Number();
            var translation=b.Point(); double w=b.Number();
            // Some exported affine matrices contain round-off in the
            // homogeneous row after unsuccessful exact cancellation.
            if (Math.Max(Math.Abs(a),Math.Max(Math.Abs(c),Math.Abs(d)))>Math.Abs(w)*1e-14 || w==0) throw new NotSupportedException("Projective PRC transform.");
            return new(x*(1/w),y*(1/w),z*(1/w),translation*(1/w));
        }
        if (type is not (202 or 206)) throw new NotSupportedException("Unknown PRC transform.");
        return Cartesian(b);
    }

    static PdfMatrix3 Cartesian(PrcBits b)
    {
        int mask=(int)b.Get(8);
        if ((mask&0xc0)!=0) throw new NotSupportedException("Non-affine PRC transform.");
        PdfPoint3 origin=(mask&1)!=0?b.Point():default;
        PdfPoint3 u=new(1,0,0),v=new(0,1,0);
        if ((mask&34)!=0) { u=b.Point(); v=b.Point(); }
        var normal=(mask&32)!=0?b.Point():u.Cross(v)*((mask&4)!=0?-1:1);
        double scale=(mask&24)==8?b.Number():1;
        PdfPoint3 factors=(mask&16)!=0?b.Point():new(scale,scale,scale);
        return new(u*factors.X,v*factors.Y,normal*factors.Z,origin);
    }

    int definitions=250000;
    Item Representation(PrcBits b,Fields fields,int depth)
    {
        if (depth>64 || --definitions<0) throw new InvalidDataException("PRC hierarchy limit.");
        uint type=b.UInt();
        var label=fields.Base(true,true);
        int coordinate=b.Count(65535), geometry=b.Count(100000),context=0,body=0;
        var matrix=PdfMatrix3.Identity;
        Item[] children=[];
        switch (type)
        {
            case 232:
            case 233:
            case 235:
                if (b.Bit()) { context=b.Count(); body=b.Count(); }
                if (type==232) b.Bit();
                break;
            case 236:
                int points=b.Count(1_000_000);
                for (int j=0;j<points;j++) b.Point();
                break;
            case 237: b.Bit(); break;
            case 238: break;
            case 239:
                children=new Item[b.Count(Math.Min(definitions,100000))];
                for (int i=0;i<children.Length;i++) children[i]=Representation(b,fields,depth+1);
                break;
            case 240: matrix=Transform(b); break;
            default: throw new NotSupportedException("Unsupported PRC representation.");
        }
        fields.UserData();
        return new(label,type,geometry,coordinate,matrix,context,body,children);
    }

    void Hierarchy(PrcBits b,Structure structure)
    {
        b.Expect(304);
        var fields=new Fields(b,structure);
        fields.Base();
        int groups=b.Count(100000);
        for (int i=0;i<groups;i++)
        {
            b.Expect(311);
            var label=fields.Base(true,true);
            b.Point(); b.Point();
            var items=new Item[b.Count(100000)];
            for (int j=0;j<items.Length;j++) items[j]=Representation(b,fields,0);
            structure.Groups.Add(new(label,items));
            // An unsupported, variable-length markup record cannot
            // safely be skipped to look for an apparent product tag.
            for (int j=0;j<5;j++) if (b.UInt()!=0) throw new NotSupportedException("PRC part markup.");
            fields.UserData();
        }
        int count=b.Count(100000);
        for (int i=0;i<count;i++)
        {
            b.Expect(310);
            var label=fields.Base(true,true);
            int part=b.Count(groups), prototype=b.Count(100000);
            var target=prototype>0 && !b.Bit() ? new Id(b) : structure.Id;
            int external=b.Count(100000);
            var linked=external>0 && !b.Bit() ? new Id(b) : structure.Id;
            var children=b.Integers(100000);
            bool suppressed=(b.Get(8)&1)!=0;
            b.Bit();
            double unit=b.Number();
            b.Get(8);
            b.UInt();
            var matrix=b.Bit() ? Transform(b) : PdfMatrix3.Identity;
            structure.Products.Add(new(label,part,target,prototype,linked,external,children,matrix,unit,suppressed));
            // The product is complete for display. Trailing view, markup
            // and filter records are independent of its transform.
            int references=b.Count(65536);
            for (int j=0;j<references;j++)
            {
                b.Expect(203);
                var paint=fields.Base(true,true);
                b.UInt();
                if (b.Bit())
                {
                    uint kind=b.UInt(),type=b.UInt();
                    if (kind==206)
                    {
                        if (b.Bit())
                        {
                            Id id=b.Bit()?structure.Id:new Id(b);
                            int context=b.Count(),body=b.Count();
                            var path=b.Integers(128);
                            if (id==structure.Id && type==149 && path.Length==1)
                                structure.Products[i].FaceOverrides[(context,body,path[0])]=paint;
                        }
                    }
                    else if (kind==205)
                    {
                        if (!b.Bit()) _=new Id(b);
                        b.UInt();
                    }
                    else throw new NotSupportedException("PRC entity reference.");
                }
                fields.UserData();
            }
            if (i==count-1) break;
            for (int j=0;j<5;j++)
                if (b.UInt()!=0) throw new NotSupportedException("PRC product markup or overrides.");
            if (b.Bit() || b.UInt()!=0 || b.UInt()!=0)
                throw new NotSupportedException("PRC product filter or display override.");
            fields.UserData();
        }
    }

    static List<(Id Id,int Root)> Model(PrcBits b)
    {
        var fields=new Fields(b);
        fields.Schemas();
        b.Expect(301);
        fields.Base();
        b.Bit();
        b.Number();
        int n=b.Count(4096);
        List<(Id,int)> result=[];
        for (int j=0;j<n;j++)
        {
            Id id=new(b);
            int index=b.Count(100000);
            bool active=b.Bit();
            if (active) result.Add((id,index));
        }
        return result;
    }
}
