using FreeSlate.Pdf;

namespace FreeSlate
{
    /// <summary>Structural comparison, independent of object numbers. A stream
    /// can have equal decoded bytes and different dictionary entries. Location
    /// describes the first difference without exposing the compared values.</summary>
    public sealed record PdfObjectComparison(bool Equal,string? Difference,string? Location,
        bool? StreamDataEqual,int PairsExamined,int StreamsCompared);

    public sealed partial class PdfDocument
    {
        /// <summary>Compare two objects in their active revisions. Follow
        /// references, ignore null dictionary entries and compare decoded
        /// stream bytes as well as the entire associated dictionary.</summary>
        public PdfObjectComparison CompareObjects(int objectNumber,PdfDocument other,int otherObjectNumber,
            CancellationToken cancellationToken=default) =>
            CompareStored(objectNumber,other,otherObjectNumber,false,cancellationToken);

        /// <summary>Compare two image or form XObjects by ISO 32000-2 Annex J.
        /// Equal rendering alone does not establish object equality.</summary>
        public PdfObjectComparison CompareXObjects(int objectNumber,PdfDocument other,int otherObjectNumber,
            CancellationToken cancellationToken=default) =>
            CompareStored(objectNumber,other,otherObjectNumber,true,cancellationToken);

        PdfObjectComparison CompareStored(int number,PdfDocument other,int otherNumber,bool external,CancellationToken token)
        {
            ArgumentNullException.ThrowIfNull(other);
            CheckExtraction();
            other.CheckExtraction();
            token.ThrowIfCancellationRequested();
            return file.CompareStored(number,other.file,otherNumber,external,token);
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        object? ForComparison(int id,bool external)
        {
            var value=ActiveObject(id);
            if (external && (value is not Dict { Stream:not null } d ||
                Name(d.Get("Subtype")) is not ("Image" or "Form") ||
                Resolve(d.Get("Type")) is not (null or "XObject")))
                throw new ArgumentException("Expected an image or form XObject.",nameof(id));
            return value;
        }

        internal PdfObjectComparison CompareStored(int number,PdfFile other,int otherNumber,bool external,CancellationToken token)
            => new ObjectComparison(this,other,token).Compare(ForComparison(number,external),other.ForComparison(otherNumber,external));

        sealed class ObjectComparison(PdfFile left,PdfFile right,CancellationToken token)
        {
            sealed record Part(Part? Parent,string? Key,int Index=0);
            readonly Queue<(object? Left,object? Right,Part? Path)> pending=[];
            readonly HashSet<(object Left,object Right)> visited=[];
            int budget=2_000_000,examined,streams;
            long bytes=512L*1024*1024;
            bool? rootBytes;

            void Charge(int units=1)
            {
                if ((budget-=units)<0) throw new InvalidDataException("Object comparison limit.");
                token.ThrowIfCancellationRequested();
            }

            static string Location(Part? path)
            {
                var parts=new Stack<string>();
                int length=0;
                for (;path!=null;path=path.Parent)
                {
                    if (parts.Count==128 || length+(path.Key?.Length??0)>2048)
                    {
                        parts.Push("/...");
                        break;
                    }
                    var text=path.Key==null ? FormattableString.Invariant($"[{path.Index}]") : PdfName(path.Key);
                    length+=text.Length;
                    parts.Push(text);
                }
                return "$"+string.Concat(parts);
            }

            PdfObjectComparison Mismatch(string reason,Part? path) =>
                new(false,reason,Location(path),rootBytes,examined,streams);

            bool SameBytes(byte[] a,byte[] b)
            {
                if (a.Length!=b.Length) return false;
                if ((bytes-=a.Length)<0) throw new InvalidDataException("Object comparison byte limit.");
                for (int p=0;p<a.Length;p+=65536)
                {
                    token.ThrowIfCancellationRequested();
                    int count=Math.Min(65536,a.Length-p);
                    if (!a.AsSpan(p,count).SequenceEqual(b.AsSpan(p,count))) return false;
                }
                return true;
            }

            internal PdfObjectComparison Compare(object? a,object? b)
            {
                pending.Enqueue((a,b,null));
                while (pending.TryDequeue(out var pair))
                {
                    Charge();
                    examined++;
                    object? x=left.Resolve(pair.Left),y=right.Resolve(pair.Right);
                    Part? path=pair.Path;
                    if (x==null && y==null) continue;
                    if (x==null || y==null || x.GetType()!=y.GetType()) return Mismatch("Type",path);
                    // Remember a PAIR. One source node can be shared in one
                    // document and duplicated in the other. Each pairing
                    // must match, even when a back edge has already matched.
                    if (x is Dict or object?[] && !visited.Add((x,y))) continue;
                    switch (x)
                    {
                        case bool flag:
                            if (flag!=(bool)y) return Mismatch("Boolean",path);
                            break;
                        case double number:
                            if (number!=(double)y || Math.Abs(number)>=9007199254740992d &&
                                left.IsInteger(x) && right.IsInteger(y) && ExactValue(x)!=ExactValue(y))
                                return Mismatch("Number",path);
                            break;
                        case string name:
                            if (!String.Equals(name,(string)y,StringComparison.Ordinal)) return Mismatch("Name",path);
                            break;
                        case byte[] literal:
                            if (!SameBytes(literal,(byte[])y)) return Mismatch("String",path);
                            break;
                        case object?[] items:
                            var more=(object?[])y;
                            if (items.Length!=more.Length) return Mismatch("ArrayLength",path);
                            Charge(items.Length);
                            for (int i=0;i<items.Length;i++) pending.Enqueue((items[i],more[i],new(path,null,i)));
                            break;
                        case Dict first:
                            var second=(Dict)y;
                            if ((first.Stream==null)!=(second.Stream==null)) return Mismatch("Type",path);
                            if (first.Stream!=null)
                            {
                                streams++;
                                bool same=SameBytes(left.Decode(first),right.Decode(second));
                                if (path==null) rootBytes=same;
                                if (!same) return Mismatch("StreamData",path);
                            }
                            Charge(first.Count+second.Count);
                            foreach (var (key,raw) in first)
                            {
                                var v=left.Resolve(raw);
                                if (v==null) continue;
                                var w=right.Resolve(second.Get(key));
                                if (w==null) return Mismatch("DictionaryKey",new(path,key));
                                pending.Enqueue((v,w,new(path,key)));
                            }
                            foreach (var (key,raw) in second)
                                if (right.Resolve(raw)!=null && left.Resolve(first.Get(key))==null)
                                    return Mismatch("DictionaryKey",new(path,key));
                            break;
                        default:
                            throw new InvalidDataException("Invalid object in structural comparison.");
                    }
                }
                return new(true,null,null,rootBytes,examined,streams);
            }
        }
    }
}
