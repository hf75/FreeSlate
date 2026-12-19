namespace FreeSlate.Pdf;

// The original directories are immutable. Reparse only the appended
// sections, newest first, into a fresh object cache. No original page or
// resource dictionary survives a replacement via a new address.
sealed partial class LinearizedInput
{
    internal sealed record Amendment(PdfFile Original, int Length, int Front, byte[] Suffix)
    {
        public int Revisions;
        public int Next = Suffix.Length;
    }

    internal Amendment? Update { get; set; }
    internal int PriorLength { get; private set; }

    internal ReadOnlySpan<byte> Tail(int from)
    {
        int i = UpperBound(from)-1;
        if (i<0 || fetched.Values[i].Length != Length-fetched.Keys[i])
            throw new InvalidDataException("Unavailable linearized trailer.");
        return fetched.Values[i].AsSpan(from-fetched.Keys[i]);
    }

    internal Amendment Append(PdfFile original, int front)
    {
        PriorLength=Length;
        Length=checked((int)(input.Length-start));
        Fetch(PriorLength,Length-PriorLength);
        return Update=new(original,PriorLength,front,fetched[PriorLength]);
    }
}

sealed partial class PdfFile
{
    bool completeRevisedIndex;

    bool OrdinarySection(Dict section) => section.Get("Encrypt")==null && section.Get("AuthCode")==null &&
        section.Get("XRefStm")==null && section.Get("Root") is Reference &&
        section.Get("Size") is double n and >=1 and <=2_000_000 && IntegerValue(n);

    internal (PdfFile Active, int Revisions, int[] Changed, int[] ChangedOffsets) ApplyLinearUpdate(
        PdfLinearization header, int front)
    {
        if (ranges==null || !OrdinarySection(trailer) || !VersionCompatibility.Supported)
            throw new NotSupportedException("Open protected, hybrid or unsupported files in full.");
        if (mainRows!=0)
        {
            ReadMainIndex(header);
            mainRows=0;
        }
        int main=(int)Num(trailer.Get("Prev"));
        var tail=ranges.Tail(main);
        int start=tail.LastIndexOf("startxref"u8);
        if (!OrdinarySection(trailer) || start<0 || tail.Length-start>1024 ||
            index.Count!=activeSize || visited.Count!=2)
            throw new InvalidDataException("Missing linearized document trailer.");
        var ending=tail[start..].ToArray();
        CheckLinearFooter(new Lexer(ending),front,ending,true);
        var amendment=ranges.Append(this,front);
        try
        {
            start=amendment.Suffix.AsSpan().LastIndexOf("startxref"u8);
            if (start<0) throw new InvalidDataException("Missing update trailer.");
            int current=new Lexer(amendment.Suffix,start+9).Integer();
            if (current<header.FileLength || current>=header.FileLength+start)
                throw new InvalidDataException("Missing update index.");
            var active=new PdfFile(data,null,null,current,ranges:ranges);
            if (!active.VersionCompatibility.Supported || !active.AccessRights.CanCopy)
                throw new NotSupportedException("Full document required.");
            var changes=new List<int>();
            var offsets=new HashSet<int>();
            foreach (var (id,address) in active.index)
            {
                if ((id&4095)==0) ranges.Cancellation.ThrowIfCancellationRequested();
                if (id==0) continue;
                bool existed=index.TryGetValue(id,out var old);
                if (existed && address==old && (old.Container==0 ||
                    active.index.GetValueOrDefault(old.Container)==index.GetValueOrDefault(old.Container))) continue;
                changes.Add(id);
                if (existed && old.Offset>=0)
                {
                    if (old.Container!=0 && !index.TryGetValue(old.Container,out old))
                        throw new InvalidDataException("Missing original object stream.");
                    offsets.Add(old.Offset);
                }
            }
            return (active,amendment.Revisions,changes.Order().ToArray(),offsets.Order().ToArray());
        }
        finally { ranges.Update=null; }
    }

    static void CheckLinearFooter(Lexer lex,int expected,byte[] tail,bool final)
    {
        if (!lex.Take("startxref"u8) || lex.Integer()!=expected)
            throw new InvalidDataException("Unexpected linearized startxref.");
        while (Lexer.Space(lex.Peek)) lex.Position++;
        if (!tail.AsSpan(lex.Position).StartsWith("%%EOF"u8))
            throw new InvalidDataException("Missing linearized EOF marker.");
        lex.Position+=5;
        if (lex.Peek!=-1 && !Lexer.Space(lex.Peek))
            throw new InvalidDataException("Malformed linearized EOF marker.");
        while (Lexer.Space(lex.Peek)) lex.Position++;
        if (final && lex.Peek!=-1) throw new InvalidDataException("Trailing data after update.");
    }

    void MergeLinearSection(LinearizedInput.Amendment update,Dict section,int offset,Lexer lex)
    {
        ranges!.Cancellation.ThrowIfCancellationRequested();
        if (!OrdinarySection(section) || section.Get("Prev") is not double previous ||
            !IntegerValue(previous) || previous<0 || previous>=offset ||
            section.Stream!=null && !lex.Take("endobj"u8))
            throw new InvalidDataException("Unsupported linearized revision.");
        CheckLinearFooter(lex,offset,update.Suffix,update.Revisions==0);
        if (lex.Position>update.Next) throw new InvalidDataException("Overlapping linearized revisions.");
        update.Next=offset-update.Length;
        update.Revisions++;
        if (previous!=update.Front)
        {
            if (previous<update.Length) throw new InvalidDataException("Update bypasses original first index.");
            ReadIndex((int)previous);
            return;
        }
        var original=update.Original;
        foreach (var pair in original.trailer) trailer.TryAdd(pair.Key,pair.Value);
        if (activeSize<original.activeSize) throw new InvalidDataException("An update reduced Size.");
        foreach (var (id,old) in original.index) index.TryAdd(id,old);
        foreach (var (id,item) in index)
        {
            if (id<0 || id>=activeSize || item.Generation is <0 or >65535 ||
                item.Container!=0 && (!index.TryGetValue(item.Container,out var parent) ||
                    parent.Container!=0 || parent.Offset<0) ||
                item.Offset>=0 && item.Container==0 && item.Offset<update.Length &&
                    (!original.index.TryGetValue(id,out var old) || old!=item))
                throw new InvalidDataException("Inconsistent revised object address.");
        }
        // Keep the ends of superseded objects too. An untouched object next
        // to an obsolete large stream must not force that stream into cache.
        physicalEnds=null;
        PhysicalEnds().UnionWith(original.PhysicalEnds());
        PhysicalEnds().Add(update.Length);
        PhysicalEnds().Add((int)Num(original.trailer.Get("Prev")));
        completeRevisedIndex=true;
    }
}
