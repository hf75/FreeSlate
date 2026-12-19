namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // G.4. A single classic subsection has fixed 20-byte rows. An xref
    // stream can have arbitrary filters and must be decoded as a unit.
    int firstMainRow, mainRows;
    SortedSet<int>? physicalEnds;

    internal bool LinearPointerPlausible(PdfLinearization header)
    {
        if (header.MainIndex >= header.FirstPageEnd) return true;
        if (header.PageCount != 1 || header.MainIndex != header.FirstPageEnd-1 ||
            Num(trailer.Get("Prev")) != header.FirstPageEnd) return false;
        return header.MainIndex >= data.Length ||
            Lexer.Space(data[header.MainIndex]) && (header.FirstPageEnd == data.Length ||
                data[header.FirstPageEnd] is >= (byte)'0' and <= (byte)'9');
    }

    internal void PrepareLinearIndex(PdfLinearization header)
    {
        if (ranges == null || trailer.Get("Prev") is not double previous || !IntegerValue(trailer.Get("Prev")) ||
            previous < header.FirstPageEnd || previous >= FileLength)
            throw new InvalidDataException("Missing main cross-reference section.");
        int main = (int)previous;
        foreach (var range in header.HintStreams)
            PhysicalEnds().Add(range.Offset + range.Length);
        if (trailer.Get("XRefStm") == null && header.MainIndex - main is > 0 and < 256 &&
            header.MainIndex <= FileLength-21)
        {
            int length = header.MainIndex-main+21;
            ranges.Fetch(main,length);
            var lex = ranges.Find(main,length)!;
            int start = lex.Position;
            if (lex.Take("xref"u8) && lex.Integer()==0)
            {
                int count = lex.Integer();
                lex.Skip();
                int first = main + (lex.Position-start);
                if (first == header.MainIndex+1 && count>0 && count<=2_000_000 &&
                    count <= (FileLength-first)/20 && count == index.Keys.Min() &&
                    lex.Integer()>=0 && lex.Integer()==65535 && lex.Take("f"u8))
                {
                    (firstMainRow,mainRows) = (first,count);
                    return;
                }
            }
        }
        ReadMainIndex(header);
    }

    internal PdfHintRange? LinearIndexRange(PdfHintGroup g)
    {
        if (mainRows == 0 || g.FirstObject >= mainRows) return null;
        if (g.FirstObject < 1 || g.ObjectCount > mainRows-g.FirstObject)
            throw new InvalidDataException("A hinted group crosses the index boundary.");
        return new(firstMainRow+20*g.FirstObject,20*g.ObjectCount);
    }

    void LinearRows(int first,int count)
    {
        if (first<=0 || first>=mainRows || count<=0 || count>mainRows-first)
            throw new InvalidDataException("Invalid range of main index entries.");
        int at = firstMainRow+first*20, bytes=count*20;
        ranges!.Fetch(at,bytes);
        var lex = ranges.Find(at,bytes)!;
        int position = lex.Position;
        for (int i=0;i<count;i++)
        {
            if ((i&4095)==0) ranges.Cancellation.ThrowIfCancellationRequested();
            int id = first+i;
            if (index.ContainsKey(id)) continue;
            lex.Position=position+20*i;
            lex.End=lex.Position+20;
            int offset=lex.Integer();
            if (offset<ranges.FirstPageEnd || offset>=firstMainRow || lex.Integer()!=0 ||
                !lex.Take("n"u8) || lex.End-lex.Position is not (1 or 2))
                throw new InvalidDataException("Invalid linearized main index row.");
            index.Add(id,new(offset,0));
            physicalEnds?.Add(offset);
        }
    }

    internal void PrepareLinearGroup(PdfHintGroup group)
    {
        if (LinearIndexRange(group) != null) LinearRows(group.FirstObject,group.ObjectCount);
        CheckHintGroup(group.FirstObject,group.ObjectCount,group.Offset,group.Length);
        int end=group.Offset+group.Length;
        if (group.ObjectCount>index.Count) throw new InvalidDataException("Invalid linearized object count.");
        for (int j=0; j<group.ObjectCount; j++)
        {
            if (!index.TryGetValue(group.FirstObject+j,out var a) || a.Container!=0 || a.Offset<group.Offset || a.Offset>=end)
                throw new InvalidDataException("Hint and index disagree about object ownership.");
        }
        PhysicalEnds().Add(end);
    }

    SortedSet<int> PhysicalEnds()
    {
        if (physicalEnds != null) return physicalEnds;
        physicalEnds = new(index.Values.Where(a=>a.Container==0 && a.Offset>=0).Select(a=>a.Offset));
        physicalEnds.Add(FileLength);
        if (ranges!.FirstPageEnd>0) physicalEnds.Add(ranges.FirstPageEnd);
        if (trailer.Get("Prev") is double previous && IntegerValue(trailer.Get("Prev"))) physicalEnds.Add((int)previous);
        return physicalEnds;
    }

    internal int PreviewOffset(object? value)
    {
        if (value is not Reference r) return -1;
        if (r.Id>0 && r.Id<mainRows && !index.ContainsKey(r.Id)) LinearRows(r.Id,1);
        return LinearOffset(r.Id);
    }

    internal bool InLinearCache(object? value)
    {
        int at = PreviewOffset(value);
        return at<0 || at<data.Length || ranges!.Find(at,NextKnown(at)-at)!=null;
    }

    int NextKnown(int at) => PhysicalEnds().GetViewBetween(at+1,FileLength).Min;

    internal void ResolvePreviewRow(int id)
    {
        if (id<=0 || id>=mainRows || index.ContainsKey(id)) return;
        // A non-hinted dependency may require its physical end as well.
        LinearRows(id, Math.Min(mainRows-id,2));
    }
}
