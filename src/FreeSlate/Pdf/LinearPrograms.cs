namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    sealed partial class LinearExport
    {
        // F.3.7 and F.3.8. The size threshold is a delivery choice.
        // Cut a newly generated static program after complete operators.
        // Separate streams in a Contents array still form one program.
        const int SegmentBytes=65536, FractionParts=16;
        int programTokens=8_000_000;
        int extraObject, fractionScale=1;

        void Schedule(PagePart page,List<int> local,List<int> images)
        {
            var owner=(Dict)objects[page.Id];
            var stream=(Dict)objects[page.Contents];
            var cuts=new List<int>();
            byte[] plain=[];
            if (programTokens>0 && stream.Keys.All(k=>k is "Length" or "Filter" or "DecodeParms" or "DL") &&
                source.Dictionary(owner.Get("Resources")) is { } resources)
            {
                bool complete;
                try
                {
                    plain=source.Decode(stream);
                    complete=Analyse(page,resources,plain,cuts);
                }
                catch (InvalidDataException ex) when (PdfDiagnostics.IsProcessingLimit(ex))
                {
                    // This is an optional schedule for our own staged output.
                    // Keep the original encoded stream if analysis reaches a limit.
                    programTokens=0;
                    complete=false;
                }
                if (complete) page.ProgramLength=plain.Length;
                else
                {
                    cuts.Clear();
                    page.FirstUse.Clear();
                }
            }

            // Do not change the object budget merely to optimize scheduling.
            if (objects.Count+cuts.Count>=249990) cuts.Clear();
            if (cuts.Count==0)
            {
                page.Objects.AddRange(local);
                page.Objects.Add(page.Contents);
            }
            else
            {
                fractionScale=FractionParts;
                cuts.Add(plain.Length);
                var parts=new object[cuts.Count];
                var sorted=local.OrderBy(id=>page.FirstUse.GetValueOrDefault(id)).ToArray();
                int pending=0, begin=0;
                for (int i=0;i<cuts.Count;i++)
                {
                    token.ThrowIfCancellationRequested();
                    int end=cuts[i];
                    while (pending<sorted.Length && page.FirstUse.GetValueOrDefault(sorted[pending])<end)
                        page.Objects.Add(sorted[pending++]);
                    int number=i==0 ? page.Contents : checked(++extraObject);
                    byte[] data=plain[begin..end];
                    byte[] compressed=Deflated(data);
                    objects[number]=compressed.Length<data.Length ?
                        new Dict { Stream=compressed, ["Filter"]="FlateDecode" } : new Dict { Stream=data };
                    uses[number]=1;
                    parts[i]=new Reference(number,0);
                    page.Objects.Add(number);
                    page.LastContents=number;
                    begin=end;
                }
                owner["Contents"]=parts;
            }
            page.Objects.AddRange(images.OrderBy(id=>page.FirstUse.GetValueOrDefault(id,int.MaxValue)));
        }

        bool Analyse(PagePart page,Dict resources,byte[] data,List<int> cuts)
        {
            var used=new HashSet<(string,string)>();
            var queue=new Queue<int>();
            void Use(string group,string name,int at)
            {
                if (!used.Add((group,name))) return;
                var entry=source.Dictionary(resources.Get(group))?.Get(name);
                void Mark(object? item)
                {
                    foreach (var r in StoredReferences(item))
                    {
                        if (--programTokens<0) return;
                        if ((programTokens & 1023)==0) token.ThrowIfCancellationRequested();
                        if (page.FirstUse.TryAdd(r.Id,at)) queue.Enqueue(r.Id);
                    }
                }
                Mark(entry);
                while (programTokens>0 && queue.TryDequeue(out int id)) Mark(objects[id]);
            }

            var lexer=new Lexer(data);
            int last=0, nameAt=0;
            string? name=null;
            while (true)
            {
                lexer.Skip();
                if (lexer.Peek<0) return programTokens>0;
                if (--programTokens<0) return false;
                if ((programTokens & 1023)==0) token.ThrowIfCancellationRequested();
                int at=lexer.Position;
                var item=lexer.Read(false);
                if (item is string selected)
                {
                    name=selected;
                    nameAt=at;
                    continue;
                }
                if (item is not Keyword keyword) continue;
                string op=keyword.Value;
                // The static exporter uses image XObjects. If that changes,
                // preserve an inline-image program intact, including its data.
                if (op=="BI") return false;
                string? group=op switch
                {
                    "Do"=>"XObject", "gs"=>"ExtGState", "Tf"=>"Font", "sh"=>"Shading",
                    "CS" or "cs"=>"ColorSpace", "SCN" or "scn"=>"Pattern", "BDC" or "DP"=>"Properties",
                    _=>null
                };
                if (group!=null && name!=null) Use(group,name,nameAt);
                name=null;
                if (lexer.Position-last<SegmentBytes ||
                    op is not ("Q" or "ET" or "f" or "F" or "f*" or "S" or "s" or "B" or "B*" or
                        "b" or "b*" or "n" or "Do" or "sh")) continue;
                lexer.Skip();
                if (data.Length-lexer.Position>=4096)
                {
                    cuts.Add(lexer.Position);
                    last=lexer.Position;
                }
            }
        }
    }
}
