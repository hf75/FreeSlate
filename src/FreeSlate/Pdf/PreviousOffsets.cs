namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // Keep this lookup scoped to one classic table and its XRefStm. A
    // missing previous offset cannot be found by searching for older EOF
    // markers or by consulting the latest merged cross-reference index.
    sealed class LocalPrevious(Reference key)
    {
        public readonly Reference Key = key;
        public bool Ready = true;
        Func<int,Address?>? supplemental;

        public void Supplement(double[] ranges, int limit, Func<int,Address> row)
        {
            Ready = true;
            supplemental = id =>
            {
                if (id > limit) return new Address(-1,-1);
                int passed = 0;
                Address? result = null;
                for (int i=0;i<ranges.Length;i+=2)
                {
                    int delta = id-(int)ranges[i], count = (int)ranges[i+1];
                    if (delta >= 0 && delta < count)
                    {
                        if (result != null) return new Address(-1,-1);
                        result = row(passed+delta);
                    }
                    passed += count;
                }
                return result;
            };
        }

        public Address? Lookup(Reference target, List<(int Id, Address Address)> rows, int limit)
        {
            if (!Ready || target.Id <= 0 || target.Id > limit) return null;
            Address? table = null;
            foreach (var (id,address) in rows)
            {
                if (id != target.Id) continue;
                if (table != null) return null;
                table = address;
            }
            var other = supplemental?.Invoke(target.Id);
            // A free placeholder may precede a hidden object. Conflicting
            // live anchors are insufficient evidence for a revision link.
            if (other != null && table is { Offset:>=0 } && other != table) return null;
            var found = other ?? table;
            return found is { Offset:>=0 } current && current.Generation == target.Generation ? current : null;
        }
    }

    static bool LocalBootstrapFilters(Dict stream,bool encrypted=false)
    {
        if (stream.Get("F") != null || StoredReferences(stream.Get("DecodeParms")).Any()) return false;
        static bool Direct(object? name) => name is "ASCIIHexDecode" or "ASCII85Decode" or
            "RunLengthDecode" or "FlateDecode" or "LZWDecode";
        return stream.Get("Filter") switch
        {
            null => true,
            object?[] filters => filters.Length is > 0 and <= 16 &&
                (encrypted && filters[0] is "Crypt" ? filters.Skip(1).All(Direct) : filters.All(Direct)),
            var name => Direct(name) || encrypted && name is "Crypt"
        };
    }

    // Ordinary reading may recover a damaged stream or defer an indirect
    // Length check. Such a recovery cannot anchor a previous revision.
    bool LocalDirectory(Dict section) =>
        section.Stream != null && IntegerValue(section.Get("Length")) &&
        (double)section["Length"]! == section.Stream.Length && IntegerValue(section.Get("Size"),1) &&
        section.Get("W") is object?[] sizes && sizes.All(value=>IntegerValue(value)) &&
        (section.Get("Index") == null ||
            section.Get("Index") is object?[] ranges && ranges.All(value=>IntegerValue(value))) &&
        LocalBootstrapFilters(section);

    int? LocalPreviousValue(LocalPrevious link,List<(int Id,Address Address)> rows,int end,int limit,
        Dict section,Func<Security?>? protection)
    {
        int lookupBudget = 32_000_000;
        Lexer? Open(Reference target)
        {
            if ((lookupBudget -= rows.Count+1) < 0) throw new InvalidDataException("PDF local directory lookup limit.");
            if (link.Lookup(target,rows,limit) is not { Container:0 } address || address.Offset >= end)
                return null;
            var lex = new Lexer(data,address.Offset) { End=end };
            return lex.Integer() == target.Id && lex.Integer() == target.Generation && lex.Take("obj"u8) ? lex : null;
        }

        int? Integer(Reference target)
        {
            if (Open(target) is not { } lex) return null;
            int value = lex.Integer();
            return lex.Take("endobj"u8) ? value : null;
        }

        if (link.Lookup(link.Key,rows,limit) is not { } member) return null;
        if (member.Container == 0) return Integer(link.Key);
        if (member.Container == link.Key.Id || Open(new Reference(member.Container,0)) is not { } owner)
            return null;
        bool encrypted=trailer.Get("Encrypt")!=null;
        var keys = new HashSet<string>();
        bool duplicate = false;
        owner.OuterDictionaryKey = key => duplicate |= !keys.Add(key);
        var reals = new HashSet<object>(ReferenceEqualityComparer.Instance);
        owner.IntegralRealRead = value => reals.Add(value);
        int? Number(object? value) => value switch
        {
            Reference r => Integer(r),
            double d when d >= 0 && d <= int.MaxValue && d == Math.Truncate(d) && !reals.Contains(value) => (int)d,
            _ => null
        };
        if (owner.Read() is not Dict stream || duplicate || stream.Get("Type") is not "ObjStm" ||
            stream.Get("F") != null || Number(stream.Get("Length")) is not int length ||
            Number(stream.Get("N")) is not int count || Number(stream.Get("First")) is not int first ||
            count is < 1 or > 1_000_000 || member.Offset >= count || length > Limit ||
            !owner.Take("stream"u8)) return null;
        if (owner.Peek == 13) owner.Position++;
        if (owner.Peek != 10) return null;
        int start = ++owner.Position;
        if (length > end-start) return null;
        owner.Position += length;
        if (owner.Peek == 13) owner.Position++;
        if (owner.Peek == 10) owner.Position++;
        if (!data.AsSpan(owner.Position,end-owner.Position).StartsWith("endstream"u8) ||
            !owner.Take("endstream"u8) || !owner.Take("endobj"u8)) return null;

        // Resolve only direct local objects in this same section. References
        // to an older or compressed operand cannot justify following Prev.
        int operands=4096;
        var active=new HashSet<Reference>();
        object? Operand(object? value,int depth=0)
        {
            if (--operands<0 || depth>64) throw new InvalidDataException("PDF local filter operand limit.");
            if (value is Reference id)
            {
                if (!active.Add(id) || Open(id) is not { } input)
                    throw new InvalidDataException("Unresolved PDF local filter operand.");
                var inner=input.Read();
                if (!input.Take("endobj"u8)) throw new InvalidDataException("Invalid PDF local filter object.");
                object? result=Operand(inner,depth+1);
                active.Remove(id);
                return result;
            }
            if (value is object?[] items)
            {
                if (items.Length>operands) throw new InvalidDataException("PDF local filter operand limit.");
                for (int i=0;i<items.Length;i++) items[i]=Operand(items[i],depth+1);
            }
            else if (value is Dict parameters)
            {
                if (parameters.Count>operands) throw new InvalidDataException("PDF local filter operand limit.");
                foreach (var key in parameters.Keys.ToArray())
                    parameters[key]=Operand(parameters[key],depth+1);
            }
            else if (value is not (null or bool or double or string))
                throw new InvalidDataException("Invalid PDF local filter parameter.");
            return value;
        }
        foreach (string key in new[]{"Filter","DecodeParms"})
            if (stream.Get(key) is { } raw) stream[key]=Operand(raw);
        if (!LocalBootstrapFilters(stream,encrypted)) return null;

        Charge(length);
        stream.Stream=data.AsSpan(start,length).ToArray();
        if (encrypted)
        {
            // Resolve the authenticated trailer only. Before accessing the
            // handler check that the section itself supplies the same anchor
            // and permanent file ID. Do not recover, import or guess either.
            if (protection==null || !SameDeclaration(section.Get("Encrypt"),trailer.Get("Encrypt")) ||
                section.Get("ID") is not object?[] { Length:2 } ids || ids[0] is not byte[] id ||
                ids[1] is not byte[] || trailer.Get("ID") is not object?[] { Length:2 } current ||
                !SameDeclaration(id,current[0])) return null;
            object? encryption=section.Get("Encrypt");
            if (encryption is Reference reference)
            {
                if (Open(reference) is not { } parameters ||
                    !index.TryGetValue(reference.Id,out var address) || address!=link.Lookup(reference,rows,limit))
                    return null;
                encryption=parameters.Read();
                if (!parameters.Take("endobj"u8)) return null;
            }
            if (encryption is not Dict { Stream:null } declaration || StoredReferences(declaration).Any() ||
                protection() is not { } handler) return null;
            // Decode a fresh, private stream object using its own object
            // number. No member gets a second round of string decryption.
            stream.Number=member.Container;
            handler.Decrypt(stream,new Reference(member.Container,0));
        }
        var contents = DecodeFilters(stream);
        if (first >= contents.Length || count > first/3) return null;

        // Verify the exact slot and its two boundaries. In particular,
        // disallow a second member with the requested object number.
        var header = new Lexer(contents) { End=first };
        var seen = new HashSet<int>();
        int begin = -1, stop = contents.Length, last = -1;
        for (int i=0;i<count;i++)
        {
            if ((i & 4095) == 0) diagnostics?.Cancellation.ThrowIfCancellationRequested();
            int id = header.Integer(), offset = header.Integer();
            if (id == 0 || id == member.Container || !seen.Add(id) ||
                (id == link.Key.Id) != (i == member.Offset) || offset >= contents.Length-first ||
                (i == 0 ? offset != 0 : offset <= last)) return null;
            if (i == member.Offset) begin = first+offset;
            if (i == member.Offset+1) stop = first+offset;
            last = offset;
        }
        if (header.Position == first) return null;
        header.Skip();
        if (header.Position != first || begin < 0 || Lexer.Space(contents[begin]) || contents[begin] == '%') return null;
        var token = new Lexer(contents,begin) { End=stop };
        int previous = token.Integer();
        token.Skip();
        return token.Position == stop ? previous : null;
    }
}
