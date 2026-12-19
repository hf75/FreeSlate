namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    internal static void LinearizeStatic(MemoryStream plain,Stream destination,string version,
        int openingPage,CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        if (plain.Length > Limit) throw new InvalidDataException("Linearized PDF size limit.");
        plain.Capacity = (int)plain.Length;
        var source = new PdfFile(plain.GetBuffer(),null,null);
        if (source.Version != version || version is not ("1.7" or "2.0") ||
            source.IsEncrypted || source.visited.Count != 1 || source.lastTableTrailer < 0 ||
            source.trailer.Get("Prev") != null || source.trailer.Get("XRefStm") != null ||
            source.index.Count >= 250_000 || source.Warnings.Count != 0)
            throw new InvalidDataException("Unexpected static export format.");
        new LinearExport(source,openingPage,token).Write(destination);
    }

    sealed partial class LinearExport
    {
        internal void Write(Stream destination)
        {
            ReadPages();
            Organise();
            using var output = new MemoryStream();
            var writer = new ValueWriter(output);
            var positions = new int[hint+1];
            var lengths = new int[hint+1];
            int main = 0, table = 0, end = 0, total = 0;
            string identifier = Guid.NewGuid().ToString("N");

            int At() => checked((int)output.Position);
            void Ascii(FormattableString value) => writer.Ascii(FormattableString.Invariant(value));
            void Object(int id,object? value)
            {
                token.ThrowIfCancellationRequested();
                positions[id] = At();
                Ascii($"{id} 0 obj\n");
                ObjectPlan.WriteObject(output,value);
                lengths[id] = At()-positions[id];
            }
            void Rows(int begin,int until)
            {
                for (int id=begin;id<until;id++)
                {
                    if ((id & 255) == 0) token.ThrowIfCancellationRequested();
                    Ascii($"{positions[id]:D10} 00000 n \n");
                }
            }

            // All variable physical positions occupy fixed-width fields.
            // Rewriting the prefix therefore leaves the catalog in place.
            int Prefix()
            {
                output.Position = 0;
                Ascii($"%PDF-{source.Version}\n%");
                output.Write([0xd3,0xeb,0xe9,0xe1,10]);
                positions[parameters] = At();
                Ascii($"{parameters} 0 obj\n<< /Linearized 1.0 /L {total:D10} /H [{positions[hint]:D10} {lengths[hint]:D10}]");
                Ascii($" /O {numbers[pages[0].Id]} /E {end:D10} /N {pages.Count} /T {table:D10} /P {openingPage-1} >>\nendobj\n");
                int firstIndex = At();
                Ascii($"xref\n{parameters} {hint+1-parameters}\n");
                Rows(parameters,hint+1);
                Ascii($"trailer\n<< /Size {hint+1} /Root {catalog} 0 R");
                if (source.Version == "1.7") Ascii($" /Info {metadata} 0 R");
                Ascii($" /ID [<{identifier}> <{identifier}>] /Prev {main:D10} >>\nstartxref\n0\n%%EOF\n");
                return firstIndex;
            }

            int front = Prefix();
            var root = new Dict { ["Type"] = "Catalog", ["Pages"] = new Reference(tree,0) };
            if (source.Version == "2.0") root["Metadata"] = new Reference(metadata,0);
            if (openingPage != 1) root["OpenAction"] = new object[] { new Reference(numbers[pages[0].Id],0), "Fit" };
            Object(catalog,root);
            int beforeHint = At();

            foreach (var page in pages)
            {
                foreach (int id in page.Objects)
                {
                    var value = Remap(objects[id]);
                    if (id == page.Id) ((Dict)value!)["Parent"] = new Reference(tree,0);
                    Object(numbers[id],value);
                }
                if (page == pages[0]) end = At();
            }
            foreach (int id in shared) Object(numbers[id],Remap(objects[id]));
            var kids = new object[pages.Count];
            foreach (var page in pages) kids[page.Page-1] = new Reference(numbers[page.Id],0);
            Object(tree,new Dict { ["Type"] = "Pages", ["Count"] = pages.Count, ["Kids"] = kids });
            Object(metadata,objects[propertiesId]);

            // Table positions above are logical, as required by F.4. Insert
            // the primary hint exactly once. Only physical offsets change.
            int otherEnd = At();
            Object(hint,Hints(positions,lengths));
            token.ThrowIfCancellationRequested();
            if (output.Length > Limit) throw new InvalidDataException("Linearized PDF size limit.");
            var bytes = output.GetBuffer();
            int shift = lengths[hint];
            var packet = bytes.AsSpan(otherEnd,shift).ToArray();
            bytes.AsSpan(beforeHint,otherEnd-beforeHint).CopyTo(bytes.AsSpan(beforeHint+shift));
            packet.CopyTo(bytes,beforeHint);
            positions[hint] = beforeHint;
            for (int id=1;id<hint;id++)
                if (positions[id] >= beforeHint) positions[id] += shift;
            end += shift;

            main = At();
            Ascii($"xref\n0 {parameters}\n");
            table = At()-1;
            output.Write("0000000000 65535 f \n"u8);
            Rows(1,parameters);
            Ascii($"trailer\n<< /Size {parameters} >>\nstartxref\n{front}\n%%EOF\n");
            total = At();
            if (total > Limit || Prefix() != front || At() != positions[catalog])
                throw new InvalidDataException("Linearized PDF prefix or size limit.");
            token.ThrowIfCancellationRequested();
            output.WriteTo(destination);
        }
    }
}
