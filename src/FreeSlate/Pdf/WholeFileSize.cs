using System.Security.Cryptography;

namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // What makes a complete file smaller without a loss: Flate in place of
    // no compression or of the old text encodings, and one object for equal values.
    internal sealed partial class WholeFile
    {
        void Compress(Dict copy,Dict source)
        {
            // An XMP packet stays readable for programs that only search for it.
            if (copy.ExplicitCryptFilter != null || copy.Get("F") != null || copy.Get("Type") is "Metadata" ||
                copy.Stream is not { Length:>32 } stored) return;
            object?[] Items(string key) => objects.Resolve(source.Get(key)) switch { null => [], object?[] list => list, var one => [one] };
            var filters = Items("Filter");
            var parameters = Items("DecodeParms");
            if (stream(0) == "Crypt") return;
            var data = stored;
            Dict? prediction = null;
            int at = 0;
            try
            {
                for (; at < filters.Length && prediction == null; at++)
                {
                    var options = objects.Dictionary(parameters.ElementAtOrDefault(at));
                    int Number(string key,int fallback) => objects.Resolve(options?.Get(key)) is double n ? (int)n : fallback;
                    if (stream(at) is "ASCIIHexDecode" or "AHx") data = Lexer.Unhex(data);
                    else if (stream(at) is "ASCII85Decode" or "A85") data = file.Base85(data);
                    else if (stream(at) is "RunLengthDecode" or "RL") data = file.Runs(data);
                    else if (stream(at) is "LZWDecode" or "LZW")
                    {
                        data = file.Lzw(data,Number("EarlyChange",1));
                        // The rows stay predicted. Flate undoes that in the same way.
                        if (Number("Predictor",1) > 1)
                            prediction = new Dict
                            {
                                ["Predictor"] = Number("Predictor",1), ["Colors"] = Number("Colors",1),
                                ["BitsPerComponent"] = Number("BitsPerComponent",8), ["Columns"] = Number("Columns",1)
                            };
                    }
                    else break;
                }
            }
            catch (Exception ex) when (ex is InvalidDataException or NotSupportedException) { return; }
            if (at == 0 && filters.Length > 0) return;
            var names = filters.Skip(at).Select(Convert).ToList();
            var values = Enumerable.Range(at,filters.Length-at).Select(i => Convert(parameters.ElementAtOrDefault(i))).ToList();
            if (names.Count == 0 || prediction != null)
            {
                data = FilterWriter.Encode(data,[new("FlateDecode")],token);
                names.Insert(0,"FlateDecode");
                values.Insert(0,prediction);
            }
            if (data.Length >= stored.Length) return;
            copy.Stream = data;
            SetFilters(copy,[..names],[..values]);

            string stream(int i) => i < filters.Length ? objects.Name(filters[i]) : "";
        }

        // Fonts, pictures, colour spaces and resources only describe values.
        // Pages, annotations, fields, layers and tags are things of their own,
        // even if two of them hold the same entries.
        static bool IsValue(object? item)
        {
            switch (item)
            {
                case Dict { Stream:not null } stream:
                    return stream.Get("Type") is not "Metadata" && stream.ExplicitCryptFilter == null && !stream.ClearMetadata;
                case Dict d:
                    return d.Get("Type") is "Font" or "FontDescriptor" or "ExtGState" or "Encoding" or "Halftone" ||
                        d.Get("FunctionType") != null || d.Get("ShadingType") != null || d.Get("PatternType") != null ||
                        d.Count > 0 && d.Keys.All(k => k is "Font" or "XObject" or "ExtGState" or "ColorSpace" or
                            "Pattern" or "Shading" or "ProcSet" or "Properties");
                case object?[] items:
                    return items.FirstOrDefault() is "ICCBased" or "CalRGB" or "CalGray" or "Lab" or "Indexed" or "Separation" or "DeviceN" ||
                        items.Length >= 8 && items.All(i => i is double or int || i is object?[] inner && inner.All(n => n is double or int));
                default: return false;
            }
        }

        // Equal leaves make their owners equal in turn. Each round merges at least
        // one more level, from the font file up to the resources of a page.
        (ObjectPlan,Reference,Reference?) MergeEqual(ObjectPlan source,Reference top,Reference? properties)
        {
            int count = source.Added.Count;
            var same = Enumerable.Range(0,count+1).ToArray();
            var streams = new byte[]?[count+1];
            var values = source.Added.Select(IsValue).ToArray();
            using var buffer = new MemoryStream();
            bool merged = false;
            for (int round = 0; round < 32; round++)
            {
                var known = new Dictionary<string,int>();
                bool changed = false;
                for (int id = 1; id <= count; id++)
                {
                    if (!values[id-1] || same[id] != id) continue;
                    Charge();
                    var item = source.Added[id-1];
                    buffer.SetLength(0);
                    // One writer an object. Its limits hold for that object alone.
                    new ValueWriter(buffer,whole:true).Write(Ordered(item));
                    if (item is Dict { Stream:{ } bytes }) buffer.Write(streams[id] ??= SHA256.HashData(bytes));
                    var digest = System.Convert.ToHexString(SHA256.HashData(buffer.GetBuffer().AsSpan(0,(int)buffer.Length)));
                    if (known.TryAdd(digest,id)) continue;
                    same[id] = known[digest];
                    changed = merged = true;
                }
                if (!changed) break;
            }
            if (!merged) return (source,top,properties);
            for (int id = 1; id <= count; id++)
                while (same[same[id]] != same[id]) same[id] = same[same[id]];
            var next = new int[count+1];
            int number = 1;
            for (int id = 1; id <= count; id++) if (same[id] == id) next[id] = number++;
            var result = new ObjectPlan(1,whole:true);
            for (int id = 1; id <= count; id++) if (same[id] == id) result.Add(Renumber(source.Added[id-1]));
            return (result,Moved(top),properties is { } r ? Moved(r) : null);

            Reference Moved(Reference r) => new(next[same[r.Id]],0);

            object? Renumber(object? value)
            {
                switch (value)
                {
                    case Reference r: return Moved(r);
                    case object?[] items: return System.Array.ConvertAll(items,Renumber);
                    case Dict d:
                        var copy = new Dict { Stream = d.Stream, ExplicitCryptFilter = d.ExplicitCryptFilter, ClearMetadata = d.ClearMetadata };
                        foreach (var (key,item) in d) copy.Add(key,Renumber(item));
                        return copy;
                    default: return value;
                }
            }

            object? Ordered(object? value)
            {
                switch (value)
                {
                    case Reference r:
                        int id = r.Id;
                        while (same[id] != id) id = same[id];
                        return new Reference(id,0);
                    case object?[] items: return System.Array.ConvertAll(items,Ordered);
                    case Dict d:
                        var copy = new Dict();
                        foreach (var (key,item) in d.OrderBy(p => p.Key,StringComparer.Ordinal)) copy.Add(key,Ordered(item));
                        return copy;
                    default: return value;
                }
            }
        }
    }
}
