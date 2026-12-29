namespace FreeSlate.Pdf;

/// <summary>New indirect objects are numbered consecutively. A patch holds
/// only the keys to replace. Null deletes an existing key. All other bytes
/// in a source dictionary are retained by the incremental writer.</summary>
// A complete new file holds every object of its sources, so it has the
// limits of a whole file instead of those of a single update.
sealed class ObjectPlan(int first,bool whole = false)
{
    internal int First => first;
    internal Reference? NewInfo;
    // Whether the document loses its properties and gets an identifier that has nothing to do with the old one.
    internal bool Anonymous;
    // Whether the step is one although it changes no object, because the file is written anew.
    internal bool Anew;
    internal readonly SortedDictionary<int,Dict> Changed = [];
    internal readonly List<object?> Added = [];
    // Replacing an array and recycling a previously freed number do not
    // change Size. Released references still carry their old generation.
    internal readonly Dictionary<Reference,object?[]> Arrays = [];
    internal readonly Dictionary<Reference,Dict> Reused = [];
    internal readonly HashSet<Reference> Released = [];
    // Existing objects with another value altogether. One that is null takes
    // its object out: whatever refers to it reads null as well (7.3.10).
    internal readonly Dictionary<Reference,object?> Redefined = [];
    internal bool Empty => !Anonymous && !Anew && Changed.Count == 0 && Added.Count == 0 && Arrays.Count == 0 &&
        Reused.Count == 0 && Released.Count == 0 && Redefined.Count == 0;
    // Nothing of what was planned is to be done.
    internal void Clear()
    {
        (NewInfo,Anonymous,Anew) = (null,false,false);
        Changed.Clear();
        Added.Clear();
        Arrays.Clear();
        Reused.Clear();
        Released.Clear();
        Redefined.Clear();
    }

    internal int Size => checked(first+Added.Count);
    long budget = whole ? 4L*PdfFile.Limit : PdfFile.Limit;

    internal Reference Add(object? item)
    {
        if (Size >= 2_000_000 || !whole && Added.Count >= 250_000 ||
            item is Dict { Stream:{ } data } && (budget -= data.Length) < 0)
            throw new InvalidDataException("PDF new object limit.");
        var reference = new Reference(Size,0);
        Added.Add(item);
        return reference;
    }

    internal Dict Patch(Dict owner)
    {
        if (owner.Number is not int id || id <= 0 || id >= first)
            throw new InvalidDataException("Expected an existing indirect PDF object.");
        if (!Changed.TryGetValue(id,out var patch))
            Changed.Add(id,patch = new Dict());
        return patch;
    }

    internal static Dict Copy(Dict? source,params string[] omit)
    {
        var dict = new Dict();
        if (source != null)
            foreach (var (key,value) in source)
                if (!omit.Contains(key,StringComparer.Ordinal)) dict.Add(key,value);
        return dict;
    }

    internal static void WriteObject(MemoryStream output, object? item, Func<byte[],byte[]>? protect = null,
        Func<byte[],byte[]>? encryptStream = null, bool whole = false)
    {
        var writer = new PdfFile.ValueWriter(output,protect,whole);
        if (item is Dict { Stream: { } raw } stream)
        {
            var bytes = encryptStream == null ? raw : encryptStream(raw);
            var header = Copy(stream);
            header["Length"] = bytes.Length;
            writer.Write(header);
            if (output.Length + bytes.Length + 32 > (whole ? PdfFile.ValueWriter.WholeLimit : PdfFile.Limit))
                throw new InvalidDataException("PDF stream write limit.");
            output.Write("\nstream\n"u8);
            output.Write(bytes);
            output.Write("\nendstream"u8);
        }
        else writer.Write(item);
        output.Write("\nendobj\n"u8);
    }
}

sealed partial class PdfFile
{
    internal bool NewMetadataClear => security?.NewMetadataClear == true;

    internal ObjectPlan CreatePlan()
    {
        if (trailer.Get("Size") is not double count || count < 1 || count > 2_000_000 || count != (int)count)
            throw new InvalidDataException("Invalid trailer size.");
        return new((int)count);
    }

    internal Reference ReferenceTo(Dict d)
    {
        if (d.Number is not int id || !index.TryGetValue(id,out var location) || location.Offset < 0)
            throw new InvalidDataException("Expected an indirect PDF dictionary.");
        return new(id,location.Generation);
    }
}
