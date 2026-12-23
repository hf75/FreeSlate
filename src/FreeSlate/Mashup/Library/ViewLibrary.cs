namespace FreeSlate.Mashup;

/// <summary>
/// Views (<c>Binary.View</c>): values that ask functions of a formula for what is done to them, so that a formula can
/// have a source of data do it. A function that is not there, or ends in an error, leaves it to what is always done.
/// </summary>
static class ViewLibrary
{
    public static void Add(LibraryBuilder to)
    {
        to.Function("Binary.View", "(binary as nullable binary, handlers as record) as binary", c =>
        {
            var (binary, handlers) = (c[0] as MBinary, c.Record(1));
            return binary != null || handlers.Names.Contains("GetStream") ? new BinaryView(binary, handlers) : throw MException.Expression("A view of nothing needs a function GetStream.", handlers);
        });
        // What these say belongs to a view matters only to views whose functions raise the errors.
        to.Function("Binary.ViewError", "(errorRecord as record) as record", c => c.Record(0) is var record && record.Find("Reason") != null ? record : throw MException.NoField(record, "Reason"));
        to.Function("Binary.ViewFunction", "(function as function) as function", c => c[0]);
    }

    /// <summary>What a function of a view gives; null where there is none or it ends in an error.</summary>
    static MValue? Asked(MRecord handlers, string name, params MValue[] arguments)
    {
        if (handlers.Find(name) is not { } handler)
            return null;
        var function = handler as MFunction ?? throw MException.NotOfType(handler, MType.Function);
        return Tree.Worked(() => function.Invoke(arguments));
    }

    /// <summary>
    /// Bytes that ask. Only the function for the bytes themselves counts with its errors; of the others an error or a value
    /// of another kind leaves it to what the bytes under the view do (measured).
    /// </summary>
    sealed class BinaryView(MBinary? of, MRecord handlers) : MBinary(() => Read(of, handlers))
    {
        static byte[] Read(MBinary? of, MRecord handlers)
        {
            if (handlers.Find("GetStream") is not { } handler)
                return of!.Bytes;
            var read = (handler as MFunction ?? throw MException.NotOfType(handler, MType.Function)).Invoke();
            return (read as MBinary ?? throw MException.NotOfType(read, MType.Binary)).Bytes;
        }

        internal override MValue Length => Asked(handlers, "GetLength") as MNumber ?? of?.Length ?? base.Length;

        internal override MBinary Range(int from, int? count) =>
            Asked(handlers, "OnRange", MNumber.Of(from), count == null ? MNull.Value : MNumber.Of(count.Value)) as MBinary ?? of?.Range(from, count) ?? base.Range(from, count);
    }
}
