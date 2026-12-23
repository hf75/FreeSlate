namespace FreeSlate.Mashup;

/// <summary>JSON, read and written (<c>Json</c>).</summary>
static class JsonLibrary
{
    public static void Add(LibraryBuilder to)
    {
        to.Function("Json.Document", "(jsonText as any, optional encoding as nullable number) as any", c => c[0] switch
        {
            MNull => MNull.Value,
            MText text => JsonReader.Read(text.Text, c.Engine.Cancellation),
            MBinary => JsonReader.Read(TextCode.Text(c, 0, 1), c.Engine.Cancellation),
            _ => throw MException.Expression("JSON is a text or the bytes of one.", c[0]),
        });
        to.Function("Json.FromValue", "(value as any, optional encoding as nullable number) as binary", c =>
        {
            var code = TextCode.Of(c, 1);
            return new MBinary(code.GetBytes(JsonWriter.Write(c[0], c.Engine.Cancellation)));
        });
        to.Function("Json.SchemaFromType", "(type as type, optional options as nullable [optional SchemaVersion = nullable text, optional MaxDepth = nullable Int32.Type]) as record",
            c => JsonSchema.Of(c.Type(0), c[1] as MRecord));
    }
}
