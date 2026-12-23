using System.Globalization;
using System.Text;

namespace FreeSlate.Mashup;

/// <summary>
/// What a formula learns of its surroundings and says to them: the region (<c>Culture</c>), addresses of the web taken
/// apart and put together (<c>Uri</c>), traces, variables, versions.
/// </summary>
static class SurroundingsLibrary
{
    public static void Add(LibraryBuilder to)
    {
        to.Value("Culture.Current", engine => MText.Of(engine.Culture.Name));
        to.Choices("TraceLevel", ("Critical", 1), ("Error", 2), ("Warning", 4), ("Information", 8), ("Verbose", 16));
        to.Function("Diagnostics.Trace", "(traceLevel as number, message as anynonnull, value as any, optional delayed as nullable logical) as any", c =>
        {
            // There is nobody who reads the message here.
            if (c[1] is not MText)
                throw MException.NotOfType(c[1], MType.Text);
            return c.Logical(3) ? (c[2] as MFunction ?? throw MException.NotOfType(c[2], MType.Function)).Invoke() : c[2];
        });
        to.Function("Diagnostics.ActivityId", "() as nullable text", c => MText.Of(c.Engine.Activity));
        to.Function("Diagnostics.CorrelationId", "() as nullable text", _ => MText.Empty);
        to.Function("Variable.Value", "(identifier as text) as any", c => throw MException.Expression($"There is no variable \"{c.Text(0)}\" here."));
        to.Function("Variable.ValueOrDefault", "(identifier as text, optional defaultValue as any) as any", c => c[1]);
        // The version of the language whose answers this library follows.
        to.Function("Module.Versions", "() as record", _ => (MRecord)new MRecord(("Core", MText.Of("2.160.1228.0"))).WithType(MRecordType.Of(MKeys.Of("Core"), [MType.Text])));
        Addresses(to);
    }

    // --- Addresses ------------------------------------------------------------------------------------------------

    static void Addresses(LibraryBuilder to)
    {
        to.Function("Uri.EscapeDataString", "(data as text) as text", c => MText.Of(Uri.EscapeDataString(c.Text(0))));
        to.Function("Uri.BuildQueryString", "(query as record) as text", c => MText.Of(Query(c.Record(0))));
        to.Function("Uri.Combine", "(baseUri as text, relativeUri as text) as text", c =>
        {
            var from = Absolute(c.Text(0)) ?? throw NoAddress(c[0]);
            return Uri.TryCreate(c.Text(1), UriKind.Relative, out var to) && Uri.TryCreate(from, to, out var both) ? MText.Of(both.AbsoluteUri) : throw NoAddress(c[1]);
        });
        to.Function("Uri.Parts", "(absoluteUri as text) as [Scheme = text, Host = text, Port = number, Path = text, Query = record, Fragment = text, UserName = text, Password = text]", c =>
        {
            var address = Absolute(c.Text(0)) ?? throw NoAddress(c[0]);
            var user = address.UserInfo.Split(':', 2);
            return new MRecord(("Scheme", MText.Of(address.Scheme)), ("Host", MText.Of(address.Host)), ("Port", MNumber.Of(address.Port)), ("Path", MText.Of(address.AbsolutePath)),
                ("Query", Query(address.Query)), ("Fragment", MText.Of(address.Fragment is ['#', .. var rest] ? rest.Replace("#", "%23") : "")), ("UserName", MText.Of(user[0])),
                ("Password", MText.Of(user.Length > 1 ? user[1] : "")));
        });
    }

    static MException NoAddress(MValue text) => MException.Format("The text is no address of this kind.", text);

    /// <summary>An address with a scheme; http where the text has none, also where a port stands behind the name of the host.</summary>
    static Uri? Absolute(string text)
    {
        if (text.Length == 0 || text[0] is '/' or '\\' && !text.StartsWith(@"\\"))
            return null;
        if (text.IndexOf(':') is var colon && colon > 0 && text.AsSpan(0, colon).Contains('.') && colon + 1 < text.Length && char.IsAsciiDigit(text[colon + 1]))
            text = "http://" + text;
        return Uri.TryCreate(text, UriKind.Absolute, out var address) || !text.Contains("://") && Uri.TryCreate("http://" + text, UriKind.Absolute, out address) ? address : null;
    }

    /// <summary>What stands behind the question mark of an address for the fields of a record.</summary>
    internal static string Query(MRecord query)
    {
        var text = new StringBuilder();
        for (var i = 0; i < query.Count; i++)
        {
            // A list stands for a name that comes several times.
            foreach (var value in query[i].Value is MList list ? list.Values : [query[i].Value])
            {
                text.Append(text.Length > 0 ? "&" : "").Append(Uri.EscapeDataString(query.Names[i])).Append('=')
                    .Append(Uri.EscapeDataString((value as MText ?? throw MException.NotOfType(value, MType.Text)).Text));
            }
        }
        return text.ToString();
    }

    /// <summary>The fields of a query; values of one name stand in one text, with commas between them.</summary>
    static MRecord Query(string query)
    {
        var (names, values) = (new List<string>(), new List<string>());
        foreach (var part in query.TrimStart('?').Split('&'))
        {
            if (query.Length <= 1)
                break;
            var sides = part.Replace('+', ' ').Split('=', 2);
            if (sides.Length != 2)
                throw NoAddress(MText.Of(query));
            var (name, value) = (Uri.UnescapeDataString(sides[0]), Uri.UnescapeDataString(sides[1]));
            if (names.IndexOf(name) is var at && at >= 0)
            {
                values[at] += "," + value;
                continue;
            }
            names.Add(name);
            values.Add(value);
        }
        var keys = MKeys.Unique([.. names]);
        var record = new MRecord(keys, [.. values.Select(MText.Of)]);
        return keys.Count == 0 ? record : (MRecord)record.WithType(MRecordType.Of(keys, [.. names.Select(_ => MType.Text)]));
    }
}
