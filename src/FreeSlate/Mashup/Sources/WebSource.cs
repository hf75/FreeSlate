using System.Buffers;
using System.Globalization;
using System.Net;
using System.Text;

namespace FreeSlate.Mashup;

/// <summary>
/// Addresses of the web, which the host answers for: what formulas ask of them is put together here, and what the answers
/// become. Measured with a small site on the same machine (questions/m/sources-web.txt) and with addresses nobody has
/// (sources-others.txt).
/// </summary>
static class WebSource
{
    const string Common = "optional Query = nullable record, optional ApiKeyName = nullable text, optional Headers = nullable record, optional Timeout = nullable duration, "
        + "optional ExcludedFromCacheKey = nullable list, optional IsRetry = nullable logical, optional ManualStatusHandling = nullable list, optional RelativePath = nullable text";

    static readonly MType Whence = LibraryBuilder.Type("[DataSourceKind = text, DataSourcePath = text, Url = text]");
    static readonly MFunctionType Itself = LibraryBuilder.Signature("() as any");

    public static void Add(LibraryBuilder to)
    {
        to.Function("Web.Contents", $"(url as text, optional options as nullable [{Common}, optional Content = nullable binary]) as binary", c =>
        {
            var options = c.Options(1, "Query");
            var content = options.Option("Content") as MBinary;
            // That a text is no address shows when it is looked for there; only without anything to look for at once.
            if (Address(c, 0) is not { } address)
                return new MBinary(() => throw NoAddress(c, 0));
            var asked = Asked(c, address, content == null ? "GET" : "POST", options, content);
            var url = asked.Request.Url;
            // Nothing is asked for before somebody looks into the bytes, or at what is told of them.
            return new MBinary(() => asked.Answer.Value.Content).WithMetadata(new MRecord(
                ("Content.Type", MDelayed.Of(() => MText.Of(KindOf(asked.Answer.Value)))),
                ("Content.Uri", MFunction.Of(Itself, _ => MText.Of(url))), ("Content.Name", MText.Of(address.Host)),
                ("Headers", MDelayed.Of(() => Headers(asked.Any.Value, true))), ("Request.Options", c[1] is MRecord given ? given : MNull.Value),
                ("Response.Status", MDelayed.Of(() => MNumber.Of(asked.Any.Value.Status)))));
        });
        to.Function("Web.Headers", $"(url as text, optional options as nullable [{Common}]) as record", c =>
        {
            // A request for headers sends nothing: the content is an error by itself (measured).
            if ((c[1] as MRecord)?.Option("Content") is { } content)
                throw MException.Expression("A request for headers takes no content.", content);
            var options = c.Options(1, "Query");
            var answer = Asked(c, Address(c, 0) ?? throw NoAddress(c, 0), "HEAD", options, null).Answer.Value;
            return Headers(answer, false).WithMetadata(new MRecord(("Response.Status", MNumber.Of(answer.Status))));
        });
        to.Function("Web.BrowserContents", "(url as text, optional options as nullable [optional ApiKeyName = nullable text, optional WaitFor = nullable [optional Selector = nullable text, optional Timeout = nullable duration]]) as text", Browsed);
        to.Function("WebAction.Request", $"(method as text, url as text, optional options as nullable [{Common}, optional Content = nullable binary]) as anynonnull", c =>
            throw (Address(c, 1)?.Scheme == "ftp" ? OnlyWeb(c, 1) : MException.Expression("Actions are not carried out here; Web.Contents reads an address.")));
    }

    // --- Requests -------------------------------------------------------------------------------------------------

    /// <summary>A request and its answer, which is asked for once, when somebody needs it.</summary>
    /// <param name="Request">The request.</param>
    /// <param name="Any">The answer whatever it is.</param>
    /// <param name="Answer">The same; an error where it is none to go on with.</param>
    readonly record struct Question(MashupRequest Request, Once<MashupResponse> Any, Once<MashupResponse> Answer);

    static Question Asked(Call call, Uri address, string method, MRecord options, MBinary? content)
    {
        if (address.Scheme == "ftp" && method == "HEAD")
            throw OnlyWeb(call, 0);
        if (address.Scheme == "ftp" && FirstOf("Headers", "Content", "Timeout") is { } unknown)
            throw MException.Expression($"The option \"{unknown}\" is there for http and https alone.", call[0]);
        var request = new MashupRequest
        {
            Url = Whole(address, options), Source = Place(address), Method = method, Content = content?.Bytes, Cancellation = call.Engine.Cancellation,
            Headers = Sent(options.Option("Headers") as MRecord ?? MRecord.Empty), Timeout = (options.Option("Timeout") as MDuration)?.Length, ApiKeyName = (options.Option("ApiKeyName") as MText)?.Text,
            IsRetry = options.Option("IsRetry") is MLogical { IsTrue: true }, NotInCacheKey = [.. (options.Option("ExcludedFromCacheKey") as MList)?.Values.OfType<MText>().Select(t => t.Text) ?? []],
        };
        var known = new HashSet<int>((options.Option("ManualStatusHandling") as MList)?.Values.Select(Call.Whole) ?? []);
        var any = new Once<MashupResponse>(() => Got(call, request));
        return new(request, any, new(() => any.Value is var answer && (answer.Status is >= 200 and < 300 || known.Contains(answer.Status)) ? answer : throw NotGiven(call, request, answer, address.Fragment)));

        string? FirstOf(params ReadOnlySpan<string> names)
        {
            foreach (var name in names)
            {
                if (options.Option(name) != null)
                    return name;
            }
            return null;
        }
    }

    /// <summary>What Excel knows an address by: all of it before the question mark.</summary>
    static string Place(Uri address) => address.Scheme == "ftp" ? address.AbsoluteUri : address.GetLeftPart(UriPartial.Path);

    /// <summary>
    /// The answer to a request, the one kept from before if it was made in this run already: Excel asks for an address once,
    /// however often formulas read there. That the server wants to know who asks, or does not let the user in, ends the run
    /// (all measured). Excel asks again on 429, 503 and 504, up to five times; here that is the host's affair.
    /// </summary>
    static MashupResponse Got(Call call, MashupRequest request)
    {
        var answers = call.Engine.Answers;
        if (request.IsRetry || answers.Of(request) is not { } answer)
            answers.Keep(request, answer = call.Ask(new Uri(request.Url).Scheme is "ftp" ? Detail(request, "") : MText.Of(request.Url), h => h.Send(request)));
        return answer.Status is not (401 or 403) ? answer : throw MException.NotLetIn($"\"{request.Url}\" does not let the user in ({answer.Status}).", Detail(request, ""));
    }

    /// <summary>
    /// The error of a server that has nothing to give. Its record has the address, the status and what the server calls it as
    /// the values of the message: formulas read the status there (<c>e[Message.Parameters]{1}</c>).
    /// </summary>
    static MException NotGiven(Call call, MashupRequest request, MashupResponse answer, string fragment)
    {
        var (url, reason) = (request.Url + fragment, string.IsNullOrEmpty(answer.Reason) ? ((HttpStatusCode)answer.Status).ToString() : answer.Reason);
        var detail = Detail(request, fragment);
        var message = $"\"{url}\" gave no content to {call.Function} ({answer.Status}): {reason}";
        return new MException("DataSource.Error", message, detail, MException.RecordOf(MText.Of("DataSource.Error").WithMetadata(Plain), MText.Of(message), detail,
            MText.Of($"\"#{{0}}\" gave no content to {call.Function} (#{{1}}): #{{2}}").WithMetadata(Plain), MList.Of([MText.Of(url), MNumber.Of(answer.Status).WithMetadata(Plain), MText.Of(reason)]), MNull.Value));
    }

    /// <summary>How Excel marks what tells nothing of a person.</summary>
    static readonly MRecord Plain = new(("Is.Pii", MLogical.False));

    static MRecord Detail(MashupRequest request, string fragment)
    {
        var kind = MText.Of(new Uri(request.Url).Scheme is "ftp" ? "Ftp" : "Web");
        return (MRecord)new MRecord(("DataSourceKind", kind.Text == "Web" ? kind.WithMetadata(Plain) : kind), ("DataSourcePath", MText.Of(request.Source ?? request.Url)), ("Url", MText.Of(request.Url + fragment))).WithType(Whence);
    }

    /// <summary>
    /// The address a formula names; null for a text that does not begin with its scheme, which is an error only when somebody
    /// reads there. A scheme with nothing behind it is one at once (all measured, as the kinds of errors are).
    /// </summary>
    static Uri? Address(Call call, int parameter)
    {
        var text = call.Text(parameter).Trim();
        var isWeb = text.StartsWith("http://", StringComparison.OrdinalIgnoreCase) || text.StartsWith("https://", StringComparison.OrdinalIgnoreCase) || text.StartsWith("ftp://", StringComparison.OrdinalIgnoreCase);
        if (isWeb && Uri.TryCreate(text, UriKind.Absolute, out var address))
            return address;
        return isWeb || text.Length == 0 ? throw MException.Format("The text is no address.", call[parameter]) : null;
    }

    static MException NoAddress(Call call, int parameter) => new("DataSource.Error", $"\"{call.Text(parameter)}\" is no address of the web.", call[parameter]);

    static MException OnlyWeb(Call call, int parameter) => MException.Expression("Only an address with http or https is asked for that.", call[parameter]);

    /// <summary>
    /// The address with what the options add to it: a further path, of which nothing leads out of the first one ("../b"
    /// behind "/a" is "/a/b"), then names with values; one the address has already gives way ("?a=1" with [a = "2"] is
    /// "?a=2"). An address of a file has no question mark: it becomes part of its name (all measured).
    /// </summary>
    static string Whole(Uri address, MRecord options)
    {
        // What stands behind # is for the reader of a page, not for a server; an address of a file keeps it.
        var parts = address.AbsoluteUri.Split('#', 2);
        var end = parts.Length > 1 && address.Scheme == "ftp" ? "#" + parts[1] : "";
        var (path, query) = Cut(parts[0]);
        if (options.Option("RelativePath") is MText further)
        {
            var (more, also) = Cut(Inside(address.Scheme, further));
            path = path.TrimEnd('/') + more;
            query = Joined(query, also);
        }
        if (options.Option("Query") is MRecord given)
        {
            var kept = query.Split('&', StringSplitOptions.RemoveEmptyEntries).Where(part => !given.Names.Contains(Uri.UnescapeDataString(part.Split('=')[0])));
            query = Joined(string.Join('&', kept), SurroundingsLibrary.Query(given));
        }
        return new Uri((query.Length > 0 ? path + "?" + query : path) + end).AbsoluteUri;

        static string Inside(string scheme, MText further)
        {
            var text = further.Text;
            var end = text.AsSpan().IndexOfAny(":/?#");
            // What stands behind two strokes is a server, which does not count.
            if (text.StartsWith("//", StringComparison.Ordinal))
                text = text.IndexOf('/', 2) is var next && next < 0 ? "" : text[next..];
            if (end > 0 && text[end] == ':' && Uri.CheckSchemeName(text[..end]) || !Uri.TryCreate($"{scheme}://localhost/{text.TrimStart('/', '\\')}", UriKind.Absolute, out var found))
                throw MException.Format("A relative path is no address of its own.", further);
            return found.PathAndQuery;
        }

        static (string Path, string Query) Cut(string text) => text.IndexOf('?') is var at && at < 0 ? (text, "") : (text[..at], text[(at + 1)..]);

        static string Joined(string one, string other) => one.Length > 0 && other.Length > 0 ? one + "&" + other : one + other;
    }

    static string Text(MValue value) => (value as MText ?? throw MException.NotOfType(value, MType.Text)).Text;

    /// <summary>
    /// The headers a request is sent with. Of names that differ in case alone the values go together; a character beyond the
    /// first 256 loses its upper half; some are not for formulas to say, and one is a moment (all measured).
    /// </summary>
    static List<KeyValuePair<string, string>> Sent(MRecord headers)
    {
        var sent = new List<KeyValuePair<string, string>>();
        for (var i = 0; i < headers.Count; i++)
        {
            var (name, value) = (headers.Names[i], headers[i].Value);
            if (name.Equals("If-Modified-Since", StringComparison.OrdinalIgnoreCase))
            {
                var moment = (value as MDateTime ?? throw MException.NotOfType(value, MType.Named["DateTime.Type"])).Moment;
                sent.Add(KeyValuePair.Create(name, moment.ToUniversalTime().ToString("r", CultureInfo.InvariantCulture)));
                continue;
            }
            var text = Text(value).Trim();
            if (name.Length == 0 || name.AsSpan().ContainsAnyExcept(OfNames))
                throw MException.Expression($"\"{name}\" is no name of a header.", value);
            if (name.ToUpperInvariant() is "HOST" or "CONTENT-LENGTH" or "DATE" or "PROXY-CONNECTION" or "TRANSFER-ENCODING")
                throw MException.Expression($"The header \"{name}\" is not for formulas to say.", value);
            if (name.Equals("Expect", StringComparison.OrdinalIgnoreCase))
                throw new MException("DataSource.Error", $"The header \"{name}\" is not for formulas to say.", value);
            if (text.AsSpan().ContainsAny('\r', '\n'))
                throw MException.Expression("The value of a header is one line.", value);
            if (text.Length == 0 && name.Equals("User-Agent", StringComparison.OrdinalIgnoreCase))
                continue;
            text = string.Create(text.Length, text, static (to, from) =>
            {
                for (var at = 0; at < to.Length; at++)
                    to[at] = (char)(from[at] & 0xFF);
            });
            if (sent.FindIndex(h => h.Key.Equals(name, StringComparison.OrdinalIgnoreCase)) is var known && known >= 0)
                sent[known] = KeyValuePair.Create(sent[known].Key, sent[known].Value + "," + text);
            else
                sent.Add(KeyValuePair.Create(name, text));
        }
        return sent;
    }

    static readonly SearchValues<char> OfNames = SearchValues.Create("!#$%&'*+-.^_`|~0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz");

    // --- Answers --------------------------------------------------------------------------------------------------

    static string? Header(MashupResponse answer, string name)
    {
        var values = answer.Headers.Where(h => h.Key.Equals(name, StringComparison.OrdinalIgnoreCase)).Select(h => h.Value).ToList();
        return values.Count == 0 ? null : string.Join(", ", values);
    }

    static string? Kind(MashupResponse answer) => Header(answer, "Content-Type");

    /// <summary>
    /// What an answer is: what it says, without what stands behind a semicolon, or what it looks like. Measured are a text
    /// (JSON, XML and tables with commas are no more than that), a page, a workbook and an empty answer; other bytes are
    /// decided like the empty one.
    /// </summary>
    static string KindOf(MashupResponse answer)
    {
        if (Kind(answer) is { } said)
            return said.Split(';')[0].Trim().ToLowerInvariant();
        var content = answer.Content.AsSpan();
        if (content.StartsWith("PK\u0003\u0004"u8) && content.IndexOf("xl/workbook.xml"u8) >= 0)
            return "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
        var start = content[..Math.Min(content.Length, 512)];
        if (start.IsEmpty || start.ContainsAnyInRange((byte)0, (byte)8))
            return "application/octet-stream";
        var text = Encoding.Latin1.GetString(start);
        return text.Contains("<html", StringComparison.OrdinalIgnoreCase) || text.Contains("<!doctype html", StringComparison.OrdinalIgnoreCase) ? "text/html" : "text/plain";
    }

    /// <summary>The headers of an answer that formulas see; all others are left out (measured with forty).</summary>
    static readonly string[] Seen =
    [
        "Accept-Ranges", "Age", "Allow", "Cache-Control", "Content-Language", "Content-Length", "Content-Location", "Content-Range", "Content-Type", "Date", "ETag", "Expires", "Location",
        "Proxy-Authenticate", "Server", "Vary", "Warning", "WWW-Authenticate",
    ];

    /// <summary>
    /// These headers, then all of them once more in small letters. With a content its type comes first, null where the answer
    /// says none (measured).
    /// </summary>
    static MRecord Headers(MashupResponse answer, bool isOfContent)
    {
        var found = Seen.Select(name => (Name: name, Value: Header(answer, name))).Where(h => h.Value != null || isOfContent && h.Name == "Content-Type").OrderBy(h => isOfContent && h.Name == "Content-Type" ? 0 : 1).ToList();
        var small = found.Where(h => h.Value != null).Select(h => (Name: h.Name.ToLowerInvariant(), h.Value)).OrderBy(h => h.Name, StringComparer.Ordinal);
        return new MRecord([.. found.Concat(small).Select(h => (h.Name, h.Value == null ? (MReference)MNull.Value : MText.Of(h.Value)))]);
    }

    // --- Pages ----------------------------------------------------------------------------------------------------

    /// <summary>The text of a page as a browser has it. An address without a scheme is one with https, and errors have a detail of their own (measured).</summary>
    static MValue Browsed(Call call)
    {
        var options = call[1] as MRecord ?? MRecord.Empty;
        if (options.Names.FirstOrDefault(n => n is not ("ApiKeyName" or "WaitFor")) is { } unknown)
            throw new MException("DataSource.Error", $"There is no option \"{unknown}\" here.", options.Option(unknown));
        var given = call.Text(0);
        if (!Uri.TryCreate(given.Contains("://", StringComparison.Ordinal) ? given : "https://" + given, UriKind.Absolute, out var address) || address.Scheme is not ("http" or "https"))
            throw MException.Format("The text is no address of a page.", call[0]);
        var (wait, url) = (options.Option("WaitFor") as MRecord, address.AbsoluteUri);
        var selector = wait?.Option("Selector") is { } wanted ? Text(wanted) : null;
        var request = new MashupRequest
        {
            Url = url, Source = url, IsBrowsed = true, WaitForSelector = selector, ApiKeyName = options.Option("ApiKeyName") is { } key ? Text(key) : null, Cancellation = call.Engine.Cancellation,
            Timeout = (wait?.Option("Timeout") as MDuration)?.Length ?? (selector != null ? TimeSpan.FromSeconds(30) : null),
        };
        var answer = call.Ask(Failed(0, "Unknown"), h =>
        {
            try
            {
                return h.Send(request);
            }
            catch (Exception error) when (error is HttpRequestException or TimeoutException)
            {
                throw new MException("DataSource.Error", error.Message, Failed(0, error is not HttpRequestException web ? "Timeout"
                    : web.HttpRequestError == HttpRequestError.NameResolutionError ? "HostNameNotResolved" : web.HttpRequestError == HttpRequestError.ConnectionError ? "CannotConnect" : "Unknown"));
            }
        });
        if (answer.Status is < 200 or >= 300)
            throw new MException("DataSource.Error", $"\"{url}\" gave no page ({answer.Status}): {answer.Reason}".TrimEnd(' ', ':'), Failed(answer.Status, "Unknown"));
        var kind = Kind(answer);
        var at = kind?.IndexOf("charset=", StringComparison.OrdinalIgnoreCase) ?? -1;
        return MText.Of(at >= 0 && Code(kind![(at + 8)..].Split(';')[0].Trim(' ', '"')) is { } code ? TextCode.Text(answer.Content, code) : TextCode.Text(answer.Content));

        MRecord Failed(int status, string code) => new(("Url", MText.Of(url)), ("HttpStatusCode", MNumber.Of(status)), ("ErrorCode", MText.Of(code)));
    }

    static Encoding? Code(string name)
    {
        if (name.Equals("utf-8", StringComparison.OrdinalIgnoreCase))
            return Encoding.UTF8;
        try
        {
            return CodePagesEncodingProvider.Instance.GetEncoding(name);
        }
        catch (ArgumentException)
        {
            return null;
        }
    }
}
