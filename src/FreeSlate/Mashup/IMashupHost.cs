namespace FreeSlate.Mashup;

/// <summary>
/// What formulas are given from outside: the time, the region, the time zone, and whatever they read. A host gives only
/// what it says it gives; everything else is refused, and the formula that asked for it has an error in its place. The
/// engine opens no file, no folder and no address by itself.
/// </summary>
/// <remarks>
/// <para>
/// What a host throws comes to the formula as Excel has it: that a file or folder is not there
/// (<see cref="FileNotFoundException"/>, <see cref="DirectoryNotFoundException"/>), that it may not be read
/// (<see cref="UnauthorizedAccessException"/>), that something went wrong on the way (<see cref="IOException"/>,
/// <see cref="HttpRequestException"/>, <see cref="TimeoutException"/>), or an <see cref="MException"/> as it is; the formula
/// may go on from there (<c>try … otherwise</c>). Any other exception ends the evaluation.
/// </para>
/// <para>
/// An answer may take its time. <see cref="MashupEngine.RunAsync"/>, and with it whatever of a workbook is refreshed or loaded
/// asynchronously, goes on once it is there and leaves the thread to the program meanwhile; an engine made by itself has its
/// thread wait. In one run the same is asked for once.
/// </para>
/// </remarks>
public interface IMashupHost
{
    /// <summary>The region whose way of writing numbers and dates formulas follow where they name none (<c>Culture.Current</c>): "en-US", "de-DE".</summary>
    string Region => "en-US";

    /// <summary>The moment it is, in the time of the place the formulas run for (<c>DateTimeZone.LocalNow</c>).</summary>
    DateTimeOffset Now => throw Refused("the clock");

    /// <summary>The time zone of that place, by which moments are told in local time (<c>DateTimeZone.ToLocal</c>).</summary>
    TimeZoneInfo TimeZone => throw Refused("the time zone");

    /// <summary>The workbook the formulas stand in, whose tables and names they can read (<c>Excel.CurrentWorkbook</c>); null for none.</summary>
    Workbook? CurrentWorkbook => null;

    /// <summary>The content of a file (<c>File.Contents</c>).</summary>
    /// <param name="path">
    /// The path the formula names, always a whole one: "C:\Data\Sales.csv", "\\server\share\Sales.csv", "/data/Sales.csv". It has
    /// one sort of separator and no steps back (".."), so that its beginning says where the file lies.
    /// </param>
    /// <param name="cancel">Ends the run the formula belongs to.</param>
    ValueTask<byte[]> ReadFile(string path, CancellationToken cancel) => throw Refused("the file " + path, MText.Of(path));

    /// <summary>The files and folders that lie in a folder, without what lies in these (<c>Folder.Contents</c>; <c>Folder.Files</c> asks for each folder it comes to).</summary>
    /// <param name="path">The path the formula names, as <see cref="ReadFile"/> gets it.</param>
    /// <param name="cancel">Ends the run the formula belongs to.</param>
    ValueTask<IReadOnlyList<MashupFile>> ReadFolder(string path, CancellationToken cancel) => throw Refused("the folder " + path, MText.Of(path));

    /// <summary>
    /// What the web answers to a request (<c>Web.Contents</c>, <c>Web.Headers</c>, <c>Web.BrowserContents</c>, <c>OData.Feed</c>).
    /// Whom to ask in whose name is the host's affair, and so are answers kept for a second time, redirections, and requests
    /// repeated because a server was busy.
    /// </summary>
    /// <example>
    /// A program's own <see cref="HttpClient"/>, for the addresses it allows:
    /// <code>
    /// class Host(HttpClient client) : IMashupHost
    /// {
    ///     public async ValueTask&lt;MashupResponse&gt; Send(MashupRequest request, CancellationToken cancel)
    ///     {
    ///         if (!request.Url.StartsWith("https://example.com/"))
    ///             throw IMashupHost.Refused(request.Url);
    ///         using var message = request.ToMessage();
    ///         using var answer = await client.SendAsync(message, cancel);
    ///         return await MashupResponse.Of(answer, cancel);
    ///     }
    /// }
    /// </code>
    /// </example>
    ValueTask<MashupResponse> Send(MashupRequest request, CancellationToken cancel) => throw Refused("the address " + request.Url, MText.Of(request.Url));

    /// <summary>
    /// What a source gives the engine has no way to of its own: databases, services, other programs (<c>Sql.Database</c>,
    /// <c>Odbc.Query</c>, <c>SharePoint.Files</c> and all others of Excel's connectors).
    /// </summary>
    /// <param name="function">The name of the function the formula calls: "Sql.Database".</param>
    /// <param name="arguments">What it gives it, as many as the function has; null for those left out. Their kinds are what the function asks for.</param>
    /// <param name="cancel">Ends the run the formula belongs to.</param>
    /// <returns>What the function gives, mostly a table: <see cref="MashupTables"/> makes one of plain values.</returns>
    ValueTask<MValue> Connect(string function, IReadOnlyList<MValue> arguments, CancellationToken cancel) => throw Refused(function);

    /// <summary>
    /// What a source answers to a query in its own language, put to something <see cref="Connect"/> gave
    /// (<c>Value.NativeQuery(Sql.Database("server", "sales"), "select …")</c>); null for a value that takes none.
    /// </summary>
    /// <param name="target">The value the query is put to, as the host gave it or as the formula found it in there.</param>
    /// <param name="query">The query.</param>
    /// <param name="parameters">The values for its parameters: a list, a record, or null for none.</param>
    /// <param name="options">What the formula says besides, a record or null.</param>
    /// <param name="cancel">Ends the run the formula belongs to.</param>
    ValueTask<MValue?> NativeQuery(MValue target, string query, MValue parameters, MValue options, CancellationToken cancel) => new((MValue?)null);

    /// <summary>The error of a formula that asks for what the host does not give.</summary>
    static MException Refused(string what, MValue? detail = null) => new("DataSource.Error", $"The formula asked for {what}, which it is not given here.", detail);
}

/// <summary>A file or folder as a host tells formulas of it.</summary>
/// <param name="Path">Its whole path: "C:\Data\Sales.csv".</param>
/// <param name="IsFolder">Whether it is a folder.</param>
public sealed record MashupFile(string Path, bool IsFolder = false)
{
    /// <summary>How many bytes a file has.</summary>
    public long Size { get; init; }

    /// <summary>When it was made, in local time; null where nobody knows.</summary>
    public DateTime? Created { get; init; }

    /// <summary>When its content was changed last.</summary>
    public DateTime? Modified { get; init; }

    /// <summary>When it was read last.</summary>
    public DateTime? Accessed { get; init; }

    /// <summary>What the file system says of it.</summary>
    public FileAttributes Attributes { get; init; } = IsFolder ? FileAttributes.Directory : FileAttributes.Normal;

    /// <summary>What a program's own file system knows of a file or folder.</summary>
    public static MashupFile Of(FileSystemInfo found)
    {
        ArgumentNullException.ThrowIfNull(found);
        return new(found.FullName, found is DirectoryInfo)
        {
            Size = found is FileInfo file ? file.Length : 0, Created = found.CreationTime, Modified = found.LastWriteTime, Accessed = found.LastAccessTime, Attributes = found.Attributes,
        };
    }
}

/// <summary>A request formulas want made of the web.</summary>
public sealed class MashupRequest
{
    /// <summary>The whole address, what the formula adds to it (<c>RelativePath</c>, <c>Query</c>) included.</summary>
    public required string Url { get; init; }

    /// <summary>The address as the formula names it first, without what it adds: Excel asks for permission by this one.</summary>
    public string? Source { get; init; }

    /// <summary>The method: "GET", and "POST" where the formula gives a content.</summary>
    public string Method { get; init; } = "GET";

    /// <summary>The headers the formula gives.</summary>
    public IReadOnlyList<KeyValuePair<string, string>> Headers { get; init; } = [];

    /// <summary>What the request sends; null for nothing.</summary>
    public byte[]? Content { get; init; }

    /// <summary>How long to wait for the answer; null where the formula does not say it (Excel waits 100 seconds).</summary>
    public TimeSpan? Timeout { get; init; }

    /// <summary>The name of the parameter of the address that takes a key, which the host knows and the formula does not (<c>ApiKeyName</c>).</summary>
    public string? ApiKeyName { get; init; }

    /// <summary>Whether an answer kept from an earlier request is not to be used (<c>IsRetry</c>).</summary>
    public bool IsRetry { get; init; }

    /// <summary>The names of headers that make no difference to whether an answer kept from an earlier request may be used (<c>ExcludedFromCacheKey</c>).</summary>
    public IReadOnlyList<string> NotInCacheKey { get; init; } = [];

    /// <summary>Whether the text of a page is wanted as a browser has it after the page's programs have run (<c>Web.BrowserContents</c>).</summary>
    public bool IsBrowsed { get; init; }

    /// <summary>What a page has to have before its text is taken, as a selector of CSS (<c>WaitFor</c>); null for nothing.</summary>
    public string? WaitForSelector { get; init; }

    /// <summary>The request for an <see cref="HttpClient"/>.</summary>
    public HttpRequestMessage ToMessage()
    {
        var message = new HttpRequestMessage(new HttpMethod(Method), Url);
        if (Content != null)
            message.Content = new ByteArrayContent(Content);
        foreach (var (name, value) in Headers)
        {
            // What tells of the content belongs to the content; Excel sends it without one too (measured).
            if (!message.Headers.TryAddWithoutValidation(name, value))
                (message.Content ??= new ByteArrayContent([])).Headers.TryAddWithoutValidation(name, value);
        }
        return message;
    }
}

/// <summary>What the web answers.</summary>
/// <param name="content">The body.</param>
/// <param name="status">The status: 200 for all is well.</param>
public sealed class MashupResponse(byte[] content, int status = 200)
{
    public byte[] Content { get; } = content ?? throw new ArgumentNullException(nameof(content));

    public int Status { get; } = status;

    /// <summary>What the server calls the status: "Not Found".</summary>
    public string? Reason { get; init; }

    /// <summary>The headers of the answer, "Content-Type" among them.</summary>
    public IReadOnlyList<KeyValuePair<string, string>> Headers { get; init; } = [];

    /// <summary>Where the answer came from, if not from where it was asked for.</summary>
    public string? Url { get; init; }

    /// <summary>The answer an <see cref="HttpClient"/> got.</summary>
    public static async ValueTask<MashupResponse> Of(HttpResponseMessage answer, CancellationToken cancel = default)
    {
        ArgumentNullException.ThrowIfNull(answer);
        return new(await answer.Content.ReadAsByteArrayAsync(cancel).ConfigureAwait(false), (int)answer.StatusCode)
        {
            Reason = answer.ReasonPhrase, Url = answer.RequestMessage?.RequestUri?.AbsoluteUri,
            Headers = [.. answer.Headers.Concat(answer.Content.Headers).Select(h => KeyValuePair.Create(h.Key, string.Join(", ", h.Value)))],
        };
    }
}
