using System.Globalization;
using System.Net;
using System.Net.Sockets;
using System.Text;

namespace XlsxCheck.Mashup;

/// <summary>
/// A small site that questions read, whose address is written %WEB% in them. The engine asks it through its host; for Excel it
/// listens on this machine's own address, where nobody else reaches it, as long as Excel is asked.
/// </summary>
/// <remarks>
/// /answer gives what its query says: status, reason, type (none without it), text, file (of questions/m/files), header
/// ("Name:value", more than once if need be). /echo/a,b/… tells what it was asked: the line of the request, the headers named,
/// the content. /odata is a service (<see cref="MashupOData"/>).
/// </remarks>
sealed class MashupWeb : IDisposable
{
    const string Sign = "%WEB%";
    const int Port = 47811;
    const string Address = "http://localhost:47811";

    public sealed record Request(string Method, string Target, IReadOnlyList<(string Name, string Value)> Headers, byte[] Content)
    {
        public string? Header(string name) => Headers.FirstOrDefault(h => h.Name.Equals(name, StringComparison.OrdinalIgnoreCase)).Value;

        public string Path => Uri.UnescapeDataString(Target.Split('?')[0]);

        public List<(string Name, string Value)> Query { get; } = [.. Target.Contains('?') ? Target[(Target.IndexOf('?') + 1)..].Split('&', StringSplitOptions.RemoveEmptyEntries).Select(p => p.Split('=', 2)).Select(p => (Read(p[0]), p.Length > 1 ? Read(p[1]) : "")) : []];

        public string? Option(string name) => Query.FirstOrDefault(q => q.Name == name).Value;

        static string Read(string text) => Uri.UnescapeDataString(text.Replace('+', ' '));
    }

    public sealed record Response(int Status, byte[] Content, params (string Name, string Value)[] Headers)
    {
        public string? Reason { get; init; }

        public static Response Of(string text, string type = "text/plain; charset=utf-8", int status = 200) => new(status, Encoding.UTF8.GetBytes(text), ("Content-Type", type));
    }

    /// <summary>A question with the address of the site.</summary>
    public static string With(string text) => text.Replace(Sign, Address, StringComparison.Ordinal);

    /// <summary>An answer without it.</summary>
    public static string Without(string text) => text.Replace(Address, Sign, StringComparison.OrdinalIgnoreCase);

    public static bool IsAsked(string text) => text.Contains(Sign, StringComparison.Ordinal);

    public static bool Has(Uri address) => address.GetLeftPart(UriPartial.Authority).Equals(Address, StringComparison.OrdinalIgnoreCase);

    public static Response Answer(Request request)
    {
        var path = request.Path;
        if (path.StartsWith("/odata", StringComparison.Ordinal))
            return MashupOData.Answer(request);
        if (path.StartsWith("/echo/", StringComparison.Ordinal))
        {
            var names = path.Split('/')[2].Split(',');
            return Response.Of($"{request.Method} {request.Target}\n{string.Concat(names.Where(n => n != "-").Select(n => $"{n}: {request.Header(n) ?? "(none)"}\n"))}\n{Encoding.UTF8.GetString(request.Content)}");
        }
        if (path.StartsWith("/answer", StringComparison.Ordinal))
        {
            var content = request.Option("file") is { } file ? File.ReadAllBytes(System.IO.Path.Combine(MashupFiles.Folder, System.IO.Path.GetFileName(file))) : Encoding.UTF8.GetBytes(request.Option("text") ?? "");
            if (request.Option("latin") is { } latin)
                content = Encoding.Latin1.GetBytes(latin);
            var headers = request.Query.Where(q => q.Name == "header").Select(q => q.Value.Split(':', 2)).Select(h => (h[0], h[1])).ToList();
            if (request.Option("type") is { } type)
                headers.Insert(0, ("Content-Type", type));
            return new Response(int.Parse(request.Option("status") ?? "200", CultureInfo.InvariantCulture), content, [.. headers]) { Reason = request.Option("reason") };
        }
        return Response.Of("There is nothing at " + path, status: 404);
    }

    readonly TcpListener listener = new(IPAddress.Loopback, Port);
    readonly CancellationTokenSource stop = new();
    readonly string? log = Environment.GetEnvironmentVariable("M_LOG");

    public MashupWeb()
    {
        listener.Start();
        _ = Listen();
    }

    async Task Listen()
    {
        try
        {
            while (true)
            {
                var client = await listener.AcceptTcpClientAsync(stop.Token);
                _ = Serve(client);
            }
        }
        catch (Exception e) when (e is OperationCanceledException or SocketException or ObjectDisposedException)
        {
        }
    }

    async Task Serve(TcpClient client)
    {
        try
        {
            using (client)
            {
                using var limit = CancellationTokenSource.CreateLinkedTokenSource(stop.Token);
                limit.CancelAfter(TimeSpan.FromSeconds(30));
                var stream = client.GetStream();
                if (await Read(stream, limit.Token) is not { } request)
                    return;
                var response = Answer(request);
                if (log != null)
                {
                    lock (listener)
                        File.AppendAllText(log, $"{request.Method} {request.Target}\n{string.Concat(request.Headers.Select(h => $"    {h.Name}: {h.Value}\n"))}{(request.Content.Length > 0 ? "    | " + Encoding.UTF8.GetString(request.Content) + "\n" : "")}  -> {response.Status}, {response.Content.Length} bytes\n");
                }
                var hasContent = request.Method != "HEAD" && response.Status is not (204 or 304);
                var head = $"HTTP/1.1 {response.Status} {response.Reason ?? ((HttpStatusCode)response.Status).ToString()}\r\n{string.Concat(response.Headers.Select(h => $"{h.Name}: {h.Value}\r\n"))}{(hasContent ? $"Content-Length: {response.Content.Length}\r\n" : "")}Connection: close\r\n\r\n";
                await stream.WriteAsync(Encoding.Latin1.GetBytes(head), limit.Token);
                if (hasContent)
                    await stream.WriteAsync(response.Content, limit.Token);
                await stream.FlushAsync(limit.Token);
            }
        }
        catch (Exception e) when (e is IOException or OperationCanceledException or SocketException or ObjectDisposedException)
        {
        }
    }

    static async Task<Request?> Read(NetworkStream stream, CancellationToken cancel)
    {
        const int Most = 1 << 20;
        var held = new List<byte>();
        var buffer = new byte[8192];
        var head = -1;
        while (head < 0)
        {
            if (!await More() || held.Count > Most)
                return null;
            head = Ends(held);
        }
        var lines = Encoding.Latin1.GetString([.. held.Take(head)]).Split("\r\n");
        var first = lines[0].Split(' ');
        var headers = lines.Skip(1).Select(l => l.Split(':', 2)).Where(h => h.Length == 2).Select(h => (Name: h[0].Trim(), Value: h[1].Trim())).ToList();
        held.RemoveRange(0, head + 4);
        string? Header(string name) => headers.FirstOrDefault(h => h.Name.Equals(name, StringComparison.OrdinalIgnoreCase)).Value;
        if (Header("Expect") != null)
            await stream.WriteAsync("HTTP/1.1 100 Continue\r\n\r\n"u8.ToArray(), cancel);
        if (Header("Transfer-Encoding") != null)
        {
            var content = new List<byte>();
            while (true)
            {
                int end;
                while ((end = held.IndexOf((byte)'\n')) < 0)
                {
                    if (!await More())
                        return null;
                }
                var size = int.Parse(Encoding.Latin1.GetString([.. held.Take(end)]).Split(';')[0].Trim(), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
                held.RemoveRange(0, end + 1);
                while (held.Count < size + 2)
                {
                    if (!await More() || held.Count > Most)
                        return null;
                }
                content.AddRange(held.Take(size));
                held.RemoveRange(0, size + 2);
                if (size == 0)
                    break;
            }
            held = content;
        }
        else
        {
            var length = int.Parse(Header("Content-Length") ?? "0", CultureInfo.InvariantCulture);
            while (held.Count < length)
            {
                if (!await More() || held.Count > Most)
                    return null;
            }
        }
        return new Request(first[0], first[1], headers, [.. held]);

        async Task<bool> More()
        {
            var got = await stream.ReadAsync(buffer, cancel);
            held.AddRange(buffer.AsSpan(0, got));
            return got > 0;
        }

        static int Ends(List<byte> held)
        {
            for (var i = 0; i + 3 < held.Count; i++)
            {
                if (held[i] == '\r' && held[i + 1] == '\n' && held[i + 2] == '\r' && held[i + 3] == '\n')
                    return i;
            }
            return -1;
        }
    }

    public void Dispose()
    {
        stop.Cancel();
        listener.Stop();
    }
}
