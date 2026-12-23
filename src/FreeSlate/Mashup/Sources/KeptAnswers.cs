using System.Security.Cryptography;
using System.Text;

namespace FreeSlate.Mashup;

/// <summary>Answers of the web that a run keeps, so that a formula that reads an address again does not ask for it again. An error is asked for again.</summary>
sealed class KeptAnswers
{
    /// <summary>What is kept at most; the oldest go first.</summary>
    const long Most = 256L << 20;

    readonly Dictionary<string, MashupResponse> answers = new(StringComparer.Ordinal);
    readonly Queue<string> order = [];
    long held;

    public MashupResponse? Of(MashupRequest request) => answers.GetValueOrDefault(Key(request));

    public void Keep(MashupRequest request, MashupResponse answer)
    {
        if (answer.Status is < 200 or >= 300 || answer.Content.Length > Most)
            return;
        var key = Key(request);
        if (answers.Remove(key, out var before))
            held -= before.Content.Length;
        else
            order.Enqueue(key);
        answers.Add(key, answer);
        held += answer.Content.Length;
        while (held > Most && order.TryDequeue(out var oldest))
        {
            if (oldest == key)
                order.Enqueue(oldest);
            else if (answers.Remove(oldest, out var gone))
                held -= gone.Content.Length;
        }
    }

    /// <summary>What makes two requests the same: all but the headers the formula says make no difference.</summary>
    static string Key(MashupRequest request)
    {
        var key = new StringBuilder(request.Method).Append(' ').Append(request.Url);
        foreach (var (name, value) in request.Headers)
        {
            if (!request.NotInCacheKey.Contains(name, StringComparer.OrdinalIgnoreCase))
                key.Append('\n').Append(name).Append(':').Append(value);
        }
        if (request.Content != null)
            key.Append("\n\n").Append(Convert.ToHexString(SHA256.HashData(request.Content)));
        return key.ToString();
    }
}
