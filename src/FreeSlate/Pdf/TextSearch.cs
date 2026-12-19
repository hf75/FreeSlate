using System.Text;

namespace FreeSlate;

/// <summary>Start and length are UTF-16 offsets into Text(Page) or LogicalText(Page), as selected.</summary>
public sealed record PdfTextHit(int Page, int Start, int Length, string Preview);

public sealed partial class PdfDocument
{
    /// <summary>Non-overlapping literal matches, one page at a time. Consecutive whitespace
    /// matches one space. No OCR. Keep the document open while enumerating.</summary>
    public IEnumerable<PdfTextHit> FindText(string query, bool matchCase = false, bool logicalOrder = false,
        CancellationToken cancellationToken = default)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(query);
        var term = Collapse(query.Trim());
        var comparison = matchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
        for (int page = 1; page <= PageCount; page++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            string original = logicalOrder ? ReadingOrder(page, false) : DisplayPage(page).Text;
            string flat = Collapse(original);
            int raw = 0, pos = 0;
            // Map hits back to the untouched extracted string in one forward pass.
            int Offset(int destination)
            {
                if (ReferenceEquals(original, flat)) return destination;
                while (pos < destination)
                {
                    if (char.IsWhiteSpace(original[raw++]))
                        while (raw < original.Length && char.IsWhiteSpace(original[raw])) raw++;
                    pos++;
                }
                return raw;
            }
            int next = 0;
            while (flat.IndexOf(term, next, comparison) is int start && start >= 0)
            {
                cancellationToken.ThrowIfCancellationRequested();
                next = start + term.Length;
                int from = Offset(start), to = Offset(next);
                int left = Math.Max(0, start - 42), right = Math.Min(flat.Length, start + Math.Min(term.Length, 100) + 52);
                if (left > 0 && char.IsLowSurrogate(flat[left])) left--;
                if (right < flat.Length && char.IsLowSurrogate(flat[right])) right++;
                yield return new(page, from, to - from, !AccessRights.CanCopy ? string.Empty : (left > 0 ? "…" : "") +
                    flat[left..right].Trim() + (right < flat.Length ? "…" : ""));
            }
        }

        static string Collapse(string value)
        {
            StringBuilder? result = null;
            bool space = false;
            for (int i = 0; i < value.Length; i++)
            {
                char c = value[i];
                bool white = char.IsWhiteSpace(c);
                if (white && (space || c != ' ')) result ??= new StringBuilder(value.Length).Append(value, 0, i);
                if (!white || !space) result?.Append(white ? ' ' : c);
                space = white;
            }
            return result?.ToString() ?? value;
        }
    }
}
