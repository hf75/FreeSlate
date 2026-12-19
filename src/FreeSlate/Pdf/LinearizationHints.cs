using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>All offsets are physical byte offsets. Shared identifiers index SharedGroups from zero.</summary>
public sealed record PdfHintGroup(int FirstObject, int ObjectCount, int Offset, int Length,
    IReadOnlyList<int> SharedIds, string? Signature = null);
public sealed record PdfPageHint(int Page, PdfHintGroup Group, int ContentOffset, int ContentLength,
    IReadOnlyList<int> Numerators);
public sealed record PdfThumbnailHint(int Page, PdfHintGroup Group);
public sealed record PdfEmbeddedFileHint(int StreamObject, PdfHintGroup? Group, IReadOnlyList<int> SharedIds);
public sealed record PdfLinearizationHints(IReadOnlyList<PdfPageHint> Pages, int Denominator,
    IReadOnlyList<PdfHintGroup> SharedGroups, int FirstPageGroupCount,
    IReadOnlyDictionary<string, PdfHintGroup> DocumentGroups, IReadOnlyList<PdfThumbnailHint> Thumbnails,
    IReadOnlyList<PdfEmbeddedFileHint> EmbeddedFiles);

// F.4. Fields are stored column by column, most significant bit first.
// Common producers align every column. Also accept consecutive packed fields.
sealed class LinearizationHints(PdfFile file, PdfLinearization header)
{
    sealed class Fields(byte[] data, int start, int end, bool aligned)
    {
        long bit = 8L * start;
        public int Read(int width = 32)
        {
            if ((uint)width > 32 || bit + width > 8L * end) throw new InvalidDataException("Short linearization hint table.");
            uint result = 0;
            for (int i = 0; i < width; i++, bit++)
                result = result << 1 | (uint)(data[bit >> 3] >> (7 - (int)(bit & 7)) & 1);
            return result <= int.MaxValue ? (int)result : throw new InvalidDataException("Hint value exceeds address space.");
        }
        public int Width() => Read(16) is <= 32 and var n ? n : throw new InvalidDataException("Invalid hint field width.");
        public void Align()
        {
            if (aligned) bit = (bit + 7) & ~7L;
        }
        public int[] Column(int count, int width, int minimum = 0)
        {
            var values = new int[count];
            for (int i = 0; i < count; i++) values[i] = checked(minimum + Read(width));
            Align();
            return values;
        }
        public string Signature()
        {
            Span<byte> digest = stackalloc byte[16];
            for (int i = 0; i < digest.Length; i++) digest[i] = (byte)Read(8);
            return Convert.ToHexString(digest);
        }
    }

    const string Keys = "STOAEVICLRB";
    readonly Dictionary<char, int> offsets = [];
    byte[] data = [];
    int remaining;
    int Count(int n)
    {
        if (n < 0 || n > remaining) throw new NotSupportedException("Linearization hint count limit.");
        remaining -= n;
        return n;
    }

    public PdfLinearizationHints Read()
    {
        var (dict, bytes) = file.ReadHint(header.HintStreams[0]);
        data = bytes;
        if (header.HintStreams.Count == 2)
        {
            var (overflow, extra) = file.ReadHint(header.HintStreams[1]);
            if (Keys.Any(k => overflow.ContainsKey(k.ToString())))
                throw new InvalidDataException("Table positions belong in the primary hint stream.");
            if (extra.Length > PdfFile.Limit - bytes.Length) throw new NotSupportedException("Combined hint stream limit.");
            data = [.. bytes, .. extra];
        }
        foreach (char key in Keys)
        {
            if (dict.Get(key.ToString()) is not { } raw) continue;
            if (raw is not double n || !file.IntegerValue(raw, 1) || n >= data.Length || offsets.ContainsValue((int)n))
                throw new InvalidDataException("Invalid hint table offset.");
            offsets.Add(key, (int)n);
        }
        if (!offsets.ContainsKey('S')) throw new InvalidDataException("Missing shared object hint table.");
        try { return Parse(aligned: true); }
        catch (Exception ex) when (ex is InvalidDataException or OverflowException or NotSupportedException)
        {
            try { return Parse(aligned: false); }
            catch (Exception retry) when (retry is InvalidDataException or OverflowException or NotSupportedException)
            {
                throw new InvalidDataException(ex.Message, ex);
            }
        }
    }

    PdfLinearizationHints Parse(bool aligned)
    {
        remaining = 1_000_000;
        Fields Table(char key)
        {
            int at = key == 'P' ? 0 : offsets[key];
            return new(data, at, offsets.Values.Where(v => v > at).DefaultIfEmpty(data.Length).Min(), aligned);
        }
        int Physical(int logical)
        {
            var hint = header.HintStreams[0];
            return logical >= hint.Offset ? checked(logical + hint.Length) : logical;
        }
        PdfHintGroup Group(int id, int count, int logical, int length, int[]? shared = null, string? signature = null)
        {
            int at = Physical(logical);
            file.CheckHintGroup(id, count, at, length);
            return new(id, count, at, length, shared ?? [], signature);
        }
        int Page(int i) => i == 0 ? header.FirstPage : i < header.FirstPage ? i : i + 1;
        int[][] References(Fields table, int[] sizes, int width)
        {
            var ids = new int[sizes.Length][];
            for (int i = 0; i < sizes.Length; i++)
            {
                ids[i] = new int[Count(sizes[i])];
                for (int j = 0; j < sizes[i]; j++) ids[i][j] = table.Read(width);
            }
            table.Align();
            return ids;
        }

        // Page offset table. Object numbering restarts at one on the first
        // remaining page. Page numbers returned by this API are one-based.
        var p = Table('P');
        int n = Count(header.PageCount), least = p.Read(), position = p.Read(), wc = p.Width();
        int minSize = p.Read(), wl = p.Width(), minOffset = p.Read(), wo = p.Width();
        int minContent = p.Read(), wContent = p.Width(), ws = p.Width(), wi = p.Width(), wf = p.Width(), denominator = p.Read(16);
        int[] counts = p.Column(n, wc, least), sizes = p.Column(n, wl, minSize), shares = p.Column(n, ws);
        int[][] refs = References(p, shares, wi), fractions = References(p, shares, wf);
        int[] starts = p.Column(n, wo, minOffset), contents = p.Column(n, wContent, minContent);
        var pages = new PdfPageHint[n];
        int number = header.FirstPageObject, first = position;
        for (int i = 0; i < n; i++)
        {
            var group = Group(number, counts[i], position, sizes[i], refs[i]);
            if (starts[i] > sizes[i] || contents[i] > sizes[i] - starts[i] ||
                i == 0 && group.Offset + group.Length > header.FirstPageEnd)
                throw new InvalidDataException("Page or contents outside the hinted range.");
            pages[Page(i) - 1] = new(Page(i), group, starts[i], contents[i], fractions[i]);
            position = checked(position + sizes[i]);
            number = i == 0 ? 1 : checked(number + counts[i]);
        }

        var s = Table('S');
        int sharedNumber = s.Read(), sharedPosition = s.Read(), firstCount = s.Read(), total = Count(s.Read());
        int objectBits = s.Width(), minimum = s.Read(), lengthBits = s.Width();
        if (firstCount < 1 || firstCount > total) throw new InvalidDataException("Invalid first-page shared group count.");
        int[] lengths = s.Column(total, lengthBits, minimum), flags = s.Column(total, 1);
        var digests = new string?[total];
        for (int i = 0; i < total; i++) if (flags[i] != 0) digests[i] = s.Signature();
        s.Align();
        int[] objects = s.Column(total, objectBits, 1);
        var shared = new PdfHintGroup[total];
        position = first;
        number = header.FirstPageObject;
        for (int i = 0; i < total; i++)
        {
            if (i == firstCount) (position, number) = (sharedPosition, sharedNumber);
            shared[i] = Group(number, objects[i], position, lengths[i], signature: digests[i]);
            position = checked(position + lengths[i]);
            number = checked(number + objects[i]);
            if (i < firstCount && (position > first + (long)sizes[0] || number > header.FirstPageObject + (long)counts[0]))
                throw new InvalidDataException("First-page shared groups exceed their page.");
        }
        void Check(int[] ids)
        {
            if (ids.Any(id => id >= total)) throw new InvalidDataException("Unknown shared group identifier.");
        }
        foreach (var ids in refs) Check(ids);

        var groups = new Dictionary<string, PdfHintGroup>();
        foreach (char key in "OAEILVCR")
        {
            if (!offsets.ContainsKey(key)) continue;
            var t = Table(key);
            int obj = t.Read(), at = t.Read(), count = t.Read(), size = t.Read();
            int[] ids = key is 'V' or 'C' or 'R' ? t.Column(Count(t.Read()), t.Width()) : [];
            Check(ids);
            groups.Add(key.ToString(), Group(obj, count, at, size, ids));
        }

        var thumbs = new List<PdfThumbnailHint>();
        if (offsets.ContainsKey('T'))
        {
            var t = Table('T');
            int obj = t.Read(), at = t.Read(), entries = Count(t.Read()), skip = t.Width();
            if (entries is 0 || entries > n) throw new InvalidDataException("Invalid thumbnail count.");
            int minBytes = t.Read(), byteBits = t.Width(), minObjects = t.Read(), countBits = t.Width();
            int sharedObj = t.Read(), sharedAt = t.Read(), sharedCount = t.Read(), sharedSize = t.Read();
            if (sharedCount != 0) groups.Add("T", Group(sharedObj, sharedCount, sharedAt, sharedSize));
            int[] gaps = t.Column(entries, skip), nums = t.Column(entries, countBits, minObjects);
            int[] bytes = t.Column(entries, byteBits, minBytes);
            int page = -1;
            for (int i = 0; i < entries; i++)
            {
                page = checked(page + gaps[i] + 1);
                if (page >= n) throw new InvalidDataException("Thumbnail outside page list.");
                // F.4.3 / F.4.4. Unlike the offset table, the thumbnail
                // table always starts at logical page zero, even with P.
                thumbs.Add(new(page+1, Group(obj, nums[i], at, bytes[i])));
                obj = checked(obj + nums[i]);
                at = checked(at + bytes[i]);
            }
        }

        var files = new List<PdfEmbeddedFileHint>();
        if (offsets.ContainsKey('B'))
        {
            var t = Table('B');
            int obj = t.Read(), at = t.Read(), entries = Count(t.Read());
            int objectWidth = t.Width(), countWidth = t.Width(), sizeWidth = t.Width(), shareWidth = t.Width();
            int[] streams = t.Column(entries, objectWidth), nums = t.Column(entries, countWidth);
            int[] bytes = t.Column(entries, sizeWidth), references = t.Column(entries, shareWidth);
            int[][] identifiers = References(t, references, wi);
            for (int i = 0; i < entries; i++)
            {
                Check(identifiers[i]);
                // A stream group is either local or entirely shared. In
                // particular, a local group cannot also list shared IDs.
                if (streams[i] == 0 || (references[i] == 0 ?
                    nums[i] == 0 || bytes[i] == 0 : nums[i] != 0 || bytes[i] != 0))
                    throw new InvalidDataException("Invalid embedded file hint group.");
                var group = nums[i] == 0 ? null : Group(obj, nums[i], at, bytes[i], identifiers[i]);
                files.Add(new(streams[i], group, identifiers[i]));
                obj = checked(obj + nums[i]);
                at = checked(at + bytes[i]);
            }
        }
        return new(pages, denominator, shared, firstCount, groups, thumbs, files);
    }
}
