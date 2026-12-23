using System.Buffers.Binary;
using System.Collections.Concurrent;
using System.Diagnostics;
using System.IO.Compression;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Xlsb;
using XlsxCheck.Checks;

namespace XlsxCheck.Binary;

/// <summary>
/// The check that damaged .xlsb files do no harm: binary parts with bytes, numbers and lengths changed, records left out,
/// doubled and cut short are opened, read and written again. Each has to give a workbook or to be refused as damaged; any
/// other exception, and a file that takes long, is an error. The damage comes from the number of the file, so that the
/// same file is damaged the same way again.
/// </summary>
static class DamageCheck
{
    /// <summary>Damages the files so many times each; the files are given with their names.</summary>
    public static int Run(IEnumerable<(string Name, string File)> files, int times, int from, int show)
    {
        var (count, opened, refused) = (0, 0, 0);
        var wrong = new ConcurrentDictionary<string, (int Count, string First)>(StringComparer.Ordinal);
        var time = Stopwatch.StartNew();
        Parallel.ForEach(files.Where(f => File.Exists(f.File)), new ParallelOptions { MaxDegreeOfParallelism = Math.Max(1, Environment.ProcessorCount / 4) }, file =>
        {
            var bytes = File.ReadAllBytes(file.File);
            // A file with a password is no package.
            if (bytes is not [(byte)'P', (byte)'K', ..])
                return;
            var parts = Parts(bytes);
            for (var k = from; k < from + times; k++)
            {
                var damaged = Damaged(parts, k, out var what);
                if (damaged == null)
                    return;
                var clock = Stopwatch.StartNew();
                Interlocked.Increment(ref count);
                try
                {
                    using var book = Workbook.Open(damaged);
                    foreach (var sheet in book.Sheets)
                        sheet.Load();
                    book.ToArray();
                    if (k % 4 == 0)
                        book.ToArray(WorkbookFormat.Binary);
                    Interlocked.Increment(ref opened);
                }
                catch (Exception e) when (e is InvalidDataException or FormatException)
                {
                    Interlocked.Increment(ref refused);
                }
                catch (Exception e)
                {
                    var place = e.StackTrace?.Split('\n').FirstOrDefault(l => l.Contains("FreeSlate", StringComparison.Ordinal))?.Trim();
                    wrong.AddOrUpdate($"{e.GetType().Name}: {e.Message} {place}", (1, $"{file.Name} #{k} {what}\n{(show > 2 ? e.StackTrace : "")}"), (_, had) => (had.Count + 1, had.First));
                }
                if (clock.Elapsed.TotalSeconds > 20)
                    wrong.TryAdd($"took {clock.Elapsed.TotalSeconds:0} s: {file.Name} #{k} {what}", (1, ""));
            }
        });
        foreach (var (what, (often, first)) in wrong.OrderByDescending(w => w.Value.Count))
            Console.WriteLine($"  {often,5} {what}\n        {first}");
        Console.WriteLine($"xlsbwrite damage: {count} damaged files, {opened} opened, {refused} refused, {wrong.Sum(w => w.Value.Count)} otherwise; {time.Elapsed.TotalSeconds:0} s");
        return wrong.IsEmpty ? 0 : 1;
    }

    static List<(string Name, byte[] Data)> Parts(byte[] file)
    {
        using var zip = new ZipArchive(new MemoryStream(file, false), ZipArchiveMode.Read);
        var parts = new List<(string, byte[])>();
        foreach (var entry in zip.Entries)
        {
            using var stream = entry.Open();
            using var data = new MemoryStream();
            stream.CopyTo(data);
            parts.Add((entry.FullName, data.ToArray()));
        }
        return parts;
    }

    /// <summary>The file with one of its binary parts damaged; null where it has none.</summary>
    public static byte[]? Damaged(byte[] file, int seed) => Damaged(Parts(file), seed, out _);

    static byte[]? Damaged(List<(string Name, byte[] Data)> parts, int seed, out string what)
    {
        what = "";
        var binary = parts.Where(p => p.Name.EndsWith(".bin", StringComparison.OrdinalIgnoreCase) && !p.Name.Contains("printerSettings", StringComparison.Ordinal) && !p.Name.Contains("binaryIndex", StringComparison.Ordinal) && p.Data.Length > 8).ToList();
        if (binary.Count == 0)
            return null;
        // System.Random with a seed gives the same numbers on every machine.
        var random = new Random(seed * 7919 + 13);
        var (name, data) = binary[random.Next(binary.Count)];
        var records = new List<(int Start, int Data, int Length)>();
        var reader = new RecordReader(data);
        try
        {
            while (reader.Read())
                records.Add((reader.Offset, reader.Start, reader.Length));
        }
        catch (InvalidDataException)
        {
        }
        var made = new MemoryStream();
        var hurt = Enumerable.Range(0, 1 + random.Next(3)).Select(_ => random.Next(records.Count)).ToHashSet();
        var kind = random.Next(8);
        for (var i = 0; i < records.Count; i++)
        {
            var (start, at, length) = records[i];
            var whole = data.AsSpan(start, at + length - start).ToArray();
            if (!hurt.Contains(i))
            {
                made.Write(whole);
                continue;
            }
            what += $"{name} record {i} (type {data[start]:x2}{data[start + 1]:x2}, {length} bytes) kind {kind}; ";
            var header = at - start;
            switch (kind)
            {
                case 0 when length > 0:
                    // A few bytes otherwise.
                    for (var k = 0; k < 3; k++)
                        whole[header + random.Next(length)] = (byte)random.Next(256);
                    made.Write(whole);
                    break;
                case 1 when length >= 4:
                    // A number that is far too large, negative or just beyond.
                    BinaryPrimitives.WriteUInt32LittleEndian(whole.AsSpan(header + random.Next(length - 3)), (random.Next(6)) switch { 0 => uint.MaxValue, 1 => 0x7FFFFFFF, 2 => 0x80000000, 3 => 0x00FFFFFF, 4 => 0x4000, _ => 0x100000 });
                    made.Write(whole);
                    break;
                case 2:
                    // Left out.
                    break;
                case 3:
                    // Doubled.
                    made.Write(whole);
                    made.Write(whole);
                    break;
                case 4 when length > 1:
                    // Cut short, with the length that fits.
                    Record(made, data.AsSpan(start, 2), data.AsSpan(at, random.Next(length)));
                    break;
                case 5:
                    // Longer than it is.
                    Record(made, data.AsSpan(start, 2), [.. data.AsSpan(at, length), .. new byte[random.Next(1, 40)]]);
                    break;
                case 6:
                    // Another record's data.
                    var other = records[random.Next(records.Count)];
                    Record(made, data.AsSpan(start, 2), data.AsSpan(other.Data, other.Length));
                    break;
                case 7:
                    // Another type.
                    Record(made, data.AsSpan(records[random.Next(records.Count)].Start, 2), data.AsSpan(at, length));
                    break;
                default:
                    made.Write(whole);
                    break;
            }
        }
        if (random.Next(20) == 0)
            made.SetLength(random.Next((int)made.Length));
        var file = new MemoryStream();
        using (var zip = new ZipArchive(file, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var part in parts)
            {
                using var entry = zip.CreateEntry(part.Name, CompressionLevel.NoCompression).Open();
                entry.Write(part.Name == name ? made.ToArray() : part.Data);
            }
        }
        return file.ToArray();
    }

    static void Record(MemoryStream made, ReadOnlySpan<byte> type, ReadOnlySpan<byte> data)
    {
        made.WriteByte(type[0]);
        if ((type[0] & 0x80) != 0)
            made.WriteByte(type[1]);
        var length = data.Length;
        do
        {
            made.WriteByte((byte)(length & 0x7F | (length > 0x7F ? 0x80 : 0)));
            length >>= 7;
        }
        while (length > 0);
        made.Write(data);
    }
}
