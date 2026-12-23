using System.Diagnostics;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Xls;

namespace XlsxCheck.Xls;

/// <summary>
/// Old files with damage: every file of a folder is cut short, and some of its bytes are changed, again and again, always in the
/// same way for the same file. Each has to open or to be refused with an exception that says it is damaged, within a few seconds.
/// The changes go into the stream of records, as most of those in the file around it only make it no compound file at all, and in
/// files of Excel 97 and later into the streams beside it, which hold the data of pivot tables, XML and properties.
/// </summary>
static class OlderDamage
{
    const int Slow = 5000;

    /// <summary>Changes a byte or two in some of the streams beside the records.</summary>
    static void Beside(CompoundStorage storage, Random random)
    {
        foreach (var (name, data) in storage.Streams)
        {
            for (var i = random.Next(3); i > 0 && data.Length > 0 && name != "Workbook"; i--)
                data[random.Next(data.Length)] = (byte)random.Next(256);
        }
        foreach (var inner in storage.Storages)
            Beside(inner, random);
    }

    public static int Run(string folder, int rounds)
    {
        var files = Directory.GetFiles(folder, "*.xls", SearchOption.AllDirectories).Where(f => new FileInfo(f).Length < 400_000).Order(StringComparer.Ordinal).ToList();
        var (opened, refused, wrong) = (0, 0, 0);
        var said = new HashSet<string>();
        Parallel.ForEach(files, new ParallelOptions { MaxDegreeOfParallelism = 4 }, file =>
        {
            byte[] stream, bytes;
            try
            {
                bytes = File.ReadAllBytes(file);
                stream = XlsCrypto.Decrypt(XlsFile.IsRecords(bytes) ? bytes : XlsFile.Stream(bytes, out _), null);
            }
            catch (Exception)
            {
                return;
            }
            // The numbers of a file come from its size, so that a run can be repeated.
            var random = new Random(stream.Length);
            for (var round = 0; round < rounds; round++)
            {
                var damaged = (byte[])stream.Clone();
                if (round % 4 == 3)
                    Array.Resize(ref damaged, random.Next(stream.Length));
                else
                {
                    for (var i = 0; i < 1 + round % 4 * 8; i++)
                        damaged[random.Next(damaged.Length)] = (byte)(random.Next(4) switch { 0 => 0, 1 => 0xFF, 2 => 0x7F, _ => random.Next(256) });
                }
                var clock = Stopwatch.StartNew();
                string? what = null;
                try
                {
                    var book = XlsReader.Read(damaged, "Sheet1");
                    if (book.Version >= 0x0600)
                    {
                        (book.Records, book.File) = (damaged, CompoundStorage.Read(bytes));
                        Beside(book.File, random);
                    }
                    XlsxParts.Write(book);
                    Interlocked.Increment(ref opened);
                }
                catch (Exception e) when (e is InvalidDataException or FormatException or NotSupportedException or PasswordException)
                {
                    Interlocked.Increment(ref refused);
                }
                catch (Exception e)
                {
                    what = e.GetType().Name + " " + string.Join(" < ", (e.StackTrace ?? "").Split('\n').Take(3).Select(l => l.Trim().Split(" in ")[0].Split('(')[0].Split('.')[^1]));
                }
                if (what == null && clock.ElapsedMilliseconds > Slow)
                    what = "slow";
                if (what == null)
                    continue;
                lock (said)
                {
                    wrong++;
                    if (said.Add(what))
                        Console.WriteLine($"  {Path.GetFileName(file)} round {round}: {what}{(what == "slow" ? " " + clock.ElapsedMilliseconds + " ms" : "")}");
                }
            }
        });
        Console.WriteLine($"damage: {files.Count} files, {rounds} rounds each: {opened} opened, {refused} refused as damaged, {wrong} wrong");
        return wrong == 0 ? 0 : 1;
    }
}
