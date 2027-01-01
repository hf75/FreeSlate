namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// How far lines of a sheet are from each other whose sizes do not change any more: the sums of whole blocks are kept, for a page far down asks
/// for all the rows over it once more for every object of the sheet.
/// </summary>
sealed class LineSums(Func<int, int> size)
{
    const int Block = 1024;

    /// <summary>Where each block begins; all up to the last one asked for.</summary>
    readonly List<int> blocks = [0];

    /// <summary>The pixels of the lines from one to before another; none where that stands before it.</summary>
    public int Between(int from, int to) => to <= from ? 0 : to - from < Block ? Sum(from, to) : Before(to) - Before(from);

    int Before(int line)
    {
        while (blocks.Count <= line / Block)
            blocks.Add(blocks[^1] + Sum((blocks.Count - 1) * Block, blocks.Count * Block));
        return blocks[line / Block] + Sum(line / Block * Block, line);
    }

    int Sum(int from, int to)
    {
        var sum = 0;
        for (var line = from; line < to; line++)
            sum += size(line);
        return sum;
    }
}
