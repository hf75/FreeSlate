namespace FreeSlate.Mashup;

/// <summary>
/// Rows of a table often lead to a file or an address each: the files of a folder put together, a page for every number. Where the
/// answer for one is on its way, and the evaluation is given up for it (<see cref="MashupMissing"/>), what the rows behind
/// it ask for is asked for as well, so that all of them are on their way together and the formula is not evaluated once for each.
/// </summary>
static class Ahead
{
    /// <summary>How many rows are looked at besides.</summary>
    const int Most = 31;

    /// <summary>Goes through what lies in the cell of a row.</summary>
    /// <param name="inside">What lies there.</param>
    /// <param name="rows">The rows, at the one the cell is in.</param>
    /// <param name="column">The place of the cell.</param>
    public static IEnumerable<MRecord> Within(Func<IEnumerable<MRecord>> inside, IEnumerator<MRecord> rows, int column)
    {
        IEnumerator<MRecord>? items = null;
        try
        {
            while (true)
            {
                try
                {
                    if (!(items ??= inside().GetEnumerator()).MoveNext())
                        yield break;
                }
                catch (MashupMissing)
                {
                    Look(rows, row => Touch(row[column]));
                    throw;
                }
                yield return items.Current;
            }
        }
        finally
        {
            items?.Dispose();
        }
    }

    /// <summary>The values of a list's items.</summary>
    public static IEnumerable<MValue> Values(MList list)
    {
        using var items = list.Items.GetEnumerator();
        while (items.MoveNext())
        {
            MValue value;
            try
            {
                value = items.Current.Value;
            }
            catch (MashupMissing)
            {
                Look(items, item => Touch(item));
                throw;
            }
            yield return value;
        }
    }

    /// <summary>Looks at the next ones. Whatever comes of it shows when the formula comes to them itself.</summary>
    public static void Look<T>(IEnumerator<T> items, Action<T> look)
    {
        for (var i = 0; i < Most; i++)
        {
            try
            {
                if (!items.MoveNext())
                    return;
            }
            catch (Exception error) when (error is MashupMissing or MException)
            {
                return;
            }
            try
            {
                look(items.Current);
            }
            catch (Exception error) when (error is MashupMissing or MException)
            {
            }
        }
    }

    /// <summary>Has a value worked out so far that what it needs from outside is asked for.</summary>
    public static void Touch(MReference reference)
    {
        switch (reference.Value)
        {
            case MTable table:
                _ = table.Rows.FirstOrDefault();
                break;
            case MList list:
                _ = list.Items.FirstOrDefault()?.Value;
                break;
            case MRecord { Count: > 0 } record:
                _ = record[0].Value;
                break;
            case MBinary binary:
                _ = binary.Bytes;
                break;
        }
    }
}
