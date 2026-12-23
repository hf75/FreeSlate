namespace FreeSlate.Xlsx.Vba;

/// <summary>Something of a sheet its file gives no name, as a macro holds it: the same one while it is changed and moved.</summary>
sealed class Held<T> where T : class
{
    /// <summary>It as it stands now; null when the sheet has it no more.</summary>
    public T? Now { get; set; }
}

/// <summary>
/// The things of a kind a sheet has, in their order: the rules of its conditional formats, the groups of its sparklines. They have no names, so that those macros hold are known again by what
/// they are when something else than the macro's own objects changed the sheet.
/// </summary>
/// <param name="read">Reads them from the sheet.</param>
/// <param name="same">By what one is known again, the surest sign first.</param>
sealed class HeldList<T>(Worksheet sheet, Func<Worksheet, IReadOnlyList<T>> read, params Func<T, T, bool>[] same) where T : class
{
    List<Held<T>> things = [];
    (int, int, int, int, int)? at;

    public IReadOnlyList<Held<T>> All
    {
        get
        {
            if (at != sheet.Workbook.Stamp)
                Renew();
            return things;
        }
    }

    /// <summary>What a macro holds as it stands now; null when the sheet has it no more.</summary>
    public T? Of(Held<T> one) => All.Contains(one) ? one.Now : null;

    /// <summary>Changes one: what it is afterwards is known from the change, and may be from the others too.</summary>
    /// <exception cref="FreeSlate.Vba.VbaException">Error 424: the sheet has it no more.</exception>
    public void Change(Held<T> one, Func<T, T?> change, Action? others = null)
    {
        if (Of(one) is not { } now)
            throw ExcelErrors.Deleted();
        var next = change(now);
        others?.Invoke();
        one.Now = next;
        Renew();
    }

    void Renew()
    {
        var left = things.Where(h => h.Now != null).ToList();
        foreach (var gone in things.Except(left))
            gone.Now = null;
        var now = read(sheet);
        at = sheet.Workbook.Stamp;
        var found = new Held<T>?[now.Count];
        foreach (var sign in same)
        {
            for (var i = 0; i < now.Count && left.Count > 0; i++)
            {
                if (found[i] == null && left.FindIndex(h => sign(h.Now!, now[i])) is >= 0 and var place)
                {
                    found[i] = left[place];
                    left.RemoveAt(place);
                }
            }
        }
        foreach (var gone in left)
            gone.Now = null;
        things = [];
        for (var i = 0; i < now.Count; i++)
        {
            var one = found[i] ?? new Held<T>();
            one.Now = now[i];
            things.Add(one);
        }
    }
}
