using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Model.Storage;

/// <summary>
/// The numbers objects of a model have in its files ("ID"): names mostly, which stay when the object is renamed and which files are called by.
/// </summary>
static class ModelIds
{
    /// <summary>What Excel leaves out of a name (measured with a column of each sign: "a.b" has the number "ab").</summary>
    const string Signs = "./\\:*?\"<>|'$&%;,=+![]{}`()";

    /// <summary>The longest number (measured: that of a name of 100 characters is as long).</summary>
    const int Longest = 100;

    /// <summary>A number for a name: without signs that mean something in the engine's languages or a file's name, and unlike those there are ("ab", "ab1", "ab2").</summary>
    public static string For(string name, ICollection<string> taken)
    {
        var text = new StringBuilder(name.Length);
        foreach (var c in name)
        {
            if (Signs.IndexOf(c) < 0 && !char.IsControl(c))
                text.Append(c);
        }
        // Files bear the number too, and some names are devices to Windows.
        var id = text.ToString().Trim();
        if (id.Length > Longest)
            id = id[..(char.IsHighSurrogate(id[Longest - 1]) ? Longest - 1 : Longest)].TrimEnd();
        if (id.Length == 0)
            id = "Column";
        else if (IsDevice(id))
            id += "S";
        var result = id;
        for (var number = 1; taken.Contains(result); number++)
            result = id + number.ToString(CultureInfo.InvariantCulture);
        taken.Add(result);
        return result;
    }

    /// <summary>Gives the tables that have no number yet theirs: the workbook names them by it, before the model is written.</summary>
    public static void Give(DataModel model)
    {
        // The case of letters does not tell files apart.
        var taken = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var table in model.Tables)
        {
            if (table.Id is { } known && !taken.Add(known))
                table.Id = null;
        }
        foreach (var table in model.Tables)
        {
            // The number of a table a query fills is its name and one of its own: "Sales_0b1f…".
            var asked = table is { SourceKind: ModelSourceKind.Query, Source.Length: > 0 };
            table.Id ??= asked ? $"{For(table.Name, [])}_{Guid.NewGuid():D}" : For(table.Name, taken);
            if (asked)
                table.DataSourceId ??= Guid.NewGuid().ToString("D");
        }
    }

    static bool IsDevice(string id) => id.ToUpperInvariant() is "CON" or "PRN" or "AUX" or "NUL" or ['C', 'O', 'M', >= '0' and <= '9'] or ['L', 'P', 'T', >= '0' and <= '9'];
}
