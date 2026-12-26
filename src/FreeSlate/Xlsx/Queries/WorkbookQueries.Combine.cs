using FreeSlate.Mashup;
using FreeSlate.Mashup.Syntax;

namespace FreeSlate.Xlsx.Queries;

public sealed partial class WorkbookQueries
{
    /// <summary>
    /// Makes one table of the files of a folder and the folders in it ("Combine Files"). As the editor does, it makes the query and,
    /// in a group of their own, four that help it: the first file as an example, a parameter that stands for a file, a query that
    /// shows with the example what is made of a file, and the function that does it with each.
    /// </summary>
    /// <param name="path">The path of the folder.</param>
    /// <param name="item">What is taken of a file that holds several things: the name of a sheet, the Id of a table of a PDF; null for the first.</param>
    /// <param name="name">The name of the query; null for that of the folder.</param>
    /// <param name="cancel">Ends it: nothing is changed then.</param>
    /// <exception cref="InvalidOperationException">Nobody gives the folder or its first file, or it holds none.</exception>
    public async Task<Query> AddFromFilesAsync(string path, string? item = null, string? name = null, CancellationToken cancel = default)
    {
        ArgumentException.ThrowIfNullOrEmpty(path);
        if (name != null)
            Check(name);
        var isGerman = book.Culture.Language.Name == "de";
        string Word(string english, string german) => isGerman ? german : english;
        var made = new List<Query>();
        try
        {
            var query = AddFromFolder(path, name);
            made.Add(query);
            var editor = query.Edit();
            var shown = editor.AddStep($"Table.SelectRows({SourceWord}, each [Attributes]?[Hidden]? <> true)");
            shown.Name = Word("Filtered Hidden Files1", "Gefilterte ausgeblendete Dateien1");
            var list = await editor.LookAsync(null, cancel).ConfigureAwait(true);
            if (list.Error is { } error)
                throw new InvalidOperationException($"The folder {path} cannot be read. {error.Message}");
            if (list.Rows.Count == 0)
                throw new InvalidOperationException($"The folder {path} holds no file.");
            string Of(string column) => list.Rows[0][list.Columns.Index().First(c => c.Item.Name == column).Index].Text;
            var (file, kind) = (Of("Folder Path") + Of("Name"), Of("Extension").ToLowerInvariant());

            var files = MashupNames.Text(shown.Name);
            var into = Word("Navigation1", "Navigation1");
            var sample = Added(Word("Sample File", "Beispieldatei"), $"{query.Formula[..query.Formula.LastIndexOf("\r\nin\r\n", StringComparison.Ordinal)]},\r\n    {into} = {files}{{0}}[Content]\r\nin\r\n    {into}");
            var parameter = Free("Parameter", 1);
            var sampled = MashupNames.Text(sample.Name);
            Added(parameter, $"{sampled} meta [IsParameterQuery=true, BinaryIdentifier={sampled}, Type=\"Binary\", IsParameterQueryRequired=true]");
            var one = await Transformed(Numbered(Word("Transform Sample File", "Beispieldatei transformieren"))).ConfigureAwait(true);
            made.Add(one);
            var inner = string.Join("\r\n", one.Formula.Split("\r\n").Select((line, i) => i == 0 ? line : "    " + line));
            var function = Added(Word("Transform File", "Datei transformieren"), $"let\r\n    {SourceWord} = ({parameter}) => {inner}\r\nin\r\n    {SourceWord}");

            var column = function.Name;
            Step(Word("Invoke Custom Function1", "Benutzerdefinierte Funktion aufrufen1"), input => $"Table.AddColumn({input}, {MWriter.TextText(column)}, each {MashupNames.Text(column)}([Content]))");
            Step(Word("Renamed Columns1", "Umbenannte Spalten1"), input => $"Table.RenameColumns({input}, {{\"Name\", \"Source.Name\"}})");
            Step(Word("Removed Other Columns1", "Andere entfernte Spalten1"), input => $"Table.SelectColumns({input}, {{\"Source.Name\", {MWriter.TextText(column)}}})");
            Step(Word("Expanded Table Column1", "Erweiterte Tabellenspalte1"), input => $"Table.ExpandTableColumn({input}, {MWriter.TextText(column)}, Table.ColumnNames({MashupNames.Text(column)}({sampled})))");
            await editor.LookAsync(null, cancel).ConfigureAwait(true);
            editor.AddTypes();

            var group = AddGroup(FreeGroup(string.Format(Word("Transform File from {0}", "Datei aus {0} transformieren"), query.Name)));
            var helpers = AddGroup(Word("Helper Queries", "Hilfsabfragen"), null, group);
            foreach (var helper in made.Skip(1))
                helper.Group = helper == one ? group : helpers;
            return query;

            void Step(string title, Func<string, string> formula) => editor.AddStep(formula(MashupNames.Text(editor.Step!.Name))).Name = title;

            async Task<Query> Transformed(string title)
            {
                switch (kind)
                {
                    case ".xlsx" or ".xlsm" or ".xlsb" or ".xls" or ".ods":
                        var sheet = item ?? await First($"Excel.Workbook(File.Contents({MWriter.TextText(file)}), null, true)", 2).ConfigureAwait(true);
                        return await Asked(title, $"Excel.Workbook({parameter}, null, true)", ($"{sheet}_Sheet", $"{{[Item={MWriter.TextText(sheet)},Kind=\"Sheet\"]}}[Data]"), true, false, cancel, false).ConfigureAwait(true);
                    case ".pdf":
                        var table = item ?? "Table001";
                        return await Asked(title, $"Pdf.Tables({parameter}, [Implementation=\"1.3\"])", (table, $"{{[Id={MWriter.TextText(table)}]}}[Data]"), null, true, cancel, false).ConfigureAwait(true);
                    case ".json":
                        return Written(title, $"Json.Document({parameter})", null);
                    case ".xml":
                        return Written(title, $"Xml.Tables({parameter})", null);
                    default:
                        var (step, looks) = Parted(parameter, await Host.ReadFile(file, cancel).ConfigureAwait(true), null, null);
                        return await Asked(title, step, null, null, looks, cancel, false).ConfigureAwait(true);
                }
            }

            // The first thing a file holds, by what the list of them says in a column.
            async Task<string> First(string source, int place)
            {
                var look = Written(Numbered(Word("Sample", "Beispiel")), source, null);
                try
                {
                    var parts = await look.Edit().LookAsync(null, cancel).ConfigureAwait(true);
                    return parts is { Error: null, Rows.Count: > 0 } ? parts.Rows[0][place].Text : throw new InvalidOperationException($"The file {file} cannot be read. {parts.Error?.Message}");
                }
                finally
                {
                    look.Delete();
                }
            }
        }
        catch (Exception error) when (error is OperationCanceledException or InvalidOperationException or IOException or MException or UnauthorizedAccessException)
        {
            foreach (var query in made.Where(q => q.Exists))
                query.Delete();
            throw error is OperationCanceledException or InvalidOperationException ? error : new InvalidOperationException($"The files of {path} cannot be read. {error.Message}", error);
        }

        Query Added(string wanted, string formula)
        {
            var query = Add(Numbered(wanted), formula);
            made.Add(query);
            return query;
        }

        string Free(string word, int from)
        {
            for (var n = from; ; n++)
            {
                if (this[word + Said(n)] == null)
                    return word + Said(n);
            }
        }

        string FreeGroup(string wanted)
        {
            var free = wanted;
            for (var n = 2; Groups.Any(g => g.ParentId == null && string.Equals(g.Name, free, StringComparison.OrdinalIgnoreCase)); n++)
                free = $"{wanted} ({Said(n)})";
            return free;
        }
    }

    /// <summary>Does what <see cref="AddFromFilesAsync"/> does and waits for it.</summary>
    public Query AddFromFiles(string path, string? item = null, string? name = null) => Refreshing.Wait(() => AddFromFilesAsync(path, item, name));
}
