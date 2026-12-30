using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx
{
    /// <summary>What a link of a workbook leads to.</summary>
    public enum LinkSourceKind
    {
        /// <summary>Another workbook: formulas read its cells and names.</summary>
        Workbook,

        /// <summary>Values another program gives while it runs (DDE). They are kept as the file has them.</summary>
        Dde,

        /// <summary>An object of another program (OLE), kept as the file has it.</summary>
        Ole,
    }

    /// <summary>What is known of the values a link brings.</summary>
    public enum LinkState
    {
        /// <summary>They are those the file keeps, as old as the last time somebody brought them over.</summary>
        Kept,

        /// <summary>They were brought over from the other workbook since this one was opened.</summary>
        Updated,

        /// <summary>Formulas ask for a sheet the other workbook does not have, or of which nothing is kept: they are #REF!.</summary>
        MissingSheet,

        /// <summary>The file says that the other workbook could not be found.</summary>
        MissingFile,
    }

    /// <summary>Another file a workbook's formulas take values from (see <see cref="FreeSlate.Workbook.LinkSources"/>).</summary>
    /// <param name="Path">
    /// Where it lies, as Excel shows it: the whole path where the workbook's own is known (<see cref="FreeSlate.Workbook.FileName"/>) or
    /// the file has it, else the way from the workbook's folder ("data\Rates.xlsx"); an address of the web as it is.
    /// </param>
    /// <param name="Kind">What it is.</param>
    /// <param name="State">What is known of its values.</param>
    /// <param name="Sheets">The names of its sheets, as far as the file knows them.</param>
    public sealed record LinkSource(string Path, LinkSourceKind Kind, LinkState State, IReadOnlyList<string> Sheets);
}

namespace FreeSlate
{
    // Links to other workbooks: what they are, bringing their values over, leading them elsewhere and giving them up.
    public sealed partial class Workbook
    {
        /// <summary>
        /// Gives the workbook a link names by its path (as <see cref="LinkSource.Path"/> has it), or null where there is none:
        /// the engine itself opens no file. It is asked where the user types a formula that names another workbook and where a
        /// link is updated or changed without a workbook at hand. The workbook given stays the program's: the engine reads
        /// what it needs at once and keeps no hold of it.
        /// </summary>
        public Func<string, Workbook?>? LinkOpener { get; set; }

        /// <summary>
        /// The other files the workbook's formulas take values from, in the order they came in (Excel's LinkSources, with what
        /// LinkInfo says of each). A link that came in since the workbook was opened is none any more once nothing refers to it;
        /// nor is one that names no file, as old .xls files have them.
        /// </summary>
        public IReadOnlyList<LinkSource> LinkSources
        {
            get
            {
                var uses = Links.Books.Exists(b => b.Touched) ? LinkUses.Of(this) : null;
                return [.. Links.Books.Where((b, i) => !string.IsNullOrWhiteSpace(b.Address) && (!b.Touched || uses![i].Any))
                    .Select(b => new LinkSource(PathOf(b), b.Kind, b.Missing ? LinkState.MissingFile : b.Lacks ? LinkState.MissingSheet : b.Updated ? LinkState.Updated : LinkState.Kept, [.. b.Sheets]))];
            }
        }

        /// <summary>
        /// The folder from which the links' ways in the opened file go: that of the file as it became known first. Saved to
        /// another folder the ways are written from there (see <see cref="SaveLinks"/>).
        /// </summary>
        string? linkFolder;

        /// <summary>The path of another workbook as Excel shows it; the name alone where it lies in a folder of Excel's own, or nowhere.</summary>
        internal string PathOf(ExternalBook link) => link.Kind != LinkSourceKind.Workbook ? link.Address : link.Elsewhere ? LinkPath.Read(link.Address)
            : LinkPath.Shown(linkFolder == null && link.Ways.Whole is { } whole ? whole : link.Address, linkFolder);

        /// <summary>
        /// The address of another workbook for a file of another format, by its number in formulas: whole where it is known
        /// (file:///C:/Reports/Rates.xlsx), else as this workbook's file has it; null where that names none.
        /// </summary>
        internal string? LinkAddress(string number)
        {
            if (Links.Book(number) is not { Address.Length: > 0 } link)
                return null;
            var path = PathOf(link);
            if (link.Kind != LinkSourceKind.Workbook || link.Elsewhere || LinkPath.IsAddress(path) || !LinkPath.IsWhole(path))
                return link.Address.Replace('\\', '/');
            // A server's name stands right behind the two slashes.
            return LinkPath.Ways(path, null).Target.Replace('\\', '/').Replace("file://///", "file://", StringComparison.Ordinal);
        }

        /// <summary>The place of a link by its path, or by the file's name alone where one link alone has it; -1 where there is none.</summary>
        int LinkTo(string source)
        {
            var links = Links.Books;
            var at = links.FindIndex(b => LinkPath.Same(PathOf(b), source));
            if (at >= 0 || source.AsSpan().IndexOfAny("\\/") >= 0)
                return at;
            at = links.FindIndex(b => b.Kind == LinkSourceKind.Workbook && Named(b));
            return at >= 0 && links.FindLastIndex(b => b.Kind == LinkSourceKind.Workbook && Named(b)) == at ? at : -1;

            bool Named(ExternalBook link) => LinkPath.Same(LinkPath.Split(PathOf(link)).File, source);
        }

        int Linked(string source)
        {
            ArgumentNullException.ThrowIfNull(source);
            var at = LinkTo(source);
            return at >= 0 ? at : throw new InvalidOperationException($"The workbook has no link to {source}.");
        }

        /// <summary>What another program gives by DDE is for <see cref="Live"/> to say; an object of another file stays as it is.</summary>
        static void CheckNoObject(ExternalBook link)
        {
            if (link.Kind == LinkSourceKind.Ole)
                throw new InvalidOperationException($"{link.Address} is an object of another program ({link.Program}): it stays as the file has it.");
        }

        /// <summary>
        /// Brings over the values of another workbook that formulas read (Excel's "Update values"): from the workbook given, or
        /// the one <see cref="LinkOpener"/> opens. Its cells are taken with what they hold; what waits to be calculated in it is
        /// calculated first, unless it is calculated by hand. The formulas that read them wait for the next calculation.
        /// Where a formula asks for a sheet the other workbook does not have, Excel asks which one is meant: here
        /// <paramref name="sheet"/> is asked, given the name formulas have; without an answer the references are #REF!. Of a link to
        /// another program (DDE) the source of <see cref="Live"/> is asked for every value anew. Refused where there is no such
        /// link, no workbook to read, or the link leads to an object.
        /// </summary>
        public void UpdateLink(string source, Workbook? opened = null, Func<string, string?>? sheet = null)
        {
            var at = Linked(source);
            CheckNoObject(Links.Books[at]);
            if (Links.Books[at].Kind == LinkSourceKind.Dde)
            {
                Live.AskAgain(LiveKind.Dde, Links.Books[at].Program, Links.Books[at].About);
                return;
            }
            var path = PathOf(Links.Books[at]);
            opened ??= LinkOpener?.Invoke(path) ?? throw new InvalidOperationException($"The workbook {path} cannot be opened.");
            Bring(at, null, opened, sheet);
        }

        /// <summary>
        /// Leads a link to another file (Excel's "Change source"): every formula and name that names the one names the other then,
        /// with its values. These are taken from the workbook given, or the one <see cref="LinkOpener"/> opens; without either
        /// they are #REF! until <see cref="UpdateLink"/> brings them, as Excel has it for a file that is not there. A link to a
        /// file the workbook has a link to already becomes one with that; led to the workbook's own file
        /// (<see cref="FileName"/>), the formulas name its own sheets. For sheets the other file does not have see
        /// <see cref="UpdateLink"/>. A link to another program is led to another one, or to another subject, by both with the bar
        /// between them ("Prices|Bank"). Refused where there is no such link, and for one to an object.
        /// </summary>
        public void ChangeLink(string source, string target, Workbook? opened = null, Func<string, string?>? sheet = null)
        {
            ArgumentException.ThrowIfNullOrEmpty(target);
            var at = Linked(source);
            CheckNoObject(Links.Books[at]);
            if (LinkPath.Same(PathOf(Links.Books[at]), target))
                return;
            if (Links.Books[at].Kind == LinkSourceKind.Dde)
            {
                if (target.IndexOf('|') is not (> 0 and var bar) || bar == target.Length - 1)
                    throw new ArgumentException("A link to another program is a program and a subject with a bar between them: Prices|Bank.", nameof(target));
                var asked = Links.Books[at].Items.ConvertAll(i => i.Name);
                Links.Books[at].Ask(target[..bar], target[(bar + 1)..]);
                Links.Books[at].Items.AddRange(asked.Select(i => (i, (Xlsx.Calc.Value?)null)));
                Changed(at);
                return;
            }
            if (ReferenceEquals(opened, this) || FileName is { } own && LinkPath.Same(own, target))
            {
                // Its own sheets: without the workbook before them.
                Relink(prefix => prefix.Book != Number(at) || prefix.First != null && Sheet(prefix.First) == null || prefix.Last != null && Sheet(prefix.Last) == null ? prefix : Own(prefix));
                if (!LinkUses.Of(this)[at].Any)
                    Drop(at);
                return;
            }
            opened ??= LinkOpener?.Invoke(target);
            var there = LinkTo(target);
            if (there >= 0 && there != at && target.AsSpan().IndexOfAny("\\/") >= 0)
            {
                // The names of the sheets formulas ask for, so that none is lost where the two become one.
                foreach (var name in Links.Books[at].Sheets)
                    Links.Books[there].Ask(name);
                Relink(prefix => prefix.Book != Number(at) ? prefix : LinkRewriter.Prefix(Number(there), prefix.First, prefix.Last));
                Drop(at);
                there -= there > at ? 1 : 0;
                if (opened != null)
                    Bring(there, null, opened, sheet, led: true);
                else
                    Changed(there);
                return;
            }
            Bring(at, target, opened, sheet);

            static SheetPrefix Own(SheetPrefix prefix)
            {
                if (prefix.First == null)
                    return new SheetPrefix("", null, null, null);
                var own = LinkRewriter.Prefix("", prefix.First, prefix.Last);
                return new SheetPrefix(own.Text.Replace("[]", ""), null, prefix.First, prefix.Last);
            }
        }

        static string Number(int place) => (place + 1).ToString(CultureInfo.InvariantCulture);

        /// <summary>
        /// Gives a link up (Excel's "Break link"): every formula that leads to the other workbook, also one that does so only
        /// through a name, becomes the value it shows, whole arrays with all their cells, and charts keep the numbers they show.
        /// Defined names keep their references, and a link such a name needs stays (all of it measured). What waits is
        /// calculated first, unless the workbook is calculated by hand. Refused where there is no such link.
        /// </summary>
        public void BreakLink(string source)
        {
            var at = Linked(source);
            if (CalculationMode != CalculationMode.Manual && NeedsCalculation)
                Recalculate();
            var use = LinkUses.Of(this)[at];
            foreach (var (sheet, row, column) in use.Readers)
                sheet.KeepValue(row, column);
            DropColumnFormulas(Number(at));
            foreach (var chart in SheetEdits.ChartParts(Package).ToList())
            {
                var document = Package.ReadXml(chart);
                if (LinkUses.Freeze(document.Root!, Number(at)))
                {
                    Package.Replace(chart, PackageParts.Bytes(document));
                    Parts.Renewed();
                }
            }
            if (!LinkUses.Of(this)[at].Any)
                Drop(at);
        }

        /// <summary>The columns of tables whose formula names a workbook have none any more: their cells are values now (measured).</summary>
        void DropColumnFormulas(string number)
        {
            foreach (var table in Tables.ToList())
            {
                var document = Package.ReadXml(table.Part);
                var gone = document.Root!.Descendants().Where(e => e.Name.LocalName is "calculatedColumnFormula" or "totalsRowFormula" && e.Value.Contains('[')
                    && FormulaParser.TryParse(e.Value, 0, 0) is { } parts && Mentions.Of(parts).Sheets.Exists(s => s.Book == number)).ToList();
                if (gone.Count == 0)
                    continue;
                gone.ForEach(e => e.Remove());
                Package.Replace(table.Part, PackageParts.Bytes(document));
                TablesChanged();
            }
        }

        /// <summary>Takes a link nothing refers to any more out of the workbook; the ones after it move up by one.</summary>
        void Drop(int at)
        {
            var links = Links;
            if (links.Books[at].Id is { } id)
                links.Gone.Add(id);
            links.Books.RemoveAt(at);
            links.Changed = true;
            if (at < links.Books.Count)
                Relink(prefix => int.TryParse(prefix.Book, NumberStyles.None, CultureInfo.InvariantCulture, out var number) && number > at + 1 ? LinkRewriter.Prefix(Number(number - 2), prefix.First, prefix.Last) : prefix, at);
            links.Renewed();
            Edited();
        }

        /// <summary>Gives the references to other workbooks other prefixes, wherever formulas stand.</summary>
        void Relink(Func<SheetPrefix, SheetPrefix> change, int gone = -1)
        {
            LoadAll();
            var rewriter = new LinkRewriter(change);
            SheetEdits.Sheets(this, sheets, rewriter);
            SheetEdits.Names(this, Names, rewriter);
            SheetEdits.Charts(this, rewriter);
            if (gone >= 0)
                Renumber(gone + 1);
            Links.Renewed();
            Edited();
        }

        /// <summary>
        /// The other places that name a link by its number: macros of shapes and buttons ([2]!Refresh), cells a control or a
        /// picture shows, objects linked as they are. A number above the one that goes is one less.
        /// </summary>
        void Renumber(int gone)
        {
            string Less(string markup) => NumberedPlace().Replace(markup, m => int.TryParse(m.Groups[2].ValueSpan, NumberStyles.None, CultureInfo.InvariantCulture, out var number) && number > gone
                ? m.Groups[1].Value + (number - 1).ToString(CultureInfo.InvariantCulture) + "]" : m.Value);
            foreach (var name in Package.PartNames.Where(HasPlaces).ToList())
            {
                var text = System.Text.Encoding.UTF8.GetString(Package.ReadBytes(name));
                if (Less(text) is var less && less != text)
                {
                    Package.Replace(name, System.Text.Encoding.UTF8.GetBytes(less));
                    Parts.Renewed();
                }
            }
            foreach (var sheet in sheets.Where(s => s.IsLoaded))
            {
                foreach (var section in sheet.Sections.Where(HasPlaces))
                {
                    if (Less(section.Markup!) is not { } less || less == section.Markup)
                        continue;
                    section.Markup = less;
                    sheet.MarkupChanged();
                    sheet.Touch();
                }
            }
        }

        /// <summary>The numbers of the links other places than formulas name (see <see cref="Renumber"/>).</summary>
        internal IEnumerable<int> NumberedPlaces()
        {
            var texts = Package.PartNames.Where(HasPlaces).Select(n => System.Text.Encoding.UTF8.GetString(Package.ReadBytes(n)))
                .Concat(sheets.Where(s => s.IsLoaded).SelectMany(s => s.Sections).Where(HasPlaces).Select(s => s.Markup!));
            return texts.SelectMany(t => NumberedPlace().Matches(t)).Select(m => int.TryParse(m.Groups[2].ValueSpan, NumberStyles.None, CultureInfo.InvariantCulture, out var number) ? number : 0);
        }

        static bool HasPlaces(string part) => (part.StartsWith("/xl/drawings/", StringComparison.OrdinalIgnoreCase) || part.StartsWith("/xl/ctrlProps/", StringComparison.OrdinalIgnoreCase)) && !part.EndsWith(".rels", StringComparison.OrdinalIgnoreCase);

        static bool HasPlaces(SheetSection section) => section.Name is "oleObjects" or "controls" or "AlternateContent" && section.Markup != null;

        [GeneratedRegex("((?:macro|link|fmlaMacro|fmlaLink|fmlaRange|fmlaPict|fmlaTxbx|fmlaGroup|cellRange)=\"'?\\[|<x:Fmla\\w+>'?\\[)(\\d{1,5})\\]")]
        private static partial Regex NumberedPlace();

        /// <summary>
        /// Gives a link what formulas read of it anew, from an opened workbook or, without one, nothing (#REF!); with a path it
        /// leads there from now on.
        /// </summary>
        void Bring(int at, string? target, Workbook? opened, Func<string, string?>? answer, bool led = false)
        {
            var links = Links;
            var link = links.Books[at];
            if (opened is { CalculationMode: not CalculationMode.Manual, NeedsCalculation: true })
                opened.Recalculate();
            // Sheets the other workbook does not have, for which the program names another.
            if (opened != null && answer != null)
            {
                var others = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                foreach (var name in LinkUses.Of(this)[at].Sheets.Select(i => link.Sheets[i]).Where(n => opened.Sheet(n) == null).ToList())
                {
                    if (answer(name) is not { } other)
                        continue;
                    others[name] = opened.Sheet(other)?.Name ?? throw new ArgumentException($"The other workbook has no sheet {other}.", nameof(answer));
                    link.Ask(others[name]);
                }
                if (others.Count > 0)
                {
                    Relink(prefix => prefix.Book != Number(at) || prefix.First == null ? prefix
                        : LinkRewriter.Prefix(prefix.Book, others.GetValueOrDefault(prefix.First, prefix.First), prefix.Last == null ? null : others.GetValueOrDefault(prefix.Last, prefix.Last)));
                }
            }
            var use = LinkUses.Of(this)[at];
            var made = new ExternalBook
            {
                Ways = link.Ways, PathType = link.PathType, Part = link.Part, Id = link.Id, Relations = link.Relations,
                New = link.New, Changed = true, Touched = true, Updated = opened != null, Missing = opened == null,
            };
            if (target != null || link.Missing != made.Missing)
                Lead(made, target ?? PathOf(link));
            foreach (var sheet in opened?.Sheets ?? [])
                made.Sheets.Add(sheet.Name);
            // The macros objects call stay among the names, which stand for nothing.
            made.Names.AddRange(link.Names.Where(n => n is { Formula: null, Sheet: < 0 }));
            foreach (var (name, sheet) in use.Names)
            {
                var owner = sheet < 0 ? null : opened?.Sheet(link.Sheets[sheet]);
                if (opened != null && (sheet < 0 || owner != null))
                    made.Take(opened, name, owner);
            }
            foreach (var index in use.Sheets)
                made.Ask(link.Sheets[index]);
            if (opened != null)
            {
                foreach (var (index, range) in use.Ranges)
                    made.Take(opened, link.Sheets[index], range);
            }
            links.Books[at] = made;
            links.Changed = true;
            Demand(use, led || target != null);
        }

        /// <summary>Has a link lead to a file, by the ways a file writes to it.</summary>
        void Lead(ExternalBook link, string path)
        {
            link.Ways = LinkPath.Ways(path, linkFolder, !link.Missing);
            link.PathType = null;
        }

        /// <summary>
        /// The formulas that read a link wait to be calculated. In a workbook calculated by hand they go on showing what they
        /// showed where the values were brought over anew; where the link leads to another file they are 0 till then
        /// (measured, but for arrays, which keep theirs here).
        /// </summary>
        void Demand(LinkUse use, bool led)
        {
            Links.Renewed();
            foreach (var (sheet, row, column) in use.Readers)
            {
                if (led && CalculationMode == CalculationMode.Manual)
                    Calculator.Clear(sheet, row, column);
                Calculator.Demand(sheet, new RangeRef(row, column, row, column));
            }
            Revision++;
        }

        void Changed(int at)
        {
            var link = Links.Books[at];
            link.Changed = link.Touched = Links.Changed = true;
            Demand(LinkUses.Of(this)[at], led: true);
        }

        // ------------------------------------------------------------------------------------------------------
        // Formulas that name another workbook as a user types it

        /// <summary>
        /// A formula given in the grammar of files that names other workbooks by their names or paths, with their numbers
        /// instead: [Rates.xlsx]Data!A1 is [1]Data!A1 where the first link leads to Rates.xlsx. A workbook without a link gets
        /// one, with the values the formula reads where the program can open it (<see cref="LinkOpener"/>); the workbook's own
        /// name is left out ([Sales.xlsx]Data!A1 is Data!A1 in Sales.xlsx).
        /// </summary>
        internal string Numbered(string text, int row, int column)
        {
            // The functions of an add-in are typed as if they were the workbook's own, and lead to its file.
            Func<string, string?>? addIns = Calculator.Macros is { } macros && text.Contains('(') ? macros.AddInWith : null;
            if (addIns == null && !NamesFile(text) && !text.Contains('|'))
                return text;
            if (text.StartsWith('='))
                return "=" + Numbered(text[1..], row, column);
            if (FormulaParser.TryParse(text, row, column) is not { } parts)
                return text;
            var named = new LinkRewriter(prefix => prefix.Book is { } book && !IsNumber(book) ? By(book, prefix) : prefix) { Files = FileOf, AddIns = addIns, Items = Links.Item }.Name(parts) ?? parts;
            Read(named, row, column);
            return ReferenceEquals(named, parts) ? text : FormulaWriter.Write(named, row, column);
        }

        /// <summary>
        /// Refuses a formula Excel does not take in the rules of formats and of what may be typed into cells: one that names another workbook, joins or cuts references or holds
        /// an array constant. It does not even open a workbook with one of the last (measured).
        /// </summary>
        internal void CheckForRule(string formula, int row, int column)
        {
            if (FormulaParser.TryParse(formula, row, column) is not { } parts)
                return;
            if ((NamesFile(formula) || formula.Contains('|')) && Mentions.Of(parts).Sheets.Exists(s => s.Book != null ? !IsNumber(s.Book) : FileOf(s) != null))
                throw new InvalidOperationException("A rule for formats or for what cells take cannot refer to another workbook.");
            if (TypedRules.Joins(parts.Root))
                throw new InvalidOperationException("A rule for formats or for what cells take cannot join references (A1:A3 A2:A5, (A1,A2), A1:A2:A3) or hold an array constant.");
        }

        /// <summary>Whether a formula may name another workbook: brackets before an exclamation mark, or a file's name or path there.</summary>
        static bool NamesFile(string text)
        {
            var mark = text.IndexOf('!');
            if (mark < 0)
                return false;
            if (text.Contains('[') && text.Contains(']'))
                return true;
            for (; mark >= 0; mark = text.IndexOf('!', mark + 1))
            {
                if (mark == 0)
                    continue;
                var from = text[mark - 1] == '\'' ? text.LastIndexOf('\'', Math.Max(mark - 2, 0)) : mark;
                while (from > 0 && text[mark - 1] != '\'' && (char.IsLetterOrDigit(text[from - 1]) || text[from - 1] is '_' or '.'))
                    from--;
                if (from >= 0 && text.AsSpan(from, mark - from).IndexOfAny(".\\/") >= 0)
                    return true;
            }
            return false;
        }

        static bool IsNumber(string book) => book.Length is > 0 and < 6 && book.AsSpan().IndexOfAnyExceptInRange('0', '9') < 0;

        /// <summary>
        /// The file a name stands in, given where a sheet's name would be ('C:\Data\Rates.xlsx'!Usd, Rates.xlsx!Usd); null for a
        /// sheet of this workbook or what is no file the workbook can be linked to.
        /// </summary>
        string? FileOf(SheetPrefix prefix)
        {
            if (prefix is not { Book: null, First: { } first } || Sheet(first) != null)
                return null;
            // A drive's colon reads as that of a range of sheets.
            var file = prefix.Last == null ? first : first.Length == 1 || prefix.Last.StartsWith("//", StringComparison.Ordinal) ? first + ":" + prefix.Last : null;
            return file != null && (file.AsSpan().IndexOfAny("\\/") >= 0 || LinkTo(file) >= 0 || file.Contains('.')) ? file : null;
        }

        /// <summary>The prefix for a workbook named by its path or its name.</summary>
        SheetPrefix By(string name, SheetPrefix prefix)
        {
            if (name.IndexOf('|') is > 0 and var bar)
            {
                var (program, about) = (name[..bar], name[(bar + 1)..]);
                var link = Links.Dde(program, about);
                if (link < 0)
                {
                    var added = new ExternalBook { New = true, Changed = true, Touched = true };
                    added.Ask(program, about);
                    Links.Books.Add(added);
                    link = Links.Books.Count - 1;
                    Links.Changed = true;
                    Links.Renewed();
                }
                return LinkRewriter.Prefix(Number(link), null, null);
            }
            if (FileName is { } own && (LinkPath.Same(own, name) || LinkPath.Same(LinkPath.Split(own).File, name)) && (prefix.First == null || Sheet(prefix.First) != null))
            {
                var bare = LinkRewriter.Prefix("0", prefix.First, prefix.Last);
                return prefix.First == null ? bare : new SheetPrefix(bare.Text.Replace("[0]", ""), null, prefix.First, prefix.Last);
            }
            var at = LinkTo(name);
            if (at < 0)
            {
                var opened = LinkOpener?.Invoke(name);
                var path = opened?.FileName is { } known && name.AsSpan().IndexOfAny("\\/") < 0 ? known : name;
                var made = new ExternalBook { New = true, Changed = true, Touched = true, Updated = opened != null, Missing = opened == null && LinkOpener != null };
                Lead(made, path);
                foreach (var sheet in opened?.Sheets ?? [])
                    made.Sheets.Add(sheet.Name);
                Links.Books.Add(made);
                at = Links.Books.Count - 1;
                Links.Changed = true;
                Links.Renewed();
            }
            return LinkRewriter.Prefix(Number(at), prefix.First, prefix.Last);
        }

        /// <summary>
        /// Brings over what a formula reads of other workbooks and the workbook does not keep yet, where the program can open
        /// them: Excel reads the file of a workbook that is closed when a formula is typed or filled that names it (measured).
        /// </summary>
        void Read(ParsedFormula formula, int row, int column)
        {
            Dictionary<ExternalBook, Workbook?>? files = null;
            foreach (var (link, first, last, name, range) in LinkReads.Of(formula, row, column))
            {
                if (Links.Book(link) is { Kind: LinkSourceKind.Dde } program && name != null && !program.Items.Exists(i => string.Equals(i.Name, name, StringComparison.OrdinalIgnoreCase)))
                {
                    program.Items.Add((name, null));
                    program.Changed = Links.Changed = true;
                }
                if (Links.Book(link) is not { Kind: LinkSourceKind.Workbook } book)
                    continue;
                if (name != null)
                {
                    if (first != null)
                        book.Ask(first);
                    var owner = first == null ? -1 : book.SheetIndex(first);
                    if (!book.Names.Exists(n => n.Sheet == owner && string.Equals(n.Name, name, StringComparison.OrdinalIgnoreCase)) && Open(book) is { } other && (first == null || other.Sheet(first) != null))
                        book.Take(other, name, first == null ? null : other.Sheet(first));
                }
                else if (first != null)
                {
                    var (a, b) = (book.Ask(first), book.Ask(last ?? first));
                    for (var i = Math.Min(a, b); i <= Math.Max(a, b); i++)
                    {
                        if (!book.Knows(i, range) && Open(book) is { } other)
                            book.Take(other, book.Sheets[i], range);
                    }
                }
                book.Changed = book.Touched = Links.Changed = true;
                Links.Renewed();
            }

            // Asked for once for each formula, and what waits in it calculated.
            Workbook? Open(ExternalBook link)
            {
                if ((files ??= []).TryGetValue(link, out var known))
                    return known;
                known = LinkOpener?.Invoke(PathOf(link));
                if (known is { CalculationMode: not CalculationMode.Manual, NeedsCalculation: true })
                    known.Recalculate();
                link.Missing = known == null && LinkOpener != null;
                link.Updated |= known != null;
                return files[link] = known;
            }
        }

        /// <summary>Brings over what the formulas of a range read of other workbooks, after they were copied or filled there.</summary>
        internal void ReadLinked(Worksheet sheet, RangeRef range)
        {
            if (LinkOpener == null || links is not { Books.Count: > 0 })
                return;
            for (var r = range.Row; r <= Math.Min(range.LastRow, sheet.Cells.RowCount - 1); r++)
            {
                if (sheet.Cells.Row(r) is not { } row)
                    continue;
                for (var i = 0; i < row.Count; i++)
                {
                    if (range.Contains(r, row.Cells[i].Column) && row.Cells[i].Formula is { } formula && formula.Text.Contains('[') && FormulaText.Parts(formula) is { } parts)
                        Read(parts, r, row.Cells[i].Column);
                }
            }
        }

        /// <summary>
        /// A formula with the numbers of other workbooks replaced by their paths, as Excel shows it, and that of the workbook itself by its name
        /// (Sales.xlsm!Rate(A1)); functions of an add-in that is open stand alone.
        /// </summary>
        internal ParsedFormula WithPaths(ParsedFormula parts)
        {
            return new LinkRewriter(Shown) { StandAlone = Calculator.Macros is { } macros ? prefix => Path(prefix) is { } path && macros.IsAddIn(path) : null }.Name(parts) ?? parts;

            string? Path(SheetPrefix prefix) => Links.Book(prefix.Book!) is { Kind: LinkSourceKind.Workbook } link && PathOf(link) is { Length: > 0 } path ? path : null;

            SheetPrefix Shown(SheetPrefix prefix)
            {
                if (prefix.Book == "0")
                    return BookName(Culture) is { } own ? LinkRewriter.Shown(own, prefix) : prefix;
                if (Links.Book(prefix.Book!) is { Kind: LinkSourceKind.Dde } program)
                    return FormulaParser.ProgramPrefix(program.Program, program.About);
                return Path(prefix) is { } path ? LinkRewriter.Shown(Application?.ShownAs(path, this) ?? path, prefix) : prefix;
            }
        }

        // ------------------------------------------------------------------------------------------------------
        // The links' parts

        /// <summary>
        /// Writes the links that changed into their parts, those that came in into new ones, and takes away what is gone:
        /// before a state of the workbook is kept, and before it is saved.
        /// </summary>
        void WriteLinks()
        {
            if (links is not { Changed: true })
                return;
            links.Changed = false;
            var root = markup.Root!;
            var main = root.Name.Namespace;
            // The names of the relationships' attribute and types as this file has them (a Strict one names them differently).
            var id = root.Element(main + "sheets")?.Elements().SelectMany(s => s.Attributes()).FirstOrDefault(a => a.Name.LocalName == "id" && a.Name.Namespace != XNamespace.None)?.Name
                     ?? XName.Get("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
            var types = RelationshipTypes;
            foreach (var gone in links.Gone)
            {
                if (Package.Relationship(part, gone) is { } relationship)
                    SheetParts.Remove(Package, part, relationship);
            }
            links.Gone.Clear();
            foreach (var link in links.Books.Where(l => l.Changed && l.Kind != LinkSourceKind.Ole))
            {
                var bytes = PackageParts.Bytes(link.Kind == LinkSourceKind.Dde ? link.ProgramMarkup(main, link.Part == null ? null : Package.ReadXml(link.Part))
                    : link.Markup(main, link.Relations ??= id.Namespace, null, true));
                if (link.Part == null)
                {
                    link.Part = SheetParts.Free(Package, PackageParts.Sibling(part, "externalLinks/externalLink"), ".xml");
                    link.Id = SheetParts.Add(Package, part, link.Part, bytes, types + "externalLink", "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml");
                }
                else
                    Package.Replace(link.Part, bytes);
                if (link.Kind == LinkSourceKind.Workbook)
                    Package.Replace(Opc.OpcPackage.RelationshipsPart(link.Part), PackageParts.Bytes(link.Relationships(types)));
                link.Changed = false;
            }
            root.Element(main + "externalReferences")?.Remove();
            if (links.Books.Count > 0)
            {
                SheetSections.Child(root, "externalReferences", WorkbookOrder)
                    .Add(links.Books.Where(l => l.Id != null).Select(l => new XElement(main + "externalReference", new XAttribute(id, l.Id!))));
            }
            partChanged = true;
        }

        /// <summary>What the types of this file's relationships begin with: a Strict file has others.</summary>
        string RelationshipTypes => Package.Relationships(part).FirstOrDefault(r => r.Is("worksheet"))?.Type is { } like ? like[..(like.LastIndexOf('/') + 1)] : "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";

        /// <summary>
        /// The links' parts as they are saved: with the sheets formulas ask for in vain, no values at all where the workbook
        /// keeps none (<see cref="SaveLinkValues"/>), and the ways from the folder the workbook is in now. The places of the
        /// links the file does not have: those that came in since the workbook was opened and are used by nothing any more
        /// (measured). The links behind them have other numbers in the file than here (<see cref="SavedFormula"/>); where
        /// <paramref name="renumber"/> is false every link stays.
        /// </summary>
        List<int> SaveLinks(Dictionary<string, byte[]?> parts, bool renumber)
        {
            WriteLinks();
            var unused = new List<int>();
            var moved = Folder != linkFolder;
            if (links == null && linkStories == null && SaveLinkValues && !moved || Links.Books.Count == 0)
                return unused;
            var main = markup.Root!.Name.Namespace;
            var uses = Links.Books.Exists(l => l.Touched) ? LinkUses.Of(this) : null;
            var fixedTo = uses == null ? -1 : Array.FindLastIndex(uses, u => u.Fixed);
            for (var i = Links.Books.Count - 1; i >= 0; i--)
            {
                var link = Links.Books[i];
                if (link is not { Kind: not LinkSourceKind.Ole, Part: { } name })
                    continue;
                // What came in since is behind everything the file had: the formulas that name a link behind it came in since
                // as well, and are written with the sheets that changed.
                if (renumber && link.Touched && !uses![i].Any && (unused.Count == Links.Books.Count - 1 - i || link.New && i > fixedTo) && Package.Relationship(part, link.Id!) is { } relationship)
                {
                    PackageParts.Remove(Package, parts, part, relationship);
                    if (link.Kind == LinkSourceKind.Workbook)
                        parts[Opc.OpcPackage.RelationshipsPart(name)] = null;
                    unused.Add(i);
                    continue;
                }
                if (link.Kind == LinkSourceKind.Dde)
                    continue;
                XDocument? document = null;
                if (link.Touched)
                    document = link.Markup(main, link.Relations!, uses![i], SaveLinkValues);
                else if (!SaveLinkValues && Package.ReadXml(name) is var known && known.Descendants().Where(e => e.Name.LocalName == "sheetDataSet").ToList() is { Count: > 0 } sets)
                {
                    sets.ForEach(s => s.Remove());
                    document = known;
                }
                if ((moved || link.Touched) && !link.Elsewhere && PathOf(link) is var path && LinkPath.IsWhole(path) && LinkPath.Ways(path, Folder, !link.Missing) is var ways && ways != link.Ways)
                {
                    document ??= Package.ReadXml(name);
                    ExternalBook.Lead(document, link.Relations!, ways);
                    parts[Opc.OpcPackage.RelationshipsPart(name)] = PackageParts.Bytes(ExternalBook.Relationships(RelationshipTypes, null, ways));
                }
                if (document != null)
                    parts[name] = PackageParts.Bytes(document);
            }
            for (int i = 0, gone = 0; unused.Count > 0 && i < Links.Books.Count; i++)
            {
                if (unused.Contains(i))
                    gone++;
                else if (gone > 0)
                    (savedNumbers ??= [])[Number(i)] = Number(i - gone);
            }
            return unused;
        }

        /// <summary>The numbers links have in the file being saved, by those they have here, where they are others.</summary>
        Dictionary<string, string>? savedNumbers;

        /// <summary>A formula as the file being saved has it: with the numbers the links have there.</summary>
        internal string SavedFormula(string text)
        {
            if (savedNumbers == null || !text.Contains('[') || FormulaParser.TryParse(text, 0, 0) is not { } parts)
                return text;
            var rewriter = new LinkRewriter(prefix => savedNumbers.TryGetValue(prefix.Book!, out var number) ? LinkRewriter.Prefix(number, prefix.First, prefix.Last) : prefix);
            return rewriter.Name(parts) is { } changed ? FormulaWriter.Write(changed, 0, 0) : text;
        }

        /// <summary>The workbook's part as it is saved: without the links nothing uses any more, and with what is to be said of the calculation.</summary>
        byte[] WorkbookPart(List<int> unused, List<(string Name, string? Value)> calculated)
        {
            if (unused.Count == 0 && calculated.Count == 0)
                return WorkbookPart();
            var document = new XDocument(markup);
            var root = document.Root!;
            if (unused.Count > 0)
            {
                var main = root.Name.Namespace;
                var gone = unused.Select(i => Links.Books[i].Id).ToHashSet();
                var references = root.Element(main + "externalReferences")!;
                references.Elements().Where(e => e.Attributes().Any(a => a.Name.LocalName == "id" && gone.Contains(a.Value))).ToList().ForEach(e => e.Remove());
                if (!references.HasElements)
                    references.Remove();
                foreach (var name in root.Element(main + "definedNames")?.Elements() ?? [])
                {
                    if (SavedFormula(name.Value) is var formula && formula != name.Value)
                        name.Value = formula;
                }
            }
            foreach (var (name, value) in calculated)
                SetCalculationSetting(root, name, value);
            return WorkbookPart(document);
        }

        /// <summary>A workbook to hold the kept values of another one: sheets without a file behind them, of any names.</summary>
        internal static Workbook Holder()
        {
            var book = Create("1");
            book.sheets.Clear();
            return book;
        }

        internal void Hold(string name)
        {
            var sheet = new Worksheet(this, name, SheetKind.Worksheet, SheetVisibility.Visible, null);
            sheet.Load();
            sheets.Add(sheet);
        }
    }
}
