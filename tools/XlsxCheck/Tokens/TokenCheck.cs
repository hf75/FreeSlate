using FreeSlate;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Formulas;
using XlsxCheck.Checks;
using Biff = FreeSlate.Xlsx.Xls;
using Xlsb = FreeSlate.Xlsx.Xlsb;

namespace XlsxCheck.Tokens;

/// <summary>
/// Holds the tokens the engine writes for formulas against the ones Excel wrote: every formula of the workbooks Excel
/// saved as .xlsb and .xls (cells, array formulas, shared formulas, names, conditional formats, validations) is read
/// into its parts and written again. Bytes that mean nothing are left out of the comparison. Says what differs, by
/// kind. "others" takes the .xls files of other projects, written by many versions of Excel and by other programs.
/// </summary>
public sealed class TokenCheck : ICheckCommand
{
    public string Name => "tokens";
    public string Help => "[xlsb|xls|others|asked|ask] [part of a name …] [--show=N] [--all]: the tokens of formulas against those Excel wrote in the workbooks it saved as .xlsb and .xls; asked: against its answers in questions/tokens; ask: asks Excel those without an answer (--all: all of them)";

    public int Run(List<string> words, List<string> options)
    {
        var show = options.Find(o => o.StartsWith("--show=", StringComparison.Ordinal)) is { } s ? int.Parse(s["--show=".Length..]) : 3;
        if (words is ["ask" or "asked", .. var files])
        {
            if (words[0] == "ask")
                TokenAsk.Ask(files, options.Contains("--all"));
            var (same, other) = TokenAsk.Hold(files);
            foreach (var line in other.Take(options.Count > 0 ? show : int.MaxValue))
                Console.WriteLine("  " + line);
            Console.WriteLine($"tokens asked: {same} as Excel, {other.Count} otherwise");
            return other.Count == 0 ? 0 : 1;
        }
        var formats = words.Where(w => w is "xlsb" or "xls" or "others").ToList();
        var filters = words.Except(formats).ToList();
        if (formats.Count == 0)
            formats = ["xlsb", "xls"];
        foreach (var name in formats)
            Compare(name, filters, show);
        return 0;
    }

    /// <summary>A formula of a file: where it stands, its bytes, its parts.</summary>
    internal readonly record struct Written(string Where, TokenPlace Place, int Sheet, int Row, int Column, byte[] Tokens, byte[] Extra, Node? Root, string? Problem);

    static void Compare(string which, List<string> filters, int show)
    {
        var format = which == "xlsb" ? TokenFormat.Xlsb : TokenFormat.Xls;
        var folder = which == "others" ? Repo.ExternalXls : Path.Combine(Repo.Artifacts, "formats", "xls", "corpus");
        var files = format == TokenFormat.Xlsb
            ? XlsbBooks.Chosen().Select(n => (Name: n, Path: Path.Combine(XlsbBooks.Folder("corpus/" + n), "excel.xlsb")))
                .Concat(XlsbBooks.Projects().Select(n => (Name: "projects/" + n, Path: XlsbBooks.ProjectFile(n))))
            : Directory.GetFiles(folder, "*.xls", SearchOption.AllDirectories).Order(StringComparer.Ordinal)
                .Select(p => (Name: Path.GetRelativePath(folder, p).Replace('\\', '/'), Path: p));
        var chosen = files.Where(f => File.Exists(f.Path) && (filters.Count == 0 || filters.Any(x => f.Name.Contains(x, StringComparison.OrdinalIgnoreCase)))).ToList();
        var same = new int[Enum.GetValues<TokenPlace>().Length];
        var other = new int[same.Length];
        var kinds = new Dictionary<string, List<string>>(StringComparer.Ordinal);
        var books = 0;
        foreach (var (name, path) in chosen)
        {
            FileNames names;
            List<Written> formulas;
            Workbook model;
            try
            {
                var bytes = File.ReadAllBytes(path);
                (names, formulas) = format == TokenFormat.Xlsb ? ReadXlsb(bytes) : ReadXls(bytes);
                model = Repo.Opened(bytes, format == TokenFormat.Xlsb ? WorkbookFormat.Binary : WorkbookFormat.Excel97);
            }
            catch (Exception e) when (e is InvalidDataException or FormatException or NotSupportedException or IOException or PasswordException)
            {
                if (which != "others")
                    Console.WriteLine($"  {name}: {e.Message}");
                continue;
            }
            books++;
            using (model)
            {
                var tables = new KnownTables(names, model);
                var writer = new TokenWriter(format, tables);
                foreach (var formula in formulas)
                {
                    tables.Current = formula.Sheet;
                    string? kind = null;
                    byte[] tokens = [], extra = [];
                    if (formula.Root == null)
                        kind = "not read: " + formula.Problem;
                    else if (!writer.Write(formula.Root, formula.Row, formula.Column, formula.Place))
                        kind = "not written: " + writer.Problem;
                    else
                    {
                        (tokens, extra) = (writer.Tokens.ToArray(), writer.Extra.ToArray());
                        var (a, ax) = TokenList.Plain(formula.Tokens, formula.Extra, format);
                        var (b, bx) = TokenList.Plain(tokens, extra, format);
                        if (a.AsSpan().SequenceEqual(b) && ax.AsSpan().SequenceEqual(bx))
                        {
                            same[(int)formula.Place]++;
                            continue;
                        }
                        kind = Kind(a, b, ax.AsSpan().SequenceEqual(bx), format);
                    }
                    other[(int)formula.Place]++;
                    if (!kinds.TryGetValue(kind, out var examples))
                        kinds.Add(kind, examples = []);
                    (int, int)? far = formula.Place is TokenPlace.Cell or TokenPlace.Array ? null : (formula.Row, formula.Column);
                    examples.Add(examples.Count >= show ? "" : $"{name} {formula.Where} ({formula.Place}): {(formula.Root == null ? "" : Cut(FormulaWriter.Write(new ParsedFormula(formula.Root, ""), formula.Row, formula.Column)))}\n"
                        + $"        Excel  {Cut(TokenList.Text(formula.Tokens, formula.Extra, format, names, far))}"
                        + (tokens.Length == 0 ? "" : $"\n        engine {Cut(TokenList.Text(tokens, extra, format, names, far))}"));
                }
            }
        }
        Console.WriteLine($"tokens {which}: {books} workbooks; formulas the same / otherwise: "
            + string.Join(", ", Enum.GetValues<TokenPlace>().Where(p => same[(int)p] + other[(int)p] > 0).Select(p => $"{p} {same[(int)p]}/{other[(int)p]}")));
        foreach (var (kind, examples) in kinds.OrderByDescending(k => k.Value.Count))
        {
            Console.WriteLine($"  {examples.Count,6}  {kind}");
            foreach (var example in examples.Take(show))
                Console.WriteLine("      " + example);
        }

        static string Cut(string text) => text.Length > 400 ? text[..400] + " …" : text;
    }

    /// <summary>What the first difference is, in a few words: the tokens at the place.</summary>
    static string Kind(byte[] a, byte[] b, bool extraSame, TokenFormat format)
    {
        var (x, y) = (TokenList.Read(a, format), TokenList.Read(b, format));
        for (var i = 0; i < Math.Max(x.Count, y.Count); i++)
        {
            if (i >= x.Count || i >= y.Count)
                return $"{(i >= x.Count ? "end" : What(a, x[i]))} / {(i >= y.Count ? "end" : What(b, y[i]))}";
            if (a.AsSpan(x[i].Start, x[i].End - x[i].Start).SequenceEqual(b.AsSpan(y[i].Start, y[i].End - y[i].Start)))
                continue;
            var (p, q) = (What(a, x[i]), What(b, y[i]));
            return p == q ? p + " with other data" : $"{p} / {q}";
        }
        return extraSame ? "bytes" : "data behind the tokens";

        static string What(byte[] bytes, Token token) => $"{token.Kind:x2}{(token.Kind == 0x19 ? "." + bytes[token.Start + 1].ToString("x2") : "")}{(token.Class > 0 ? "rva"[token.Class - 1].ToString() : "")}";
    }

    internal static (FileNames Names, List<Written> Formulas) ReadXlsb(byte[] bytes)
    {
        using var package = OpcPackage.Open(bytes);
        var workbook = package.FirstRelationship("/", "officeDocument")!.Target;
        var book = Xlsb.XlsbPackage.Gather(package, workbook, out var sheetParts);
        var names = new FileNames { Sheets = book.Sheets };
        foreach (var link in book.Links)
        {
            names.Links.Add(new FileNames.Link
            {
                Kind = link.Kind switch { Xlsb.LinkKind.Self => FileNames.Kind.Own, Xlsb.LinkKind.Same => FileNames.Kind.Same, Xlsb.LinkKind.Addin => FileNames.Kind.AddIn, _ => FileNames.Kind.Other },
                Number = link.Number, Sheets = link.Sheets, Names = [.. link.Names.Select(n => (n.Name, n.Sheet))],
            });
        }
        names.Places.AddRange(book.Xtis.Select(x => (x.Link, x.First, x.Last)));
        names.Names.AddRange(book.Names.Select(n => (n.Name, n.Scope)));
        var formulas = new List<Written>();
        foreach (var (part, index) in sheetParts.OrderBy(p => p.Value))
        {
            if (!package.ContentType(part)!.EndsWith("worksheet", StringComparison.OrdinalIgnoreCase))
                continue;
            var reader = new Xlsb.RecordReader(package.ReadBytes(part));
            var row = 0;
            (int Row, int Column) first = default;
            while (reader.Read())
            {
                var data = reader.Data;
                switch (reader.Type)
                {
                    case Xlsb.Brt.RowHdr:
                        row = data.I32();
                        break;
                    case Xlsb.Brt.FmlaString or Xlsb.Brt.FmlaNum or Xlsb.Brt.FmlaBool or Xlsb.Brt.FmlaError:
                        {
                            var column = data.I32();
                            data.Skip(4);
                            if (reader.Type == Xlsb.Brt.FmlaString)
                                data.Text();
                            else
                                data.Skip(reader.Type == Xlsb.Brt.FmlaNum ? 8 : 1);
                            data.Skip(2);
                            Take(ref data, TokenPlace.Cell, row, column);
                            break;
                        }
                    case Xlsb.Brt.ArrFmla or Xlsb.Brt.ShrFmla:
                        {
                            var top = data.I32();
                            data.Skip(4);
                            var column = data.I32();
                            data.Skip(reader.Type == Xlsb.Brt.ArrFmla ? 5 : 4);
                            Take(ref data, reader.Type == Xlsb.Brt.ArrFmla ? TokenPlace.Array : TokenPlace.Shared, top, column);
                            break;
                        }
                    case Xlsb.Brt.BeginConditionalFormatting:
                        data.Skip(8);
                        first = Corner(ref data);
                        break;
                    case Xlsb.Brt.BeginCFRule:
                        {
                            data.Skip(4);
                            // Excel makes the formula of a rule about dates itself, and takes it as an ordinary cell's.
                            var place = data.I32() is >= 15 and <= 24 ? TokenPlace.Validation : TokenPlace.Rule;
                            data.Skip(22);
                            var written = Convert.ToInt32(data.U32() != 0) + Convert.ToInt32(data.U32() != 0) + Convert.ToInt32(data.U32() != 0);
                            data.NullableText();
                            for (; written > 0; written--)
                                Take(ref data, place, first.Row, first.Column);
                            break;
                        }
                    case Xlsb.Brt.CFVO:
                        data.Skip(24);
                        Take(ref data, TokenPlace.Value, first.Row, first.Column);
                        break;
                    case Xlsb.Brt.DVal:
                        {
                            var kind = data.U32() & 15;
                            var (r, c) = Corner(ref data);
                            for (var i = 0; i < 4; i++)
                                data.NullableText();
                            Take(ref data, kind == 3 ? TokenPlace.List : TokenPlace.Validation, r, c);
                            Take(ref data, TokenPlace.Validation, r, c);
                            break;
                        }
                }
            }

            // The first row and the first column of some areas, which the references of a rule count from.
            static (int Row, int Column) Corner(ref Xlsb.Fields data)
            {
                var areas = data.Count(16);
                var (row, column) = areas > 0 ? (int.MaxValue, int.MaxValue) : (0, 0);
                for (; areas > 0; areas--)
                {
                    row = Math.Min(row, data.I32());
                    data.Skip(4);
                    column = Math.Min(column, data.I32());
                    data.Skip(4);
                }
                return (row, column);
            }

            void Take(ref Xlsb.Fields data, TokenPlace place, int r, int c)
            {
                // The records of rules end where they have no formula more.
                if (data.Left < 4)
                    return;
                var tokens = data.Bytes(data.Count()).ToArray();
                var extra = data.Left < 4 ? [] : data.Bytes(data.Count()).ToArray();
                if (tokens.Length == 0 || tokens.Length == 5 && tokens[0] is 0x01 or 0x02)
                    return;
                Add($"{book.Sheets[index]}!{new CellRef(r, c)}", place, index, r, c, tokens, extra, place is TokenPlace.Cell or TokenPlace.Array ? Xlsb.FormulaPlace.Cell : Xlsb.FormulaPlace.Shared);
            }
        }
        var main = new Xlsb.RecordReader(package.ReadBytes(workbook));
        while (main.Read())
        {
            if (main.Type != Xlsb.Brt.Name)
                continue;
            var data = main.Data;
            data.Skip(5);
            var scope = data.I32();
            var name = data.Text();
            var tokens = data.Bytes(data.Count()).ToArray();
            var extra = data.Bytes(data.Count()).ToArray();
            if (tokens.Length > 0 && !name.StartsWith("_xl", StringComparison.OrdinalIgnoreCase) || name.StartsWith("_xlnm", StringComparison.OrdinalIgnoreCase))
                Add("name " + name, TokenPlace.Name, scope, 0, 0, tokens, extra, Xlsb.FormulaPlace.Name);
        }
        return (names, formulas);

        void Add(string where, TokenPlace place, int sheet, int row, int column, byte[] tokens, byte[] extra, Xlsb.FormulaPlace kind)
        {
            Node? root = null;
            string? problem = null;
            try
            {
                book.Sheet = sheet;
                var text = Xlsb.FormulaReader.Read(tokens, extra, book, row, column, kind);
                root = FormulaParser.TryParse(text, row, column)?.Root;
                if (root == null)
                    problem = "no formula of the engine's";
            }
            catch (InvalidDataException e)
            {
                problem = e.Message;
            }
            formulas.Add(new Written(where, place, sheet, row, column, tokens, extra, root, problem));
        }
    }

    internal static (FileNames Names, List<Written> Formulas) ReadXls(byte[] bytes)
    {
        var book = Biff.XlsFile.Read(bytes, null);
        if (book.Version < 0x0600)
            throw new NotSupportedException("an older format");
        var names = new FileNames { Sheets = [.. book.Sheets.Select(s => s.Name)] };
        var number = 0;
        foreach (var link in book.SupBooks)
        {
            names.Links.Add(new FileNames.Link
            {
                Kind = link.Kind switch { 1 => FileNames.Kind.Own, 2 => FileNames.Kind.AddIn, _ => FileNames.Kind.Other },
                Number = link.Kind == 0 ? ++number : 0, Sheets = link.Sheets, Names = [.. link.Names.Select(n => (n.Name, n.Sheet - 1))],
            });
        }
        names.Places.AddRange(book.ExternSheets);
        names.Names.AddRange(book.Names.Select(n => (n.Name, n.Sheet - 1)));
        var decoder = new Biff.FormulaDecoder(book, i => names.Links[i].Number);
        var formulas = new List<Written>();
        for (var i = 0; i < book.Sheets.Count; i++)
        {
            var sheet = book.Sheets[i];
            foreach (var cell in sheet.Cells)
            {
                if (cell.Formula is { Parsed: { } parsed })
                    Add($"{sheet.Name}!{new CellRef(cell.Row, cell.Column)}", TokenPlace.Cell, i, cell.Row, cell.Column, parsed, Biff.FormulaPlace.Cell);
            }
            foreach (var shared in sheet.SharedFormulas)
                Add($"{sheet.Name}!{new CellRef(shared.Row1, shared.Column1)}", TokenPlace.Shared, i, shared.Row1, shared.Column1, shared.Parsed, Biff.FormulaPlace.Shared);
            foreach (var array in sheet.ArrayFormulas)
                Add($"{sheet.Name}!{new CellRef(array.Row1, array.Column1)}", TokenPlace.Array, i, array.Row1, array.Column1, array.Parsed, Biff.FormulaPlace.Cell);
            foreach (var format in sheet.ConditionalFormats)
            {
                if (format.Ranges.Count == 0)
                    continue;
                var (r, c, _, _) = format.Ranges[0];
                foreach (var rule in format.Rules)
                {
                    // The formulas Excel makes itself: of the highest values, of duplicates and of dates.
                    var place = rule.Template is 5 or 7 or >= 15 and <= 24 or 27 ? TokenPlace.Validation : TokenPlace.Rule;
                    foreach (var (formula, at) in new[] { (rule.Formula1, place), (rule.Formula2, place) }.Concat(rule.Values.Select(v => (v.Formula, TokenPlace.Value))))
                    {
                        if (formula is { Tokens.Length: > 0 })
                            Add($"{sheet.Name}!{new CellRef(r, c)}", at, i, r, c, formula, Biff.FormulaPlace.Range);
                    }
                }
            }
            foreach (var validation in sheet.Validations)
            {
                if (validation.Ranges.Count == 0)
                    continue;
                var (r, c, _, _) = validation.Ranges[0];
                var list = (validation.Flags & 15) == 3;
                if (validation.Formula1 is { Tokens.Length: > 0 } one && !(list && one.Tokens[0] == 0x17))
                    Add($"{sheet.Name}!{new CellRef(r, c)}", list ? TokenPlace.List : TokenPlace.Validation, i, r, c, one, Biff.FormulaPlace.Range);
                if (validation.Formula2 is { Tokens.Length: > 0 } two)
                    Add($"{sheet.Name}!{new CellRef(r, c)}", TokenPlace.Validation, i, r, c, two, Biff.FormulaPlace.Range);
            }
        }
        foreach (var name in book.Names)
        {
            if (name.Formula.Tokens.Length > 0 && !name.Name.StartsWith("_xl", StringComparison.OrdinalIgnoreCase))
                Add("name " + name.Name, TokenPlace.Name, name.Sheet - 1, 0, 0, name.Formula, Biff.FormulaPlace.Name);
        }
        return (names, formulas);

        void Add(string where, TokenPlace place, int sheet, int row, int column, Biff.XlsFormula formula, Biff.FormulaPlace kind)
        {
            Node? root = null;
            string? problem = null;
            try
            {
                root = decoder.Parse(formula, kind, sheet, row, column);
                if (root == null)
                    return;
            }
            catch (FormatException e)
            {
                problem = e.Message;
            }
            formulas.Add(new Written(where, place, sheet, row, column, formula.Tokens, formula.Extra, root, problem));
        }
    }

    /// <summary>The tables of a file that is there: what a formula names is looked up in them, and nothing is added.</summary>
    sealed class KnownTables(FileNames names, Workbook model) : TokenTables
    {
        public int Current = -1;

        int Own => names.Links.FindIndex(l => l.Kind == FileNames.Kind.Own);

        int Place(int link, int first, int last) => names.Places.IndexOf((link, first, last)) is >= 0 and var i ? i : 0xFFFF;

        int Index(string name) => names.Sheets.FindIndex(s => s.Equals(name, StringComparison.OrdinalIgnoreCase));

        public override int Sheet(Worksheet sheet) => Index(sheet.Name) is var i ? Place(Own, i, i) : 0;
        public override int OwnSheet => Place(Own, Current, Current);
        public override int LostSheet => Place(Own, -1, -1);

        int Link(SheetPrefix prefix) => prefix.Book is null or "0" ? Own : names.Links.FindIndex(l => l.Kind == FileNames.Kind.Other && l.Number.ToString() == prefix.Book);

        public override int Sheets(SheetPrefix prefix)
        {
            var link = Link(prefix);
            var sheets = link == Own ? names.Sheets : names.Links[link].Sheets;
            var first = sheets.FindIndex(s => s.Equals(prefix.First, StringComparison.OrdinalIgnoreCase));
            var last = prefix.Last == null ? first : sheets.FindIndex(s => s.Equals(prefix.Last, StringComparison.OrdinalIgnoreCase));
            return first < 0 || last < 0 ? -1 : Place(link, Math.Min(first, last), Math.Max(first, last));
        }

        int Find(string name, int scope) => names.Names.FindIndex(n => n.Scope == scope && n.Name.Equals(name, StringComparison.OrdinalIgnoreCase)) + 1;

        public override int Name(string name, bool called) => Find(name, Current) is > 0 and var own ? own : Find(name, -1);

        public override (int Sheets, int Name) Name(SheetPrefix prefix, string name, bool called)
        {
            var link = Link(prefix);
            if (link == Own)
                return (Place(link, -2, -2), prefix.First == null ? Find(name, -1) : Find(name, Index(prefix.First)) is > 0 and var i ? i : Find(name, -1));
            var sheet = prefix.First == null ? -1 : names.Links[link].Sheets.FindIndex(s => s.Equals(prefix.First, StringComparison.OrdinalIgnoreCase));
            return (Place(link, -2, -2), names.Links[link].Names.FindIndex(n => n.Sheet == sheet && n.Name.Equals(name, StringComparison.OrdinalIgnoreCase)) + 1);
        }

        public override (int Sheets, int Name) AddIn(string function)
        {
            var link = names.Links.FindIndex(l => l.Kind == FileNames.Kind.AddIn);
            if (link < 0)
                return (0xFFFF, 0);
            // This Excel writes the names of the add-in's functions in German.
            var index = names.Links[link].Names.FindIndex(n => n.Name.Equals(function, StringComparison.OrdinalIgnoreCase) || Culture.DeDE.EnglishFunction(n.Name).Equals(function, StringComparison.OrdinalIgnoreCase));
            return (Place(link, -2, -2), index + 1);
        }

        public override Table? Table(string? name, int row, int column) => name != null ? model.Tables[name] : model.Tables.At(model.Sheets[Current], row, column);
        public override uint Number(Table table) => table.Number;
        public override bool Several(Node part, int row, int column) => Current >= 0 && model.Calculator.MayBeSeveral(part, model.Sheets[Current], row, column);
        public override bool MakesFunction(string name) => false;
    }
}
