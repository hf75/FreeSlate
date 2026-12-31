using XlsxCheck;
using XlsxCheck.Checks;
using XlsxCheck.Excel;

// What goes wrong where changes are carried into a file of another format is thrown here, not passed over.
FreeSlate.Odf.OdfMerge.Strict = true;
var command = args.FirstOrDefault() ?? "help";
var rest = args.Skip(1).ToList();
var filters = rest.Where(a => !a.StartsWith("--", StringComparison.Ordinal)).ToList();
switch (command)
{
    case "fetch" when rest.Contains("--xls"):
        ExternalWorkbooks.Fetch(filters, [".xls"], Repo.ExternalXls);
        return 0;
    case "fetch" when rest.Contains("--xlsb"):
        ExternalWorkbooks.Fetch(filters, [".xlsb"], Repo.ExternalXlsb);
        return 0;
    case "fetch" when rest.Contains("--ods"):
        ExternalWorkbooks.Fetch(filters, Repo.OdsExtensions, Repo.ExternalOds);
        return 0;
    case "fetch":
        ExternalWorkbooks.Fetch(filters);
        return 0;
    case "xlsb" when filters.FirstOrDefault() == "choose":
        return XlsbBooks.Choose();
    case "xlsb" when filters.FirstOrDefault() == "dump" && filters.Count >= 2:
        return XlsbDump.Run(filters[1], filters.ElementAtOrDefault(2),
            rest.FirstOrDefault(a => a.StartsWith("--bytes=", StringComparison.Ordinal)) is { } count ? int.Parse(count[8..], System.Globalization.CultureInfo.InvariantCulture) : 48);
    case "xlsb" when filters.FirstOrDefault() == "truth" && OperatingSystem.IsWindows():
        return XlsbTruth.Run(filters.Skip(1).ToList(), rest.Contains("--redo"));
    case "xlsb" when filters.FirstOrDefault() == "read":
        return XlsbCheck.Read(filters.Skip(1).ToList(), rest.Contains("--verbose"));
    case "xlsb":
        return XlsbCheck.Read(filters, rest.Contains("--verbose"));
    case "small":
        return SmallCheck.Run(filters);
    case "read":
        return ReadCheck.Run(Repo.Selected(filters), rest.Contains("--verbose"));
    case "formulas":
        return FormulaCheck.Run(Repo.Selected(filters), rest.Contains("--verbose"));
    case "roundtrip":
        return RoundtripCheck.Run(Repo.Selected(filters), rest.Contains("--verbose"));
    case "usage":
        return UsageCheck.Run(Repo.Selected(filters));
    case "calc":
        return CalcCheck.Run(Repo.Selected(filters), rest.Contains("--verbose"), rest.Contains("--list"));
    case "functions":
        return FunctionsCheck.Run(filters, rest.Contains("--verbose"), rest.Contains("--list"), rest.Contains("--shown"));
    case "formats":
        return FormatsCheck.Run(filters, rest.Contains("--verbose"), rest.Contains("--gdi") && OperatingSystem.IsWindows() ? new GdiMeasurer() : null, rest.Contains("--known"));
    case "typed":
        return TypedCheck.Run(filters.FirstOrDefault(), rest.Contains("--verbose"));
    case "entered":
        return EnteredCheck.Run(filters.FirstOrDefault(), rest.Contains("--verbose"));
    case "edited":
        return EditedCheck.Run(filters, rest.Contains("--verbose"), rest.Contains("--open"), rest.Contains("--keep"));
    case "drafts":
        return DraftCheck.Run(Repo.Selected(filters), rest.Contains("--verbose"));
    case "undo":
        return UndoCheck.Run(filters, rest.Contains("--verbose"));
    case "recalc":
        return RecalcCheck.Run(Repo.Selected(filters), rest.Contains("--verbose"),
            rest.FirstOrDefault(a => a.StartsWith("--changes=", StringComparison.Ordinal)) is { } changes ? int.Parse(changes["--changes=".Length..], System.Globalization.CultureInfo.InvariantCulture) : 12);
    case "shown":
        return ShownCheck.Run(Repo.Selected(filters), rest.Contains("--verbose"), rest.Contains("--gdi") && OperatingSystem.IsWindows() ? new GdiMeasurer() : null);
    case "fitted":
        return FittedCheck.Run(Repo.Selected(filters), rest.Contains("--verbose"));
    case "rewrite" when filters.Count == 2:
        {
            // One workbook with every sheet written anew, for a look at what the engine writes.
            var name = Repo.Selected([filters[0]]).FirstOrDefault() ?? throw new FileNotFoundException(filters[0]);
            using var book = FreeSlate.Workbook.Open(Repo.File(name), Repo.Password(name));
            book.TouchAll();
            book.Save(filters[1]);
            Console.WriteLine($"{name} -> {filters[1]}");
            return 0;
        }
    case "list":
        foreach (var group in Repo.Selected(filters).GroupBy(n => n.StartsWith("external/", StringComparison.Ordinal) ? n.Split('/')[1] : "corpus"))
            Console.WriteLine($"  {group.Key,-14} {group.Count(),5}");
        return 0;
    case "truth" when OperatingSystem.IsWindows():
        return Truth.Run(Repo.Selected(filters), rest.Contains("--redo"));
    case "ask" when OperatingSystem.IsWindows():
        Truth.Still = rest.Contains("--still");
        return Truth.Ask(filters);
    case "rewritten" when OperatingSystem.IsWindows():
        return Truth.Rewritten(Repo.Selected(filters), rest.Contains("--redo"), rest.Contains("--verbose"));
    case "oracle" when OperatingSystem.IsWindows():
        return Oracle.Run(filters, rest.Contains("--redo"));
    case "prefixes" when OperatingSystem.IsWindows():
        return Prefixes.Run(filters.FirstOrDefault());
    case "entries" when OperatingSystem.IsWindows():
        return Entries.Run(filters.FirstOrDefault());
    case "csv":
        return CsvCheck.Run(rest.Contains("--verbose"));
    case "ods" when filters.FirstOrDefault() == "choose":
        return OdsBooks.Choose();
    case "ods" when filters.FirstOrDefault() == "truth" && OperatingSystem.IsWindows():
        return OdsTruth.Run(filters.Skip(1).ToList(), rest.Contains("--redo"));
    case "ods" when filters.FirstOrDefault() == "write":
        return OdsCheck.Write(filters.Skip(1).ToList(), rest.Contains("--verbose"), rest.Contains("--excel") && OperatingSystem.IsWindows(), rest.Contains("--redo"));
    case "ods" when filters.FirstOrDefault() == "convert" && filters.Count == 3:
        return OdsCheck.Convert(filters[1], filters[2]);
    case "ods" when filters.FirstOrDefault() == "read":
        return OdsCheck.Read(filters.Skip(1).ToList(), rest.Contains("--verbose"));
    case "ods":
        return OdsCheck.Read(filters, rest.Contains("--verbose")) | OdsCheck.Write(filters, rest.Contains("--verbose"), false, false);
    case "csvtruth" when OperatingSystem.IsWindows():
        return CsvTruth.Run(rest.Contains("--redo"));
    case "xlschoose":
        return XlsxCheck.Xls.XlsChoice.Choose();
    case "xls":
        return XlsxCheck.Xls.XlsCheck.Run(filters, rest.Contains("--verbose") || rest.Contains("--wide"), rest.Contains("--wide"));
    case "xlsconvert" when filters.Count == 2:
        File.WriteAllBytes(filters[1], FreeSlate.Xlsx.Xls.XlsxParts.Write(FreeSlate.Xlsx.Xls.XlsFile.Read(File.ReadAllBytes(filters[0]), null)));
        return 0;
    case "xlsdump" when filters.Count >= 1:
        return XlsxCheck.Xls.XlsDump.Run(filters[0], filters.Skip(1).ToList());
    case "xlsshapes" when filters.Count == 1:
        return XlsxCheck.Xls.XlsDump.Shapes(filters[0], rest.Contains("--notes"));
    case "xlstruth" when OperatingSystem.IsWindows():
        return XlsxCheck.Xls.XlsTruth.Run(filters, rest.Contains("--redo"), !rest.Contains("--corpus"), !rest.Contains("--projects"));
    case "edits" when rest.Contains("--list"):
        return XlsxCheck.Edits.EditCases.List(filters);
    case "edits" when rest.FirstOrDefault(a => a.StartsWith("--books=", StringComparison.Ordinal)) is { } books:
        return XlsxCheck.Edits.EditCases.Write(filters, books["--books=".Length..]);
    case "edits" when OperatingSystem.IsWindows():
        return XlsxCheck.Excel.Edits.Run(filters, rest.Contains("--verbose"));
    case "make" when OperatingSystem.IsWindows():
        return XlsxCheck.Make.MakeExcel.Run(filters, rest.Contains("--redo"));
    case "reopened" when OperatingSystem.IsWindows():
        return XlsxCheck.Make.MakeExcel.Reopen(filters, rest.Contains("--verbose"));
    case "made":
        return XlsxCheck.Make.MakeCheck.Run(filters, rest.Contains("--verbose"), rest.FirstOrDefault(r => r.StartsWith("--keep=", StringComparison.Ordinal))?["--keep=".Length..]);
    case "print-reference" when OperatingSystem.IsWindows():
        return XlsxCheck.Print.PrintReference.Run(Repo.Selected(filters.Count > 0 ? filters : [XlsxCheck.Print.PrintCheck.Probes]), rest.Contains("--redo"));
    case "print":
        return XlsxCheck.Print.PrintCheck.Run(Repo.Selected(filters.Count > 0 ? filters : [XlsxCheck.Print.PrintCheck.Probes]), rest.Contains("--list"), rest.Contains("--keep"));
    case "view-reference" when OperatingSystem.IsWindows():
        return XlsxCheck.View.ViewReference.Run(Repo.Selected(filters.Count > 0 ? filters : [.. XlsxCheck.View.ViewCheck.Probes]), rest.Contains("--redo"), rest.Contains("--unpainted"));
    case "view":
        return XlsxCheck.View.ViewCheck.Run(Repo.Selected(filters.Count > 0 ? filters : [.. XlsxCheck.View.ViewCheck.Probes]), rest.Contains("--list"), rest.Contains("--keep"));
    case "pivottruth" when OperatingSystem.IsWindows():
        return PivotTruth.Run(filters, rest.Contains("--redo"));
    case "pivot":
        return PivotCheck.Run(filters, rest.Contains("--verbose"), rest.Contains("--list"));
    case "truth" or "ask" or "rewritten" or "oracle" or "prefixes" or "entries" or "csvtruth" or "edits" or "print-reference" or "view-reference" or "xlstruth" or "pivottruth" or "make":
        Console.Error.WriteLine($"'{command}' needs Excel and therefore Windows.");
        return 1;
    case var name when Extensions.Commands.FirstOrDefault(c => c.Name == name) is { } more:
        return more.Run(filters, rest.Where(a => a.StartsWith("--", StringComparison.Ordinal)).ToList());
    default:
        Console.WriteLine("""
            XlsxCheck: checks the workbook engine against Excel.

              fetch [source…]  download other projects' test workbooks to spec/downloads/testbooks; --xls their
                               Excel 97-2003 workbooks to spec/downloads/testbooks-xls, --xlsb their binary workbooks to
                               spec/downloads/testbooks-xlsb, --ods their OpenDocument spreadsheets to
                               spec/downloads/testbooks-ods
              ods [filter…]    OpenDocument spreadsheets: read and write, as below, without Excel
              ods choose       choose the corpus workbooks Excel saves as .ods (questions/ods)
              ods truth [filter…]  have Excel save the chosen workbooks as .ods and that as .xlsx again, and the
                               projects' .ods as .xlsx (artifacts/xlsx/formats/ods); --redo makes them again
              ods read [filter…]  open each .ods with the engine and hold it against Excel's .xlsx of it
              ods write [filter…]  save the chosen workbooks as .ods with the engine; --excel has Excel open each
              ods convert in.ods out.xlsx  write the package the engine makes of an .ods file
              xlsb [filter…]   the same as xlsb read
              xlsb choose      choose the corpus workbooks Excel saves as .xlsb (questions/xlsb/books.txt)
              xlsb truth [filter…]  have Excel save the chosen workbooks as .xlsb and that as .xlsx again, and the
                               projects' .xlsb as .xlsx (artifacts/xlsx/formats/xlsb); --redo makes them again
              xlsb read [filter…]  open each .xlsb with the engine and hold it against the engine's reading of the
                               .xlsx Excel made of it
              xlsb dump file [part]  list the records of a binary workbook's parts; --bytes=N shows N bytes of each
              read [filter…]   read each workbook with the engine and hold its cells against Excel's answers
              formulas [filter…]  read every formula into its parts, write it again and hold it against Excel's text
              roundtrip [filter…]  save each workbook untouched and with every sheet written anew, and read the results back
              usage [filter…]  count the functions and other parts the formulas are made of
              functions [file|folder…]  put the questions of question files to the engine and hold its results against
                               Excel's answers (all of tests/corpus/xlsx/questions without arguments); --list names what differs,
                               --shown the formulas the engine shows otherwise than Excel
              calc [filter…]   calculate every formula, alone and with the workbook as a whole, and hold the results
                               against the values Excel's own calculation gave; --list names what differs
              formats [file|folder…]  put the questions about number formats to the engine and hold what it shows
                               against Excel's answers next to them (tests/corpus/xlsx/questions/formats); --gdi measures the
                               texts' widths with Windows in place of the engine's own reading of the fonts; differences
                               listed in known.tsv next to the questions are counted apart, --known writes that list anew
              shown [filter…]  hold the text every cell shows (value, number format, the column's width) against the text
                               Excel showed, in the language of the Excel that answered; --gdi as for formats
              fitted [filter…]  fit every row and column to its contents and hold the heights and widths against those
                               Excel wrote into its own workbooks; --verbose lists the differences
              rewritten [filter…]  write each workbook anew and ask Excel about the result: it has to say what it said
                               about the original; --redo asks again where it was asked before
              rewrite name file    save one workbook with every sheet written anew
              list [filter…]   count the workbooks by source
              ask file…        ask Excel about any workbook and print what it says, cell by cell (--still: without calculating)
              oracle file|folder|=formula…  put the questions of files to Excel and keep its answers next to them
                               (tests/corpus/xlsx/questions/README.md); a formula is answered on the spot; --redo asks again
              prefixes [file]  ask Excel how files keep each function and some typed formulas (questions/stored.tsv)
              typed [file]     hold the engine against how Excel keeps typed formulas (questions/stored.tsv)
              entries [file]   ask Excel what becomes of texts typed into cells, number formats with them (questions/entries.tsv)
              entered [file]   hold the engine against what Excel makes of typed texts (questions/entries.tsv)
              edits [filter…]  ask Excel to edit workbooks (rows, columns, cells, sheets, ranges) and keep what changed
                               (questions/edits.tsv): small workbooks of our own and a choice of the corpus
                               --books=folder only writes the workbooks there, --list only lists the edits
              edited [filter…] make the same edits with the engine and hold what changed against Excel's answers;
                               --open has Excel open the engine's results and read the changed formulas from them
              make [filter…]   have Excel do what the scripts of questions/make say (formats, charts, page setup, …)
                               and keep what its files say afterwards; --redo asks again
              made [filter…]   do the same with the engine and hold it against Excel's answers; --keep=folder keeps the files
              reopened [filter…]  have Excel open the engine's results and save them, which have to say the same
              undo [filter…]   take back every edit, script and question, step by step, and do it again: the workbook has
                               to be the same each time
              recalc [filter…]  change cells of each workbook and calculate what depends on them, which has to give what
                               calculating everything gives; --changes=N cells of each
              drafts [filter…]  read every formula as it is typed, sign by sign, for coloring, suggestions and F4
              csv              read texts and write sheets as text, held against Excel's answers (tests/corpus/xlsx/csv)
              csvtruth         ask Excel for these answers; --redo again
              small            what needs no answers of Excel: passwords, kinds of files, comments, texts in several
                               fonts, copying as text, choices of a list, pages, parts, speed in long lists
              pivot [part] [filter…]  hold the engine's pivot tables against Excel's (model, layout, refresh, api,
                               getpivotdata; all parts without one): tests/corpus/xlsx/questions/pivot
              pivottruth own|corpus|saved [filter…]  ask Excel to make, refresh and open pivot tables (--redo)
              truth [filter…]  ask Excel about each workbook (cells, formulas, shown texts, names) and keep its answers
                               in artifacts/xlsx/<name>/truth.json.gz; --redo asks again where answers are there
              print-reference [filter…]  have Excel export each workbook as PDF (tests/corpus/xlsx/print without
                               arguments) and keep it with the page breaks and sizes Excel laid out in
                               artifacts/xlsx/<name>/print; --redo exports again
              print [filter…]  print each workbook with the engine and hold its pages against Excel's PDF: page count,
                               sizes and pixels (Fidelity's score at 144 dpi); --list names the pages below 0.98, --keep
                               keeps the page images; tools/XlsxCheck/Print/regression.tsv holds the numbers to keep
              view-reference [filter…]  take pictures of the sheets in Excel's window (beside the screens), at 100, 75,
                               130 and 200 percent (artifacts/xlsx/<name>/view); --redo takes them again, --unpainted those
                               in which the window had not drawn its cells
              view [filter…]   paint each sheet's window with the engine and hold it against Excel's pictures: what lies on
                               other pixels; --list names the places, --keep keeps our pictures next to Excel's
              xls [filter…]    open each .xls Excel made (xlstruth) and the projects' .xls files with the engine and hold
                               them against Excel's .xlsx of the same files; --verbose lists the differences
              xlsconvert in.xls out.xlsx  write the package the engine makes of an .xls file
              xlschoose        choose the corpus workbooks the checks of Excel 97-2003 workbooks use (questions/xls/chosen.tsv)
              xlstruth [filter…]  have Excel save the chosen workbooks as .xls and those again as .xlsx, and the
                               projects' .xls files as .xlsx (artifacts/xlsx/formats/xls); --corpus or --projects
                               only one of the two, --redo again where done before
            """);
        foreach (var more in Extensions.Commands)
            Console.WriteLine($"  {more.Name,-16} {more.Help.ReplaceLineEndings("\n").Replace("\n", "\n" + new string(' ', 19))}");
        return 0;
}
