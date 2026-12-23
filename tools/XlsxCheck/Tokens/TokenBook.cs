using System.IO.Compression;
using System.Text;
using FreeSlate.Xlsx.Formulas;

namespace XlsxCheck.Tokens;

/// <summary>
/// One question about tokens: a formula at a place of the workbook they are asked in. In a file of questions a line
/// holds the kind, the formula (\n for a line break), and Excel's tokens in .xlsb and in .xls: "=" for the same as in
/// .xlsb, "-" where Excel puts the formula somewhere else, "refused" where it does not take the file.
/// </summary>
sealed class TokenQuestion(string kind, string formula, int row)
{
    /// <summary>Questions in one workbook; the row a question stands in is given by its place in the file.</summary>
    public const int Rows = 60;

    const int FirstRow = 9;

    public readonly string Kind = kind;
    public readonly string Formula = formula;

    /// <summary>The row of the first sheet it stands in, counted from zero, in column D.</summary>
    public readonly int Row = row;

    public string? Xlsb, Xls;

    /// <summary>What can stand in one workbook together.</summary>
    public string Group => Kind.StartsWith("name", StringComparison.Ordinal) ? "name" : Kind[..2] is "cf" or "dv" ? Kind[..2] : "cell";

    public TokenPlace Place => Kind switch
    {
        "cell" => TokenPlace.Cell,
        "array" => TokenPlace.Array,
        "shared" => TokenPlace.Shared,
        "name" or "namelocal" => TokenPlace.Name,
        "dvlist" => TokenPlace.List,
        "dvcustom" or "dvwhole" => TokenPlace.Validation,
        "cfexpression" or "cfis" => TokenPlace.Rule,
        "cfvo" => TokenPlace.Value,
        _ => throw new InvalidDataException($"a question of the kind {Kind}"),
    };

    public static List<TokenQuestion> Load(string path)
    {
        var questions = new List<TokenQuestion>();
        var numbers = new Dictionary<string, int>();
        foreach (var line in File.ReadAllLines(path))
        {
            if (line.Length == 0 || line[0] == '#')
                continue;
            var fields = line.Split('\t');
            var group = new TokenQuestion(fields[0], "", 0).Group;
            var number = numbers.GetValueOrDefault(group);
            numbers[group] = number + 1;
            questions.Add(new TokenQuestion(fields[0], fields[1].Replace("\\n", "\n"), FirstRow + number % Rows)
            {
                Xlsb = fields.Length > 2 && fields[2].Length > 0 ? fields[2] : null,
                Xls = fields.Length > 3 && fields[2].Length > 0 && fields[3].Length > 0 ? fields[3] == "=" ? fields[2] : fields[3] : null,
            });
        }
        return questions;
    }

    public string Line => $"{Kind}\t{Formula.Replace("\n", "\\n")}\t{Xlsb}\t{(Xls == Xlsb ? "=" : Xls)}";
}

/// <summary>
/// The workbook questions about tokens are asked in: sheets Sheet1, Sheet2, Sheet3 and "a b"; a table Own beside the
/// questions (AA9:AC70: a, b, "c d", with a totals row), a table Tab on the second sheet (C3:E7: x, "y z", "[q]#'");
/// names of cells, a number, a text, an array, a function, a LAMBDA, one of the second sheet and one of two areas; and
/// another workbook with the sheets "Ext 1", Ext2, Ext3 and the names EN and ELocal (of Ext2).
/// </summary>
static class TokenBook
{
    const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    const string Relations = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const string Head = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>";

    static readonly string[] sheets = ["Sheet1", "Sheet2", "Sheet3", "a b"];

    static string Escaped(string text) =>
        text.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;").Replace("\n", "&#10;");

    /// <summary>The name a question about a defined name has.</summary>
    public static string NameOf(TokenQuestion question) => $"Q{question.Row:000}_";

    public static byte[] Write(IEnumerable<TokenQuestion> questions)
    {
        var (rows, rules, validations) = (new StringBuilder(), new StringBuilder(), new StringBuilder());
        var names = new List<(string Name, string Markup)>();
        Name("N1", "Sheet1!$A$1:$A$3");
        Name("Const", "3");
        Name("Text", "\"t\"");
        Name("Rel", "Sheet1!B1");
        Name("Fn", "SUM(Sheet1!$A$1:$A$3)");
        Name("Arr", "{1,2,3}");
        Name("Lam", "_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2)");
        Name("Local", "Sheet2!$B$2", 1);
        Name("Two", "Sheet1!$A$1,Sheet1!$C$1");
        rows.Append("<row r=\"1\"><c r=\"A1\"><v>1</v></c><c r=\"B1\"><v>2</v></c><c r=\"C1\"><v>3</v></c><c r=\"D1\"><v>4</v></c></row>"
            + "<row r=\"2\"><c r=\"A2\"><v>5</v></c><c r=\"B2\"><v>6</v></c><c r=\"C2\"><v>7</v></c></row>"
            + $"<row r=\"9\">{Header("AA9", "a")}{Header("AB9", "b")}{Header("AC9", "c d")}</row>");
        foreach (var question in questions.OrderBy(q => q.Row))
        {
            var (row, formula) = (question.Row + 1, Escaped(question.Formula));
            switch (question.Kind)
            {
                case "cell":
                    rows.Append($"<row r=\"{row}\"><c r=\"D{row}\"><f>{formula}</f><v>0</v></c></row>");
                    break;
                case "array":
                    rows.Append($"<row r=\"{row}\"><c r=\"D{row}\"><f t=\"array\" ref=\"D{row}\">{formula}</f><v>0</v></c></row>");
                    break;
                case "shared":
                    // Excel keeps no group of a few cells.
                    rows.Append($"<row r=\"{row}\"><c r=\"D{row}\"><f t=\"shared\" ref=\"D{row}:W{row}\" si=\"{row}\">{formula}</f><v>0</v></c>"
                        + string.Concat(Enumerable.Range('E', 'W' - 'E' + 1).Select(c => $"<c r=\"{(char)c}{row}\"><f t=\"shared\" si=\"{row}\"/><v>0</v></c>")) + "</row>");
                    break;
                case "name":
                    Name(NameOf(question), question.Formula);
                    break;
                case "namelocal":
                    Name(NameOf(question), question.Formula, 1);
                    break;
                case "cfexpression" or "cfis":
                    rules.Append($"<conditionalFormatting sqref=\"D{row}\"><cfRule type=\"{(question.Kind == "cfis" ? "cellIs" : "expression")}\" priority=\"{row}\"{(question.Kind == "cfis" ? " operator=\"equal\"" : "")}><formula>{formula}</formula></cfRule></conditionalFormatting>");
                    break;
                case "cfvo":
                    rules.Append($"<conditionalFormatting sqref=\"D{row}\"><cfRule type=\"colorScale\" priority=\"{row}\"><colorScale><cfvo type=\"formula\" val=\"{formula}\"/><cfvo type=\"max\"/><color rgb=\"FFFF0000\"/><color rgb=\"FF00FF00\"/></colorScale></cfRule></conditionalFormatting>");
                    break;
                default:
                    validations.Append($"<dataValidation type=\"{question.Kind[2..]}\" allowBlank=\"1\" sqref=\"D{row}\"><formula1>{formula}</formula1>{(question.Kind == "dvwhole" ? "<formula2>1</formula2>" : "")}</dataValidation>");
                    break;
            }
        }
        var bytes = new MemoryStream();
        using (var zip = new ZipArchive(bytes, ZipArchiveMode.Create, leaveOpen: true))
        {
            const string Kind = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
            Part("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>"
                + $"<Override PartName=\"/xl/workbook.xml\" ContentType=\"{Kind}sheet.main+xml\"/>" + string.Concat(sheets.Select((_, i) => $"<Override PartName=\"/xl/worksheets/sheet{i + 1}.xml\" ContentType=\"{Kind}worksheet+xml\"/>"))
                + $"<Override PartName=\"/xl/tables/table1.xml\" ContentType=\"{Kind}table+xml\"/><Override PartName=\"/xl/tables/table2.xml\" ContentType=\"{Kind}table+xml\"/><Override PartName=\"/xl/externalLinks/externalLink1.xml\" ContentType=\"{Kind}externalLink+xml\"/></Types>");
            Links("_rels/.rels", Link(1, "officeDocument", "xl/workbook.xml"));
            Links("xl/_rels/workbook.xml.rels", string.Concat(sheets.Select((_, i) => Link(i + 1, "worksheet", $"worksheets/sheet{i + 1}.xml"))) + Link(9, "externalLink", "externalLinks/externalLink1.xml"));
            Part("xl/workbook.xml", $"<workbook xmlns=\"{Main}\" xmlns:r=\"{Relations}\"><sheets>{string.Concat(sheets.Select((s, i) => $"<sheet name=\"{s}\" sheetId=\"{i + 1}\" r:id=\"rId{i + 1}\"/>"))}</sheets><externalReferences><externalReference r:id=\"rId9\"/></externalReferences>"
                + $"<definedNames>{string.Concat(names.OrderBy(n => n.Name, StringComparer.OrdinalIgnoreCase).Select(n => n.Markup))}</definedNames><calcPr calcId=\"191029\" calcMode=\"manual\" calcOnSave=\"0\"/></workbook>");
            Links("xl/externalLinks/_rels/externalLink1.xml.rels", Link(1, "externalLinkPath", "other.xlsx", " TargetMode=\"External\""));
            Part("xl/externalLinks/externalLink1.xml", $"<externalLink xmlns=\"{Main}\"><externalBook xmlns:r=\"{Relations}\" r:id=\"rId1\"><sheetNames><sheetName val=\"Ext 1\"/><sheetName val=\"Ext2\"/><sheetName val=\"Ext3\"/></sheetNames>"
                + "<definedNames><definedName name=\"EN\" refersTo=\"='Ext 1'!$A$1:$A$3\"/><definedName name=\"ELocal\" refersTo=\"=Ext2!$A$1\" sheetId=\"1\"/></definedNames><sheetDataSet><sheetData sheetId=\"0\"><row r=\"1\"><cell r=\"A1\"><v>1</v></cell></row></sheetData></sheetDataSet></externalBook></externalLink>");
            Part("xl/worksheets/sheet1.xml", $"<worksheet xmlns=\"{Main}\" xmlns:r=\"{Relations}\"><sheetData>{rows}</sheetData>{rules}{(validations.Length > 0 ? $"<dataValidations>{validations}</dataValidations>" : "")}<tableParts count=\"1\"><tablePart r:id=\"rId1\"/></tableParts></worksheet>");
            Links("xl/worksheets/_rels/sheet1.xml.rels", Link(1, "table", "../tables/table1.xml"));
            Part("xl/tables/table1.xml", $"<table xmlns=\"{Main}\" id=\"1\" name=\"Own\" displayName=\"Own\" ref=\"AA9:AC70\" totalsRowCount=\"1\"><tableColumns count=\"3\"><tableColumn id=\"1\" name=\"a\"/><tableColumn id=\"2\" name=\"b\"/><tableColumn id=\"3\" name=\"c d\"/></tableColumns></table>");
            Part("xl/worksheets/sheet2.xml", $"<worksheet xmlns=\"{Main}\" xmlns:r=\"{Relations}\"><sheetData><row r=\"3\">{Header("C3", "x")}{Header("D3", "y z")}{Header("E3", "[q]#'")}</row></sheetData><tableParts count=\"1\"><tablePart r:id=\"rId1\"/></tableParts></worksheet>");
            Links("xl/worksheets/_rels/sheet2.xml.rels", Link(1, "table", "../tables/table2.xml"));
            Part("xl/tables/table2.xml", $"<table xmlns=\"{Main}\" id=\"2\" name=\"Tab\" displayName=\"Tab\" ref=\"C3:E7\" totalsRowShown=\"0\"><tableColumns count=\"3\"><tableColumn id=\"1\" name=\"x\"/><tableColumn id=\"2\" name=\"y z\"/><tableColumn id=\"3\" name=\"[q]#'\"/></tableColumns></table>");
            for (var i = 3; i <= sheets.Length; i++)
                Part($"xl/worksheets/sheet{i}.xml", $"<worksheet xmlns=\"{Main}\"><sheetData/></worksheet>");

            void Part(string name, string markup)
            {
                using var writer = new StreamWriter(zip.CreateEntry(name).Open(), new UTF8Encoding(false));
                writer.Write(Head + markup);
            }

            void Links(string name, string items) => Part(name, $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">{items}</Relationships>");
        }
        return bytes.ToArray();

        static string Link(int id, string type, string target, string more = "") => $"<Relationship Id=\"rId{id}\" Type=\"{Relations}/{type}\" Target=\"{target}\"{more}/>";

        static string Header(string cell, string text) => $"<c r=\"{cell}\" t=\"inlineStr\"><is><t>{text}</t></is></c>";

        void Name(string name, string formula, int? sheet = null) =>
            names.Add((name, $"<definedName name=\"{name}\"{(sheet is { } s ? $" localSheetId=\"{s}\"" : "")}>{Escaped(formula)}</definedName>"));
    }
}
