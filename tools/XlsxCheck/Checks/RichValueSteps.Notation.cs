using FreeSlate;
using FreeSlate.Xlsx;

namespace XlsxCheck.Checks;

// Fields in formulas given by a program and with cells named by numbers: what Excel answers stands in questions/r1c1/fields.tsv,
// here is what those questions cannot ask, the fields being there and drafts of formulas.
sealed partial class RichValueSteps
{
    void Noted()
    {
        using var book = Workbook.Create("Sheet1");
        var sheet = book.Sheets[0];
        sheet["A1"] = berlin;
        sheet["A2"] = paris;
        string Value(string cell)
        {
            book.Calculate();
            return sheet.Text(cell);
        }

        // Range.Formula takes the dot as a user does.
        sheet.SetFormula("C1", "=A1.Population");
        Is("a program's formula", "=_FV(A1,\"Population\") 3600000", $"{sheet.Formula("C1")} {Value("C1")}");
        sheet.SetFormula("C1", "=SUM(A1:A2.Population)*1.5");
        Is("on several cells, one value is taken", "=SUM(_FV(A1:A2,\"Population\"))*1.5 5400000", $"{sheet.Formula("C1")} {Value("C1")}");
        sheet.SetDynamicFormula("C1", "=SUM(A1:A2.Population)");
        Is("on all of them", "5700000", Value("C1"));
        sheet.SetArrayFormula("D1:D2", "=A1:A2.[Name]");
        Is("as an array", "=_FV(A1:A2,\"Name\",TRUE) Berlin Paris", $"{sheet.Formula("D1")} {Value("D1")} {Value("D2")}");
        sheet.SetFormula("C1", "=A1.Mayor.Age+STDEV.P(1,3)");
        Is("beside a function with a point", "=_FV(_FV(A1,\"Mayor\"),\"Age\")+_xlfn.STDEV.P(1,3) 62", $"{sheet.Formula("C1")} {Value("C1")}");
        sheet.SetFormula("C1", "=RC[-2].Population", ReferenceStyle.R1C1);
        Is("by numbers", "=_FV(A1,\"Population\") 3600000", $"{sheet.Formula("C1")} {Value("C1")}");
        sheet.SetFormula("C1", "=RC[-2].Population");
        Is("by numbers where A1 is asked for", "=_FV(A1,\"Population\")", sheet.Formula("C1"));
        book.Names.Set("Q1.Sales", "=7");
        sheet.SetFormula("C1", "=Q1.Sales");
        Is("a name of the workbook is the name", "=Q1.Sales 7", $"{sheet.Formula("C1")} {Value("C1")}");
        sheet.Enter("C1", "=Q1.Sales*2");
        Is("typed too", "=Q1.Sales*2 14", $"{sheet.Formula("C1")} {Value("C1")}");
        book.Names.Set("Census", "=Sheet1!$A$1.Population");
        sheet.SetFormula("C1", "=Census");
        Is("a name's formula", "=_FV(Sheet1!$A$1,\"Population\") 3600000", $"{book.Names["Census"]!.Formula} {Value("C1")}");
        Refused<FormatException>("a field is no reference", () => sheet.SetFormula("C1", "=ROW(R1C1.Name)", ReferenceStyle.R1C1));

        // As the workbook shows cells by numbers.
        book.ReferenceStyle = ReferenceStyle.R1C1;
        sheet.Enter("C1", "=RC[-2].Mayor.[Age]");
        Is("typed by numbers", "=_FV(_FV(A1,\"Mayor\"),\"Age\",TRUE) =RC[-2].Mayor.[Age] 61", $"{sheet.Formula("C1")} {sheet.EntryText("C1")} {Value("C1")}");
        sheet.Enter("C1", "=R1C1:R2C1.Name");
        Is("of several cells", "=R1C1:R2C1.Name Berlin", $"{sheet.EntryText("C1")} {Value("C1")}");
        string Offered(string text) => string.Join(' ', sheet.Draft("C1", text).Suggest(text.Length).Where(s => s.Kind == SuggestionKind.Field).Select(s => s.Text));
        Is("the fields of a cell by numbers", "Name Population", Offered("=R2C1."));
        Is("of one at a distance", "Population", Offered("=RC[-2].po"));
        Is("of what a field holds", "Name Age", Offered("=RC[-2].Mayor."));
        Is("of several cells", "Population", Offered("=SUM(R1C1:R2C1.po"));
        Is("of a column", "Population", Offered("=SUM(C1.po"));
        Is("the cell itself names none", "", Offered("=RC."));
        var draft = sheet.Draft("C1", "=RC[-2].off");
        Is("completed", "=RC[-2].[Off the card]", draft.Complete(11, draft.Suggest(11).First(s => s.Kind == SuggestionKind.Field), out _).Text);
        Is("its cells", "Sheet1!A1", string.Join(' ', sheet.Draft("C1", "=RC[-2].Population").Tokens.Where(t => t.Range != null).Select(t => t.Range!.ToString())));
        book.Culture = Culture.DeDE;
        sheet.Enter("C1", "=ZS(-2).Population");
        Is("in German", "=_FV(A1,\"Population\") =ZS(-2).Population", $"{sheet.Formula("C1")} {sheet.EntryText("C1")}");
        Is("offered in German", "Population", Offered("=ZS(-2).po"));
        (book.Culture, book.ReferenceStyle) = (Culture.EnUS, ReferenceStyle.A1);
        Is("converted", "=RC[-2].Population =$A$1.[Name]", $"{sheet.ConvertFormula("=A1.Population", ReferenceStyle.A1, ReferenceStyle.R1C1, CellRef.Parse("C1"))} {sheet.ConvertFormula("=R1C1.[Name]", ReferenceStyle.R1C1, ReferenceStyle.A1)}");

        // No entity is an error to Excel's checks, though #VALUE! stands for it in files; one without the field is.
        foreach (var (cell, formula) in new[] { ("F1", "=A1"), ("F2", "=A1.Population"), ("F3", "=A1.Nothing"), ("F4", "=A1.Fault"), ("F5", "=A1+1"), ("G1", "=@A1:A2") })
            sheet.Enter(cell, formula);
        book.Calculate();
        Is("the marks of errors", "F3 F4 F5", string.Join(' ', sheet.ErrorMarks(RangeRef.Parse("F1:G6")).Select(f => f.Cell.ToString())));

        // Worked out step by step; the texts are the ones cells show.
        sheet.SetFormula("G1", "=A1.Population*2");
        var steps = sheet.EvaluateSteps("G1");
        var texts = new List<string>();
        for (; !steps.IsDone && texts.Count < 9; steps.Evaluate())
            texts.Add(steps.Text);
        texts.Add(steps.Text);
        Is("step by step", "=A1.Population*2 -> =Berlin.Population*2 -> =3600000*2 -> 7200000", string.Join(" -> ", texts));
    }
}
