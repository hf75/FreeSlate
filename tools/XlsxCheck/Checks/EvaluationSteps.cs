using FreeSlate;
using FreeSlate.Xlsx;

namespace XlsxCheck.Checks;

/// <summary>
/// A formula worked out step by step (Worksheet.EvaluateSteps): the texts in their order, the parts, the way into another
/// cell. Excel's dialog answers no program; what is wanted here is what Microsoft's help says of "Evaluate Formula" (the
/// part worked out next is underlined, its value takes its place, an empty cell is 0, of IF only the branch chosen is
/// worked out, "Step In" shows the formula of the cell the part names) and the order of the calculation.
/// </summary>
sealed class EvaluationSteps : SmallSteps
{
    public override string Name => "steps";

    static string Texts(FormulaEvaluation steps)
    {
        var texts = new List<string>();
        for (; !steps.IsDone && texts.Count < 50; steps.Evaluate())
            texts.Add(steps.Text[..steps.Start] + "[" + steps.Part + "]" + steps.Text[(steps.Start + steps.Length)..]);
        texts.Add(steps.Text);
        return string.Join(" -> ", texts);
    }

    public override void Run(string folder)
    {
        using var book = Workbook.Create("Data", "Two words");
        var sheet = book.Sheets[0];
        foreach (var (cell, value) in new[] { ("D2", 20), ("D3", 60), ("D4", 30), ("D5", 50), ("E2", 1), ("E3", 2), ("E4", 3), ("E5", 4) })
            sheet[cell] = value;
        sheet["A1"] = 5;
        sheet.SetFormula("A2", "=A1*3");
        sheet["A3"] = "ab\"c";
        sheet["A5"] = -2.5;
        book.Sheets[1]["B1"] = 7;
        book.Names.Set("Rate", "0.19");
        book.Names.Set("Start", "Data!$A$1");

        void Steps(string formula, string wanted, bool older = false)
        {
            if (older)
                sheet.SetFormula("H5", formula);
            else
                sheet.SetDynamicFormula("H5", formula);
            Is(formula, wanted, Texts(sheet.EvaluateSteps("H5")));
        }

        Steps("=IF(AVERAGE(D2:D5)>50,SUM(E2:E5),0)", "=IF([AVERAGE(D2:D5)]>50,SUM(E2:E5),0) -> =IF([40>50],SUM(E2:E5),0) -> =[IF(FALSE,SUM(E2:E5),0)] -> 0");
        Steps("=IF(AVERAGE(D2:D5)>30,SUM(E2:E5),0)", "=IF([AVERAGE(D2:D5)]>30,SUM(E2:E5),0) -> =IF([40>30],SUM(E2:E5),0) -> =IF(TRUE,[SUM(E2:E5)],0) -> =[IF(TRUE,10,0)] -> 10");
        Steps("=(A1+B9)*2", "=([A1]+B9)*2 -> =(5+[B9])*2 -> =[(5+0)]*2 -> =[5*2] -> 10");
        Steps("=A3&A1&\"x\"", "=[A3]&A1&\"x\" -> =\"ab\"\"c\"&[A1]&\"x\" -> =[\"ab\"\"c\"&5]&\"x\" -> =[\"ab\"\"c5\"&\"x\"] -> \"ab\"\"c5x\"");
        Steps("=IFERROR(1/0,\"none\")", "=IFERROR([1/0],\"none\") -> =[IFERROR(#DIV/0!,\"none\")] -> \"none\"");
        Steps("=CHOOSE(2,1/0,A1,1/0)", "=CHOOSE(2,1/0,[A1],1/0) -> =[CHOOSE(2,1/0,5,1/0)] -> 5");
        Steps("=SUM(OFFSET(D2,1,0,2))", "=SUM([OFFSET(D2,1,0,2)]) -> =[SUM($D$3:$D$4)] -> 90");
        Steps("=SUM(E2:E5*2)", "=SUM([E2:E5]*2) -> =SUM([{1;2;3;4}*2]) -> =[SUM({2;4;6;8})] -> 20");
        Steps("=Start*Rate", "=[Start]*Rate -> =5*[Rate] -> =[5*0.19] -> 0.95");
        Steps("='Two words'!B1+A5", "=['Two words'!B1]+A5 -> =7+[A5] -> =[7+-2.5] -> 4.5");
        Steps("=E2:E5", "=[E2:E5] -> {1;2;3;4}");
        Steps("=E1:E9*2", "=[@E1:E9]*2 -> =[4*2] -> 8", older: true);
        Steps("=ABS(SEQUENCE(3))", "=ABS(@[SEQUENCE(3)]) -> =ABS([@{1;2;3}]) -> =[ABS(1)] -> 1", older: true);
        Steps("=5", "5");
        Steps("=-A5", "=-[A5] -> =[--2.5] -> 2.5");
        Steps("=foo+1", "=[foo]+1 -> =[#NAME?+1] -> #NAME?");

        // The part's cells, and the way in and out again.
        sheet.SetFormula("H5", "=A2+A1");
        var outside = sheet.EvaluateSteps("H5");
        Is("the part's cell", "Data!A2", outside.Cells.ToString());
        Is("the part's value before it is put in", "15", outside.PartValue);
        var inside = outside.StepIn()!;
        Is("stepping in", "=[A1]*3 -> =[5*3] -> 15", Texts(inside));
        Is("the formula stays known", "=A1*3", inside.Formula);
        outside.Evaluate();
        Is("back outside", "=15+A1", outside.Text);
        var constant = outside.StepIn()!;
        Is("stepping into a constant", "5 done True", $"{constant.Text} done {constant.IsDone}");
        outside.Evaluate();
        Is("no cell to step into", null, outside.StepIn());
        outside.Evaluate();
        Is("the end", "20, 20, False", $"{outside.Text}, {outside.Value.Number}, {outside.Evaluate()}");
        Is("an empty cell", "0", sheet.EvaluateSteps("Z99").Text);

        // As the user reads formulas: the language, the way to name cells.
        book.Culture = Culture.DeDE;
        sheet.SetFormula("H5", "=IF(A5<1.5,SUM(D2:D5,E2),\"n\")");
        Is("in German", "=WENN([A5]<1,5;SUMME(D2:D5;E2);\"n\") -> =WENN([-2,5<1,5];SUMME(D2:D5;E2);\"n\") -> =WENN(WAHR;[SUMME(D2:D5;E2)];\"n\") -> =[WENN(WAHR;161;\"n\")] -> 161", Texts(sheet.EvaluateSteps("H5")));
        book.ReferenceStyle = ReferenceStyle.R1C1;
        Is("in German by numbers", "=WENN([Z(0)S(-7)]<1,5;SUMME(Z(-3)S(-4):ZS(-4);Z(-3)S(-3));\"n\")".Replace("Z(0)", "Z"), Texts(sheet.EvaluateSteps("H5")).Split(" -> ")[0]);

        // An array formula entered for a range shows the values of all its cells and ends, for each, with the cell's own.
        book.Culture = Culture.EnUS;
        book.ReferenceStyle = ReferenceStyle.A1;
        sheet.SetArrayFormula("J1:J4", "=E2:E5+1");
        var second = sheet.EvaluateSteps("J2");
        Is("an array formula", "=[E2:E5]+1 -> =[{1;2;3;4}+1] -> {2;3;4;5}", Texts(second));
        Is("the cell's value of it", 3.0, second.Value.Number);
        Is("nothing was changed by looking", false, book.History.CanUndo);
    }
}
