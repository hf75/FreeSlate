using System.Globalization;
using FreeSlate.Xlsx;

namespace XlsxCheck.Edits;

/// <summary>
/// The corpus's workbooks Excel is asked to edit, and the edits for each. The workbooks were chosen from those Excel
/// opens (truth read) for what edits of cells touch in them: formulas, 3-D references and references to other sheets,
/// defined names, tables, merged cells, conditional formats, validations, hyperlinks, drawings and charts, notes,
/// pivot tables, sparklines, array and shared formulas; some 150 of all sources, near copies of each other left out,
/// none macro-enabled, protected or made to break readers. The edits are found in each workbook: on the sheet with the
/// most formulas (else the most cells), rows and columns put in and taken out in the middle and at the top of its
/// cells, cells shifted in all four directions there; on the sheet its formulas name most, a row put in and a column
/// taken out; sheets renamed, copied, moved, deleted and added; a block of cells copied, moved and cleared.
/// </summary>
public static class CorpusEdits
{
    static readonly string[] Files =
    [
        "calamine/absolute_shared_formula.xlsx",
        "calamine/any_sheets.xlsx",
        "calamine/column_row_ranges.xlsx",
        "calamine/errors.xlsx",
        "calamine/formula_range_without_column_component.xlsx",
        "calamine/hyperlinks.xlsx",
        "calamine/issues.xlsx",
        "calamine/multi_axis_shared_formula.xlsx",
        "calamine/non_ascii_shared_formula.xlsx",
        "calamine/non_monotonic_si.xlsx",
        "calamine/pivots.xlsx",
        "calamine/relative_references.xlsx",
        "calamine/shared_formula_function_names.xlsx",
        "calamine/shared_formulas.xlsx",
        "calamine/string-ref.xlsx",
        "calamine/table_with_absolute_paths.xlsx",
        "calamine/table_with_insertrow_attribute.xlsx",
        "closedxml/Examples-Sparklines/SampleSparklines.xlsx",
        "closedxml/Other-Cubes/CubeFromRange-Input.xlsx",
        "closedxml/Other-Formulas/DataTableFormula-Excel-Input.xlsx",
        "closedxml/Other-PivotTable-Sources/PivotTable-AllSources-input.xlsx",
        "closedxml/Other-PivotTableReferenceFiles/ChartsheetAndPivotTable.xlsx",
        "closedxml/Other-Sparklines-SourceDataFormulas/ExternalReference-input.xlsx",
        "closedxml/Other-Sparklines-SourceDataFormulas/ExternalReference-output.xlsx",
        "closedxml/Other-Sparklines-SparklineThemes/inputfile.xlsx",
        "closedxml/TryToLoad-LO-xlsx-data-table/one-variable.xlsx",
        "closedxml/TryToLoad-LO-xlsx-shared-formula/3d-reference.xlsx",
        "closedxml/TryToLoad-LO-xlsx-shared-formula/basic.xlsx",
        "closedxml/TryToLoad-LO-xlsx-shared-formula/text-results.xlsx",
        "closedxml/TryToLoad-LO-xlsx/ceiling-floor.xlsx",
        "closedxml/TryToLoad-LO-xlsx/column-style-autofilter.xlsx",
        "closedxml/TryToLoad-LO-xlsx/customxml.xlsx",
        "closedxml/TryToLoad-LO-xlsx/database.xlsx",
        "closedxml/TryToLoad-LO-xlsx/functions-excel-2010.xlsx",
        "closedxml/TryToLoad-LO-xlsx/matrix-multiplication.xlsx",
        "closedxml/TryToLoad-LO-xlsx/named-ranges-global.xlsx",
        "closedxml/TryToLoad-LO-xlsx/pivot_table_first_header_row.xlsx",
        "closedxml/TryToLoad-LO-xlsx/tdf104310.xlsx",
        "closedxml/TryToLoad/CellsWithDateTimeDataTypeOrFormatting.xlsx",
        "closedxml/TryToLoad/CellsWithTimeSpanDataTypeOrFormatting.xlsx",
        "closedxml/TryToLoad/FileWithDefaultStyleNameNotInEnglish.xlsx",
        "closedxml/TryToLoad/PivotTableWithMissingReference.xlsx",
        "excelize/Book1.xlsx",
        "exceljs/chart-sheet.xlsx",
        "exceljs/fibonacci.xlsx",
        "exceljs/gold.xlsx",
        "exceljs/test-issue-877.xlsx",
        "exceljs/test-issue-880.xlsx",
        "exceljs/test-pr-1204.xlsx",
        "ironcalc/calc_test_no_export/tables.xlsx",
        "ironcalc/calc_tests-LOGICAL/LAMBDA.xlsx",
        "ironcalc/calc_tests-LOOKUP_AND_REFERENCE/ADDRESS.xlsx",
        "ironcalc/calc_tests-LOOKUP_AND_REFERENCE/INDIRECT.xlsx",
        "ironcalc/calc_tests-LOOKUP_AND_REFERENCE/MATCH_LOOKUP_issue_1917.xlsx",
        "ironcalc/calc_tests-LOOKUP_AND_REFERENCE/ROW_COLUM.xlsx",
        "ironcalc/calc_tests-LOOKUP_AND_REFERENCE/named_ranges_issue_1586.xlsx",
        "ironcalc/calc_tests-MATH_AND_TRIGONOMETRY/EXP_SIGN.xlsx",
        "ironcalc/calc_tests-MATH_AND_TRIGONOMETRY/MIN_MAX_extras.xlsx",
        "ironcalc/calc_tests-MATH_AND_TRIGONOMETRY/PRODUCT.xlsx",
        "ironcalc/calc_tests-MATH_AND_TRIGONOMETRY/SUBTOTAL_NESTED.xlsx",
        "ironcalc/calc_tests-MATH_AND_TRIGONOMETRY/SUMSQ.xlsx",
        "ironcalc/calc_tests-STATISTICAL/BINOM.xlsx",
        "ironcalc/calc_tests-STATISTICAL/GEOMEAN.xlsx",
        "ironcalc/calc_tests/UNION_INTERSECTION.xlsx",
        "ironcalc/calc_tests/arithmetic.xlsx",
        "ironcalc/calc_tests/named_ranges.xlsx",
        "ironcalc/calc_tests/simple_functions.xlsx",
        "ironcalc/calc_tests/tables_issue_1735.xlsx",
        "ironcalc/example.xlsx",
        "ironcalc/libreoffice_888_example.xlsx",
        "ironcalc/link_test.xlsx",
        "ironcalc/templates/event_calendar.xlsx",
        "ironcalc/templates/gantt_project_tracker.xlsx",
        "ironcalc/templates/invoice.xlsx",
        "ironcalc/templates/travel_expenses_tracker.xlsx",
        "ironcalc/templates/weekly_timesheet.xlsx",
        "ironcalc/templates/wordle.xlsx",
        "ironcalc/templates/yearly_calendar.xlsx",
        "libreoffice/chart2-xlsx/tdf122915.xlsx",
        "libreoffice/chart2-xlsx/tdf137917.xlsx",
        "libreoffice/chart2-xlsx/testCombinedChartAxis.xlsx",
        "libreoffice/sc-unit-functions-dynamic_array-xlsx/DynamicArrayFixture.xlsx",
        "libreoffice/sc-unit-functions-dynamic_array-xlsx/UnionSpillIntersectionOperatorTest.xlsx",
        "libreoffice/sc-unit-uicalc/tdf158802.xlsx",
        "libreoffice/sc-unit-xlsx-pivot-table/pivot_calcfield_nameerror.xlsx",
        "libreoffice/sc-unit-xlsx/Sparklines.xlsx",
        "libreoffice/sc-unit-xlsx/forum-mso-de-104083.xlsx",
        "libreoffice/sc-unit-xlsx/forum-mso-en4-134670.xlsx",
        "libreoffice/sc-unit-xlsx/forum-mso-en4-145327.xlsx",
        "libreoffice/sc-unit-xlsx/invalid_ext_data_validation.xlsx",
        "libreoffice/sc-unit-xlsx/orderOfCNumFmtElements.xlsx",
        "libreoffice/sc-unit-xlsx/tableref-column-linebreak.xlsx",
        "libreoffice/sc-unit-xlsx/tablerefsnamed.xlsx",
        "libreoffice/sc-unit-xlsx/tdf105272.xlsx",
        "libreoffice/sc-unit-xlsx/tdf131380.xlsx",
        "libreoffice/sc-unit-xlsx/tdf134769.xlsx",
        "libreoffice/sc-unit-xlsx/tdf144397.xlsx",
        "libreoffice/sc-unit-xlsx/tdf153767.xlsx",
        "libreoffice/sc-unit-xlsx/tdf163554.xlsx",
        "libreoffice/sc-unit-xlsx/tdf167019.xlsx",
        "libreoffice/sc-unit-xlsx/tdf171828_fail_to_import_file.xlsx",
        "libreoffice/sc-unit-xlsx/tdf66668.xlsx",
        "libreoffice/sc-unit-xlsx/tdf70455.xlsx",
        "libreoffice/sc-unit-xlsx/tdf76047_externalLink.xlsx",
        "libreoffice/sc-unit-xlsx/tdf98481.xlsx",
        "libreoffice/sc-unit-xlsx/totalsRowFunction.xlsx",
        "openxml-sdk/Complex01.xlsx",
        "openxml-sdk/Revision_NameCommentChange.xlsx",
        "openxml-sdk/Spreadsheet.xlsx",
        "openxml-sdk/basicspreadsheet.xlsx",
        "openxml-sdk/malformed_uri.xlsx",
        "openxml-sdk/missingcalcchainpart.xlsx",
        "phpspreadsheet/samples/32readwriteComboChart1.xlsx",
        "phpspreadsheet/samples/32readwriteScatterChart3.xlsx",
        "phpspreadsheet/tests-Reader-XLSX/TableWithoutFilter.xlsx",
        "phpspreadsheet/tests-Reader-XLSX/colortabs.xlsx",
        "phpspreadsheet/tests-Reader-XLSX/double_attr_drawing.xlsx",
        "phpspreadsheet/tests-Reader-XLSX/excel-groupby-one.xlsx",
        "phpspreadsheet/tests-Reader-XLSX/issue.4248.xlsx",
        "phpspreadsheet/tests-Reader-XLSX/issue.4312c.xlsx",
        "phpspreadsheet/tests-Reader-XLSX/issue.4415.xlsx",
        "poi/45540_classic_Footer.xlsx",
        "poi/45544.xlsx",
        "poi/46535.xlsx",
        "poi/47737.xlsx",
        "poi/47813.xlsx",
        "poi/48539.xlsx",
        "poi/48703.xlsx",
        "poi/49156.xlsx",
        "poi/55906-MultiSheetRefs.xlsx",
        "poi/56737.xlsx",
        "poi/60509.xlsx",
        "poi/61652.xlsx",
        "poi/ConditionalFormattingSamples.xlsx",
        "poi/DataTableCities.xlsx",
        "poi/ExcelTables.xlsx",
        "poi/ForShifting.xlsx",
        "poi/FormulaEvalTestData_Copy.xlsx",
        "poi/FormulaSheetRange.xlsx",
        "poi/NewStyleConditionalFormattings.xlsx",
        "poi/Tables.xlsx",
        "poi/WithThreeCharts.xlsx",
        "poi/WithTwoCharts.xlsx",
        "poi/XSSFSheet.copyRows.xlsx",
        "poi/dataValidationTableRange.xlsx",
        "poi/simple-monthly-budget.xlsx",
        "poi/testSharedFormulasRangeSetBlankBug.xlsx",
        "tika/testEXCEL.xlsx",
        "tika/testEXCEL_poi-61034.xlsx",
    ];

    /// <summary>The names of the workbooks, as the corpus names them.</summary>
    public static IEnumerable<string> Names => Files.Select(f => "external/" + f);

    /// <summary>The workbooks whose names are wanted, each with its edits.</summary>
    public static IEnumerable<EditCase> Cases(Func<string, bool> wanted)
    {
        foreach (var name in Files)
        {
            var file = Repo.File("external/" + name);
            if (!wanted("external/" + name) || !File.Exists(file))
                continue;
            var bytes = File.ReadAllBytes(file);
            List<EditOp> ops;
            try
            {
                ops = Ops(bytes);
            }
            catch (Exception e) when (e is not OutOfMemoryException)
            {
                continue;
            }
            if (ops.Count > 0)
                yield return new EditCase("external/" + name, Path.GetFileName(file), () => File.ReadAllBytes(file), ops);
        }
    }

    /// <summary>The edits for a workbook, found in its cells as the engine reads them.</summary>
    static List<EditOp> Ops(byte[] bytes)
    {
        using var book = FreeSlate.Workbook.Open(bytes);
        var sheets = book.Sheets.Where(s => s.HasCells).ToList();
        var filled = sheets.ToDictionary(s => s, s => s.FilledCells().ToList());
        var main = sheets.OrderByDescending(s => filled[s].Count(c => c.HasFormula)).ThenByDescending(s => filled[s].Count).FirstOrDefault();
        if (main == null || filled[main].Count == 0)
            return [];
        var ops = new List<EditOp>();
        var (top, bottom, left, right) = Bounds(filled[main]);
        var (row, column) = (top + (bottom - top) / 2, left + (right - left) / 2);
        var name = main.Name;
        ops.Add(Op("insert-rows", name, Row(row), "1"));
        ops.Add(Op("insert-rows", name, Row(top), "2"));
        ops.Add(Op("delete-rows", name, Row(row), "1"));
        if (bottom - top >= 3)
            ops.Add(Op("delete-rows", name, Row(top + 1), "2"));
        ops.Add(Op("insert-columns", name, CellRef.ColumnName(column), "1"));
        if (right > left)
            ops.Add(Op("delete-columns", name, CellRef.ColumnName(left + 1), "1"));
        var next = Math.Min(column + 1, Grid.Columns - 1);
        ops.Add(Op("insert-cells", name, new RangeRef(row, column, row, next).ToString(), "down"));
        ops.Add(Op("delete-cells", name, new RangeRef(row, column, Math.Min(row + 1, Grid.Rows - 1), column).ToString(), "left"));
        ops.Add(Op("insert-cells", name, new CellRef(row, left).ToString(), "right"));
        ops.Add(Op("delete-cells", name, new RangeRef(Math.Min(top + 1, Grid.Rows - 1), column, Math.Min(top + 1, Grid.Rows - 1), next).ToString(), "up"));
        // The sheet the formulas of the others name most.
        var named = sheets.Where(s => s != main && filled[s].Count > 0)
            .Select(s => (Sheet: s, Count: sheets.Where(o => o != s).Sum(o => filled[o].Count(c => c.HasFormula && Mentions(o.Formula(c.Row, c.Column), s.Name)))))
            .Where(s => s.Count > 0).OrderByDescending(s => s.Count).FirstOrDefault();
        var target = named.Sheet;
        if (target != null)
        {
            var (otherTop, otherBottom, otherLeft, _) = Bounds(filled[target]);
            ops.Add(Op("insert-rows", target.Name, Row(otherTop + (otherBottom - otherTop) / 2), "1"));
            ops.Add(Op("delete-columns", target.Name, CellRef.ColumnName(otherLeft), "1"));
        }
        // Sheets: the main one renamed to a name references have to quote, copied and moved; the one the others name
        // (or else the last) deleted; one added at the end.
        var all = book.Sheets;
        if (!all.Any(s => string.Equals(s.Name, "Edited Sheet", StringComparison.OrdinalIgnoreCase)))
            ops.Add(Op("rename-sheet", name, "Edited Sheet"));
        ops.Add(Op("copy-sheet", name, "after", name));
        if (all.Count > 1)
        {
            ops.Add(Op("move-sheet", all[0].Name, "after", all[^1].Name));
            ops.Add(Op("delete-sheet", (target ?? (all[^1] == main ? all[0] : all[^1])).Name));
        }
        ops.Add(Op("add-sheet", "end", ""));
        // Ranges: a block from the first formula (else the first cell) copied beside the cells and onto another sheet,
        // moved below the cells, its contents cleared, and a block in the middle cleared of everything.
        var first = filled[main].FirstOrDefault(c => c.HasFormula) is { HasFormula: true } formula ? formula : filled[main][0];
        var block = new RangeRef(first.Row, first.Column, Math.Min(first.Row + 2, Grid.Rows - 1), Math.Min(first.Column + 1, Grid.Columns - 1));
        if (right + 2 < Grid.Columns)
            ops.Add(Op("copy-range", name, block.ToString(), name, new CellRef(top, right + 2).ToString()));
        if ((target ?? sheets.FirstOrDefault(s => s != main)) is { } other)
        {
            var below = filled[other].Count > 0 ? filled[other].Max(c => c.Row) + 2 : 0;
            if (below < Grid.Rows - 3)
                ops.Add(Op("copy-range", name, block.ToString(), other.Name, new CellRef(below, 0).ToString()));
        }
        if (bottom + 5 < Grid.Rows)
            ops.Add(Op("move-range", name, block.ToString(), name, new CellRef(bottom + 2, left).ToString()));
        ops.Add(Op("clear", name, block.ToString(), "contents"));
        ops.Add(Op("clear", name, new RangeRef(row, column, Math.Min(row + 1, Grid.Rows - 1), next).ToString(), "all"));
        return ops;
    }

    static (int Top, int Bottom, int Left, int Right) Bounds(List<Worksheet.FilledCell> cells) =>
        (cells.Min(c => c.Row), cells.Max(c => c.Row), cells.Min(c => c.Column), cells.Max(c => c.Column));

    /// <summary>Whether a formula names a sheet: its name before an exclamation mark, quoted or not.</summary>
    static bool Mentions(string? formula, string sheet) =>
        formula != null && (formula.Contains(sheet + "!", StringComparison.OrdinalIgnoreCase) || formula.Contains("'" + sheet.Replace("'", "''") + "'!", StringComparison.OrdinalIgnoreCase));

    static string Row(int row) => (row + 1).ToString(CultureInfo.InvariantCulture);

    static EditOp Op(params string[] parts) => new(parts[0], parts[1..]);
}
