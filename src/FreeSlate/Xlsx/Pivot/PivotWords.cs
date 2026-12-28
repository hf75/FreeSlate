namespace FreeSlate.Xlsx.Pivot;

/// <summary>
/// The words Excel writes into pivot tables where their definitions name no caption of their own, in the language of
/// the workbook's culture: English, or German as Excel 16 writes them (measured: tests/corpus/xlsx/questions/pivot).
/// </summary>
sealed class PivotWords
{
    public required string RowLabels { get; init; }
    public required string ColumnLabels { get; init; }
    public required string GrandTotal { get; init; }
    public required string Values { get; init; }
    public required string Blank { get; init; }
    public required string All { get; init; }
    public required string MultipleItems { get; init; }

    /// <summary>What stands above the records of the data model behind a value: {0} says of what they are, {1} how many are shown at most.</summary>
    public required string RecordsOf { get; init; }

    public string Records(string of, int most) => string.Format(System.Globalization.CultureInfo.InvariantCulture, RecordsOf, of, most);

    /// <summary>The caption of the one column of values in a classic table without column fields: "Total".</summary>
    public required string TotalColumn { get; init; }

    /// <summary>The label of an item's subtotal: "{0} Total".</summary>
    public required string ItemTotal { get; init; }

    /// <summary>The label of a data field's grand total where the data fields are on an axis: "Total {0}".</summary>
    public required string DataGrandTotal { get; init; }

    /// <summary>The names of the functions as subtotals show them, in the order of <see cref="PivotFunction"/>.</summary>
    public required string[] Functions { get; init; }

    /// <summary>A data field's caption as Excel gives a new one: "Sum of {0}", in the order of <see cref="PivotFunction"/>.</summary>
    public required string[] Captions { get; init; }

    /// <summary>The names of the quarters' groups: "Qtr{0}".</summary>
    public required string Quarter { get; init; }

    /// <summary>The name a group of items gets: "Group1".</summary>
    public required string Group { get; init; }

    /// <summary>The names of the fields grouping a date by years, quarters, months, days, hours, minutes and seconds.</summary>
    public required string[] Periods { get; init; }

    /// <summary>What the columns the data model gets for dates that are grouped are called by, "Day (Year)": years, quarters … seconds.</summary>
    public required string[] ModelPeriods { get; init; }

    /// <summary>The word for a quarter in these columns, "Qtr1", and the form of a day.</summary>
    public required string ModelQuarter { get; init; }
    public required string ModelDay { get; init; }

    /// <summary>What the hidden columns are called by that months and days are sorted by.</summary>
    public required string ModelMonthIndex { get; init; }
    public required string ModelDayIndex { get; init; }

    /// <summary>The names of the fields of consolidated ranges: "Row", "Column", "Value" and, for each filter, "Page{0}".</summary>
    public required string Row { get; init; }
    public required string Column { get; init; }
    public required string Value { get; init; }
    public required string Page { get; init; }

    /// <summary>What stands on the sheet that lists the formulas of a table: its headings, those of its columns, and a note on what the order means.</summary>
    public required string CalculatedField { get; init; }
    public required string CalculatedItem { get; init; }
    public required string SolveOrder { get; init; }
    public required string Field { get; init; }
    public required string Item { get; init; }
    public required string Formula { get; init; }
    public required string Note { get; init; }

    /// <summary>The note, a line for each row; an empty one between its sentences.</summary>
    public required string[] SolvingNote { get; init; }

    /// <summary>What Excel calls the measures it makes of columns of the data model, in the order of <see cref="PivotFunction"/>: in German not all are called as the data fields of other tables are (measured: make 41, "implicit measures of all kinds"; the English ones were not).</summary>
    public required string[] ModelCaptions { get; init; }

    public string ModelCaption(PivotFunction function, string column) => string.Format(System.Globalization.CultureInfo.InvariantCulture, ModelCaptions[(int)function], column);

    public static readonly PivotWords English = new()
    {
        RowLabels = "Row Labels",
        ColumnLabels = "Column Labels",
        GrandTotal = "Grand Total",
        Values = "Values",
        Blank = "(blank)",
        All = "(All)",
        MultipleItems = "(Multiple Items)",
        RecordsOf = "Data returned for {0} (First {1} rows).",
        TotalColumn = "Total",
        ItemTotal = "{0} Total",
        DataGrandTotal = "Total {0}",
        Functions = ["Sum", "Count", "Average", "Max", "Min", "Product", "Count", "StdDev", "StdDevp", "Var", "Varp", "Distinct Count"],
        Captions = ["Sum of {0}", "Count of {0}", "Average of {0}", "Max of {0}", "Min of {0}", "Product of {0}", "Count of {0}", "StdDev of {0}", "StdDevp of {0}", "Var of {0}", "Varp of {0}", "Distinct Count of {0}"],
        ModelCaptions = ["Sum of {0}", "Count of {0}", "Average of {0}", "Max of {0}", "Min of {0}", "Product of {0}", "Count Numbers of {0}", "StdDev of {0}", "StdDevp of {0}", "Var of {0}", "Varp of {0}", "Distinct Count of {0}"],
        Quarter = "Qtr{0}",
        Group = "Group",
        Periods = ["Years", "Quarters", "Months", "Days", "Hours", "Minutes", "Seconds"],
        // Known of English Excel, not measured.
        ModelPeriods = ["Year", "Quarter", "Month", "Day", "Hour", "Minute", "Second"],
        ModelQuarter = "Qtr",
        ModelDay = "d-MMM",
        ModelMonthIndex = "Month Index",
        ModelDayIndex = "Day Index",
        Row = "Row",
        Column = "Column",
        Value = "Value",
        Page = "Page{0}",
        CalculatedField = "Calculated Field",
        CalculatedItem = "Calculated Item",
        SolveOrder = "Solve Order",
        Field = "Field",
        Item = "Item",
        Formula = "Formula",
        Note = "Note:",
        SolvingNote =
        [
            "Where the formulas of several items meet in a cell,", "the one that comes last in the solve order gives the value of the cell.", "",
            "To have the formulas solved in another order, take the items or", "fields away and add them again in the order they are to be solved in.",
        ],
    };

    public static readonly PivotWords German = new()
    {
        RowLabels = "Zeilenbeschriftungen",
        ColumnLabels = "Spaltenbeschriftungen",
        GrandTotal = "Gesamtergebnis",
        Values = "Werte",
        Blank = "(Leer)",
        All = "(Alle)",
        MultipleItems = "(Mehrere Elemente)",
        RecordsOf = "Zurückgegebene Daten für {0} (Die ersten {1} Zeilen).",
        TotalColumn = "Ergebnis",
        ItemTotal = "{0} Ergebnis",
        DataGrandTotal = "Gesamt: {0}",
        Functions = ["Summe", "Anzahl", "Mittelwert", "Max.", "Min.", "Produkt", "Anzahl", "STABW", "Standardabweichung (Grundgesamtheit)", "Var", "Varianz (Grundgesamtheit)", "Anzahl verschiedene"],
        Captions = ["Summe von {0}", "Anzahl von {0}", "Mittelwert von {0}", "Max. von {0}", "Min. von {0}", "Produkt von {0}", "Anzahl von {0}", "STABW von {0}", "Standardabweichung (Grundgesamtheit) von {0}", "Var von {0}", "Varianz (Grundgesamtheit) von {0}", "Anzahl verschiedene {0}"],
        ModelCaptions = ["Summe von {0}", "Anzahl von {0}", "Mittelwert von {0}", "Max von {0}", "Min von {0}", "Produkt von {0}", "Anzahl Zahlen von {0}", "STDDEV von {0}", "STDDEVP von {0}", "VAR von {0}", "VARP von {0}", "Anzahl verschiedene {0}"],
        Quarter = "Qrtl{0}",
        Group = "Gruppe",
        Periods = ["Jahre", "Quartale", "Monate", "Tage", "Stunden", "Minuten", "Sekunden"],
        ModelPeriods = ["Jahr", "Quartal", "Monat", "Tag", "Stunde", "Minute", "Sekunde"],
        ModelQuarter = "Quartal",
        ModelDay = "d.MMM",
        ModelMonthIndex = "Monatsindex",
        ModelDayIndex = "Tagesindex",
        Row = "Zeile",
        Column = "Spalte",
        Value = "Wert",
        Page = "Seite{0}",
        CalculatedField = "Berechnetes Feld",
        CalculatedItem = "Berechnetes Element",
        SolveOrder = "Lösungsreihenfolge",
        Field = "Feld",
        Item = "Element",
        Formula = "Formel",
        Note = "Hinweis:",
        SolvingNote =
        [
            "Treffen sich in einer Zelle die Formeln mehrerer Elemente,", "gilt der Wert der Formel, die in der Lösungsreihenfolge zuletzt kommt.", "",
            "Eine andere Reihenfolge ergibt sich, wenn die Elemente oder Felder", "gelöscht und in der gewünschten Reihenfolge neu angelegt werden.",
        ],
    };

    /// <summary>The words of all languages there are words of.</summary>
    public static IReadOnlyList<PivotWords> Known => [English, German];

    public static PivotWords For(Culture culture) => culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase) ? German : English;

    public string Function(PivotFunction function) => Functions[(int)function];

    public string Caption(PivotFunction function, string field) => string.Format(System.Globalization.CultureInfo.InvariantCulture, Captions[(int)function], field);

    public string Total(string item) => string.Format(System.Globalization.CultureInfo.InvariantCulture, ItemTotal, item);

    public string DataTotal(string data) => string.Format(System.Globalization.CultureInfo.InvariantCulture, DataGrandTotal, data);
}
