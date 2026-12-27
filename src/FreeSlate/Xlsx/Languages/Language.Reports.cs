namespace FreeSlate.Xlsx;

/// <summary>
/// The words Excel notes about scenarios and writes into the reports on them. English: the words of its reports as an
/// English Excel saved them (the fields of a scenario pivot table) and as Microsoft's articles show them; "Modified by"
/// is not measured. German: measured. The other languages say them in English.
/// </summary>
/// <param name="Made">Who made a scenario and when.</param>
/// <param name="Changed">Who changed it last and when.</param>
/// <param name="Summary">The sheet and the title of the report.</param>
/// <param name="Pivot">The sheet of the report as a pivot table.</param>
/// <param name="Current">Above the values the cells hold now.</param>
/// <param name="Cells">Above the changing cells.</param>
/// <param name="Results">Above the cells whose results are shown.</param>
/// <param name="Notes">The three lines below the report.</param>
/// <param name="By">Behind the cells in the name of the field that tells who made the scenarios.</param>
/// <param name="Result">Before the cell in the name of the field of its results.</param>
sealed record ScenarioWords(string Made, string Changed, string Summary, string Pivot, string Current, string Cells, string Results, string[] Notes, string By, string Result);

sealed partial class Language
{
    static readonly ScenarioWords englishScenarios = new("Created by {0} on {1}", "Modified by {0} on {1}", "Scenario Summary", "Scenario PivotTable", "Current Values:", "Changing Cells:", "Result Cells:",
        ["Notes:  Current Values column represents values of changing cells at", "time Scenario Summary Report was created.  Changing cells for each", "scenario are highlighted in gray."], "by", "res");

    static readonly ScenarioWords germanScenarios = new("Erstellt von {0} am {1}", "Modifiziert von {0} am {1}", "Szenariobericht", "PivotTable-Szenario", "Aktuelle Werte:", "Veränderbare Zellen:", "Ergebniszellen:",
        ["Hinweis: Die Aktuelle Wertespalte repräsentiert die Werte der veränderbaren", "Zellen zum Zeitpunkt, als der Szenariobericht erstellt wurde. Veränderbare Zellen", "für Szenarien sind in grau hervorgehoben."], "von", "Erg.");

    /// <summary>What Excel calls a new XML map after its root element: orders_Map, orders_Zuordnung (measured); the other languages say it in English.</summary>
    public string XmlMapName(string root) => root + (Name == "de" ? "_Zuordnung" : "_Map");

    /// <summary>What Excel tells the events of XML maps as the address of a document that has none (measured in German; the English words are our own).</summary>
    internal string NoAddress => Name == "de" ? "Keine Angabe" : "Not specified";

    /// <summary>What Excel calls a named sheet view before its number: Ansicht1 is measured; the other languages say it in English, as Microsoft's articles do.</summary>
    public string NamedViewName => Name == "de" ? "Ansicht" : "View";

    /// <summary>What Excel says of scenarios.</summary>
    public ScenarioWords Scenarios => Name == "de" ? germanScenarios : englishScenarios;
}
