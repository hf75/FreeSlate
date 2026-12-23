namespace FreeSlate.Xlsx.Sharing;

/// <summary>
/// The words Excel lists tracked changes in, in the language of the workbook's culture. The German ones are those of the
/// sheet Excel 16 makes (measured); of the English ones those that name the outcome of a change stand in Microsoft's help
/// on tracking changes ("Won", "Undo"), the others say the same as the German ones and are not measured.
/// </summary>
sealed class SharingWords
{
    /// <summary>What was done, in the order of <see cref="TrackedChangeKind"/>.</summary>
    public required string[] Changes { get; init; }

    /// <summary>What stands for a cell that holds nothing: "&lt;blank&gt;".</summary>
    public required string Blank { get; init; }

    /// <summary>The outcome of a change, in the order of <see cref="TrackedChangeOutcome"/>.</summary>
    public required string[] Outcomes { get; init; }

    public static readonly SharingWords English = new()
    {
        Changes = ["Cell Change", "Row Insert", "Row Delete", "Column Insert", "Column Delete", "Range Move", "Sheet Insert", "Sheet Rename", "Name Change", "Format Change", "Note Change"],
        Blank = "<blank>",
        Outcomes = ["", "Undo", "Won"],
    };

    public static readonly SharingWords German = new()
    {
        Changes = ["Änderung in der Zelle", "Eingefügte Zeile", "Entfernte Zeile", "Eingefügte Spalte", "Entfernte Spalte", "Bereich verschoben", "Tabelle eingefügt", "Arbeitsblatt umbenannt", "Name geändert", "Format geändert", "Notiz geändert"],
        Blank = "<leer>",
        Outcomes = ["", "Abgelehnte Aktion rückgängig gemacht", "Gespeichert"],
    };

    public static SharingWords For(Culture culture) => culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase) ? German : English;
}
