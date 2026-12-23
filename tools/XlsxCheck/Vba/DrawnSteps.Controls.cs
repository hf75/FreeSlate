using System.Globalization;
using FreeSlate;
using FreeSlate.Vba;
using FreeSlate.Xlsx;

namespace XlsxCheck.Vba;

// Form controls and embedded files made by macros.
public sealed partial class DrawnSteps
{
    partial void Controls()
    {
        var (told, at) = Ran("""
                Dim b As Object, c As Object, d As Object
                Set b = ActiveSheet.Buttons.Add(10, 10, 80, 25)
                b.Caption = "Press": b.OnAction = "Act": b.Font.Bold = True
                One = Told(b.Name, b.OnAction, b.Font.Bold, TypeName(b))
                Set c = ActiveSheet.CheckBoxes.Add(10, 50, 80, 15)
                c.LinkedCell = "C3": c.Value = xlOn
                One = One & "|" & Told(Range("C3").Value, c.Value)
                With ActiveSheet.Shapes.AddFormControl(xlDropDown, 10, 100, 80, 20).ControlFormat
                    .AddItem "red": .AddItem "green": .AddItem "blue", 1
                    .LinkedCell = "C4": .Value = 3
                    One = One & "|" & Told((.ListCount), (.List(3)), Range("C4").Value)
                End With
                Set d = ActiveSheet.ScrollBars.Add(200, 130, 20, 60)
                d.Min = 5: d.Max = 50: d.Value = 99
                One = One & "|" & Told(d.Value, ActiveSheet.Shapes.Count, ActiveSheet.Shapes(1).Type, ActiveSheet.Shapes(1).FormControlType)
            """, "Sub Act()\r\nEnd Sub\r\n");
        Is("a button, a box, a list, a bar", "Button 1|Questions.xlsm!Act|Wahr|Button|Wahr|1|3|green|3|50|4|8|0", told);
        var controls = Saved(at.Book).Controls;
        Is("the controls in the file", "Button Press|CheckBox 1|DropDown 3|ScrollBar 50", string.Join("|", controls.Select(c => c.Kind + " " + (c.Kind == ControlKind.Button ? c.Text : c.Value.ToString(CultureInfo.InvariantCulture)))));
        Is("the cells they are linked to", "C3 C4", string.Join(" ", controls.Select(c => c.LinkedCell.Replace("$", "", StringComparison.Ordinal)).Where(c => c.Length > 0)));
    }
}
