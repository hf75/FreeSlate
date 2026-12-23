' The function Format and its relatives (German region).
'== Questions
Option Explicit

Public Function Format_Number1() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Format(0, ""): P r
    r = Empty: r = Format(1, ""): P r
    r = Empty: r = Format(-1, ""): P r
    r = Empty: r = Format(0.5, ""): P r
    r = Empty: r = Format(-0.5, ""): P r
    r = Empty: r = Format(1234.567, ""): P r
    r = Empty: r = Format(-1234.567, ""): P r
    r = Empty: r = Format(1234567.891, ""): P r
    r = Empty: r = Format(0.00012345, ""): P r
    r = Empty: r = Format(1E+15, ""): P r
    r = Empty: r = Format(1.5E+20, ""): P r
    r = Empty: r = Format(99.995, ""): P r
    r = Empty: r = Format(0.004, ""): P r
    r = Empty: r = Format(-0.004, ""): P r
    r = Empty: r = Format(100, ""): P r
    r = Empty: r = Format(0, "General Number"): P r
    r = Empty: r = Format(1, "General Number"): P r
    r = Empty: r = Format(-1, "General Number"): P r
    r = Empty: r = Format(0.5, "General Number"): P r
    r = Empty: r = Format(-0.5, "General Number"): P r
    r = Empty: r = Format(1234.567, "General Number"): P r
    r = Empty: r = Format(-1234.567, "General Number"): P r
    r = Empty: r = Format(1234567.891, "General Number"): P r
    r = Empty: r = Format(0.00012345, "General Number"): P r
    r = Empty: r = Format(1E+15, "General Number"): P r
    r = Empty: r = Format(1.5E+20, "General Number"): P r
    r = Empty: r = Format(99.995, "General Number"): P r
    r = Empty: r = Format(0.004, "General Number"): P r
    r = Empty: r = Format(-0.004, "General Number"): P r
    r = Empty: r = Format(100, "General Number"): P r
    r = Empty: r = Format(0, "Currency"): P r
    r = Empty: r = Format(1, "Currency"): P r
    r = Empty: r = Format(-1, "Currency"): P r
    r = Empty: r = Format(0.5, "Currency"): P r
    r = Empty: r = Format(-0.5, "Currency"): P r
    r = Empty: r = Format(1234.567, "Currency"): P r
    r = Empty: r = Format(-1234.567, "Currency"): P r
    r = Empty: r = Format(1234567.891, "Currency"): P r
    r = Empty: r = Format(0.00012345, "Currency"): P r
    r = Empty: r = Format(1E+15, "Currency"): P r
    r = Empty: r = Format(1.5E+20, "Currency"): P r
    r = Empty: r = Format(99.995, "Currency"): P r
    r = Empty: r = Format(0.004, "Currency"): P r
    r = Empty: r = Format(-0.004, "Currency"): P r
    r = Empty: r = Format(100, "Currency"): P r
    r = Empty: r = Format(0, "Fixed"): P r
    r = Empty: r = Format(1, "Fixed"): P r
    r = Empty: r = Format(-1, "Fixed"): P r
    r = Empty: r = Format(0.5, "Fixed"): P r
    r = Empty: r = Format(-0.5, "Fixed"): P r
    r = Empty: r = Format(1234.567, "Fixed"): P r
    r = Empty: r = Format(-1234.567, "Fixed"): P r
    r = Empty: r = Format(1234567.891, "Fixed"): P r
    r = Empty: r = Format(0.00012345, "Fixed"): P r
    r = Empty: r = Format(1E+15, "Fixed"): P r
    r = Empty: r = Format(1.5E+20, "Fixed"): P r
    r = Empty: r = Format(99.995, "Fixed"): P r
    r = Empty: r = Format(0.004, "Fixed"): P r
    r = Empty: r = Format(-0.004, "Fixed"): P r
    r = Empty: r = Format(100, "Fixed"): P r
    r = Empty: r = Format(0, "Standard"): P r
    r = Empty: r = Format(1, "Standard"): P r
    r = Empty: r = Format(-1, "Standard"): P r
    r = Empty: r = Format(0.5, "Standard"): P r
    r = Empty: r = Format(-0.5, "Standard"): P r
    r = Empty: r = Format(1234.567, "Standard"): P r
    r = Empty: r = Format(-1234.567, "Standard"): P r
    r = Empty: r = Format(1234567.891, "Standard"): P r
    r = Empty: r = Format(0.00012345, "Standard"): P r
    r = Empty: r = Format(1E+15, "Standard"): P r
    r = Empty: r = Format(1.5E+20, "Standard"): P r
    r = Empty: r = Format(99.995, "Standard"): P r
    r = Empty: r = Format(0.004, "Standard"): P r
    r = Empty: r = Format(-0.004, "Standard"): P r
    r = Empty: r = Format(100, "Standard"): P r
    r = Empty: r = Format(0, "Percent"): P r
    r = Empty: r = Format(1, "Percent"): P r
    r = Empty: r = Format(-1, "Percent"): P r
    r = Empty: r = Format(0.5, "Percent"): P r
    r = Empty: r = Format(-0.5, "Percent"): P r
    r = Empty: r = Format(1234.567, "Percent"): P r
    r = Empty: r = Format(-1234.567, "Percent"): P r
    r = Empty: r = Format(1234567.891, "Percent"): P r
    r = Empty: r = Format(0.00012345, "Percent"): P r
    r = Empty: r = Format(1E+15, "Percent"): P r
    r = Empty: r = Format(1.5E+20, "Percent"): P r
    r = Empty: r = Format(99.995, "Percent"): P r
    r = Empty: r = Format(0.004, "Percent"): P r
    r = Empty: r = Format(-0.004, "Percent"): P r
    r = Empty: r = Format(100, "Percent"): P r
    r = Empty: r = Format(0, "Scientific"): P r
    r = Empty: r = Format(1, "Scientific"): P r
    r = Empty: r = Format(-1, "Scientific"): P r
    r = Empty: r = Format(0.5, "Scientific"): P r
    r = Empty: r = Format(-0.5, "Scientific"): P r
    r = Empty: r = Format(1234.567, "Scientific"): P r
    r = Empty: r = Format(-1234.567, "Scientific"): P r
    r = Empty: r = Format(1234567.891, "Scientific"): P r
    r = Empty: r = Format(0.00012345, "Scientific"): P r
    r = Empty: r = Format(1E+15, "Scientific"): P r
    Format_Number1 = Done()
End Function

Public Function Format_Number2() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Format(1.5E+20, "Scientific"): P r
    r = Empty: r = Format(99.995, "Scientific"): P r
    r = Empty: r = Format(0.004, "Scientific"): P r
    r = Empty: r = Format(-0.004, "Scientific"): P r
    r = Empty: r = Format(100, "Scientific"): P r
    r = Empty: r = Format(0, "Yes/No"): P r
    r = Empty: r = Format(1, "Yes/No"): P r
    r = Empty: r = Format(-1, "Yes/No"): P r
    r = Empty: r = Format(0.5, "Yes/No"): P r
    r = Empty: r = Format(-0.5, "Yes/No"): P r
    r = Empty: r = Format(1234.567, "Yes/No"): P r
    r = Empty: r = Format(-1234.567, "Yes/No"): P r
    r = Empty: r = Format(1234567.891, "Yes/No"): P r
    r = Empty: r = Format(0.00012345, "Yes/No"): P r
    r = Empty: r = Format(1E+15, "Yes/No"): P r
    r = Empty: r = Format(1.5E+20, "Yes/No"): P r
    r = Empty: r = Format(99.995, "Yes/No"): P r
    r = Empty: r = Format(0.004, "Yes/No"): P r
    r = Empty: r = Format(-0.004, "Yes/No"): P r
    r = Empty: r = Format(100, "Yes/No"): P r
    r = Empty: r = Format(0, "True/False"): P r
    r = Empty: r = Format(1, "True/False"): P r
    r = Empty: r = Format(-1, "True/False"): P r
    r = Empty: r = Format(0.5, "True/False"): P r
    r = Empty: r = Format(-0.5, "True/False"): P r
    r = Empty: r = Format(1234.567, "True/False"): P r
    r = Empty: r = Format(-1234.567, "True/False"): P r
    r = Empty: r = Format(1234567.891, "True/False"): P r
    r = Empty: r = Format(0.00012345, "True/False"): P r
    r = Empty: r = Format(1E+15, "True/False"): P r
    r = Empty: r = Format(1.5E+20, "True/False"): P r
    r = Empty: r = Format(99.995, "True/False"): P r
    r = Empty: r = Format(0.004, "True/False"): P r
    r = Empty: r = Format(-0.004, "True/False"): P r
    r = Empty: r = Format(100, "True/False"): P r
    r = Empty: r = Format(0, "On/Off"): P r
    r = Empty: r = Format(1, "On/Off"): P r
    r = Empty: r = Format(-1, "On/Off"): P r
    r = Empty: r = Format(0.5, "On/Off"): P r
    r = Empty: r = Format(-0.5, "On/Off"): P r
    r = Empty: r = Format(1234.567, "On/Off"): P r
    r = Empty: r = Format(-1234.567, "On/Off"): P r
    r = Empty: r = Format(1234567.891, "On/Off"): P r
    r = Empty: r = Format(0.00012345, "On/Off"): P r
    r = Empty: r = Format(1E+15, "On/Off"): P r
    r = Empty: r = Format(1.5E+20, "On/Off"): P r
    r = Empty: r = Format(99.995, "On/Off"): P r
    r = Empty: r = Format(0.004, "On/Off"): P r
    r = Empty: r = Format(-0.004, "On/Off"): P r
    r = Empty: r = Format(100, "On/Off"): P r
    r = Empty: r = Format(0, "0"): P r
    r = Empty: r = Format(1, "0"): P r
    r = Empty: r = Format(-1, "0"): P r
    r = Empty: r = Format(0.5, "0"): P r
    r = Empty: r = Format(-0.5, "0"): P r
    r = Empty: r = Format(1234.567, "0"): P r
    r = Empty: r = Format(-1234.567, "0"): P r
    r = Empty: r = Format(1234567.891, "0"): P r
    r = Empty: r = Format(0.00012345, "0"): P r
    r = Empty: r = Format(1E+15, "0"): P r
    r = Empty: r = Format(1.5E+20, "0"): P r
    r = Empty: r = Format(99.995, "0"): P r
    r = Empty: r = Format(0.004, "0"): P r
    r = Empty: r = Format(-0.004, "0"): P r
    r = Empty: r = Format(100, "0"): P r
    r = Empty: r = Format(0, "0.00"): P r
    r = Empty: r = Format(1, "0.00"): P r
    r = Empty: r = Format(-1, "0.00"): P r
    r = Empty: r = Format(0.5, "0.00"): P r
    r = Empty: r = Format(-0.5, "0.00"): P r
    r = Empty: r = Format(1234.567, "0.00"): P r
    r = Empty: r = Format(-1234.567, "0.00"): P r
    r = Empty: r = Format(1234567.891, "0.00"): P r
    r = Empty: r = Format(0.00012345, "0.00"): P r
    r = Empty: r = Format(1E+15, "0.00"): P r
    r = Empty: r = Format(1.5E+20, "0.00"): P r
    r = Empty: r = Format(99.995, "0.00"): P r
    r = Empty: r = Format(0.004, "0.00"): P r
    r = Empty: r = Format(-0.004, "0.00"): P r
    r = Empty: r = Format(100, "0.00"): P r
    r = Empty: r = Format(0, "#"): P r
    r = Empty: r = Format(1, "#"): P r
    r = Empty: r = Format(-1, "#"): P r
    r = Empty: r = Format(0.5, "#"): P r
    r = Empty: r = Format(-0.5, "#"): P r
    r = Empty: r = Format(1234.567, "#"): P r
    r = Empty: r = Format(-1234.567, "#"): P r
    r = Empty: r = Format(1234567.891, "#"): P r
    r = Empty: r = Format(0.00012345, "#"): P r
    r = Empty: r = Format(1E+15, "#"): P r
    r = Empty: r = Format(1.5E+20, "#"): P r
    r = Empty: r = Format(99.995, "#"): P r
    r = Empty: r = Format(0.004, "#"): P r
    r = Empty: r = Format(-0.004, "#"): P r
    r = Empty: r = Format(100, "#"): P r
    r = Empty: r = Format(0, "#.##"): P r
    r = Empty: r = Format(1, "#.##"): P r
    r = Empty: r = Format(-1, "#.##"): P r
    r = Empty: r = Format(0.5, "#.##"): P r
    r = Empty: r = Format(-0.5, "#.##"): P r
    Format_Number2 = Done()
End Function

Public Function Format_Number3() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Format(1234.567, "#.##"): P r
    r = Empty: r = Format(-1234.567, "#.##"): P r
    r = Empty: r = Format(1234567.891, "#.##"): P r
    r = Empty: r = Format(0.00012345, "#.##"): P r
    r = Empty: r = Format(1E+15, "#.##"): P r
    r = Empty: r = Format(1.5E+20, "#.##"): P r
    r = Empty: r = Format(99.995, "#.##"): P r
    r = Empty: r = Format(0.004, "#.##"): P r
    r = Empty: r = Format(-0.004, "#.##"): P r
    r = Empty: r = Format(100, "#.##"): P r
    r = Empty: r = Format(0, "0.##"): P r
    r = Empty: r = Format(1, "0.##"): P r
    r = Empty: r = Format(-1, "0.##"): P r
    r = Empty: r = Format(0.5, "0.##"): P r
    r = Empty: r = Format(-0.5, "0.##"): P r
    r = Empty: r = Format(1234.567, "0.##"): P r
    r = Empty: r = Format(-1234.567, "0.##"): P r
    r = Empty: r = Format(1234567.891, "0.##"): P r
    r = Empty: r = Format(0.00012345, "0.##"): P r
    r = Empty: r = Format(1E+15, "0.##"): P r
    r = Empty: r = Format(1.5E+20, "0.##"): P r
    r = Empty: r = Format(99.995, "0.##"): P r
    r = Empty: r = Format(0.004, "0.##"): P r
    r = Empty: r = Format(-0.004, "0.##"): P r
    r = Empty: r = Format(100, "0.##"): P r
    r = Empty: r = Format(0, "#,##0"): P r
    r = Empty: r = Format(1, "#,##0"): P r
    r = Empty: r = Format(-1, "#,##0"): P r
    r = Empty: r = Format(0.5, "#,##0"): P r
    r = Empty: r = Format(-0.5, "#,##0"): P r
    r = Empty: r = Format(1234.567, "#,##0"): P r
    r = Empty: r = Format(-1234.567, "#,##0"): P r
    r = Empty: r = Format(1234567.891, "#,##0"): P r
    r = Empty: r = Format(0.00012345, "#,##0"): P r
    r = Empty: r = Format(1E+15, "#,##0"): P r
    r = Empty: r = Format(1.5E+20, "#,##0"): P r
    r = Empty: r = Format(99.995, "#,##0"): P r
    r = Empty: r = Format(0.004, "#,##0"): P r
    r = Empty: r = Format(-0.004, "#,##0"): P r
    r = Empty: r = Format(100, "#,##0"): P r
    r = Empty: r = Format(0, "#,##0.00"): P r
    r = Empty: r = Format(1, "#,##0.00"): P r
    r = Empty: r = Format(-1, "#,##0.00"): P r
    r = Empty: r = Format(0.5, "#,##0.00"): P r
    r = Empty: r = Format(-0.5, "#,##0.00"): P r
    r = Empty: r = Format(1234.567, "#,##0.00"): P r
    r = Empty: r = Format(-1234.567, "#,##0.00"): P r
    r = Empty: r = Format(1234567.891, "#,##0.00"): P r
    r = Empty: r = Format(0.00012345, "#,##0.00"): P r
    r = Empty: r = Format(1E+15, "#,##0.00"): P r
    r = Empty: r = Format(1.5E+20, "#,##0.00"): P r
    r = Empty: r = Format(99.995, "#,##0.00"): P r
    r = Empty: r = Format(0.004, "#,##0.00"): P r
    r = Empty: r = Format(-0.004, "#,##0.00"): P r
    r = Empty: r = Format(100, "#,##0.00"): P r
    r = Empty: r = Format(0, "0%"): P r
    r = Empty: r = Format(1, "0%"): P r
    r = Empty: r = Format(-1, "0%"): P r
    r = Empty: r = Format(0.5, "0%"): P r
    r = Empty: r = Format(-0.5, "0%"): P r
    r = Empty: r = Format(1234.567, "0%"): P r
    r = Empty: r = Format(-1234.567, "0%"): P r
    r = Empty: r = Format(1234567.891, "0%"): P r
    r = Empty: r = Format(0.00012345, "0%"): P r
    r = Empty: r = Format(1E+15, "0%"): P r
    r = Empty: r = Format(1.5E+20, "0%"): P r
    r = Empty: r = Format(99.995, "0%"): P r
    r = Empty: r = Format(0.004, "0%"): P r
    r = Empty: r = Format(-0.004, "0%"): P r
    r = Empty: r = Format(100, "0%"): P r
    r = Empty: r = Format(0, "0.00%"): P r
    r = Empty: r = Format(1, "0.00%"): P r
    r = Empty: r = Format(-1, "0.00%"): P r
    r = Empty: r = Format(0.5, "0.00%"): P r
    r = Empty: r = Format(-0.5, "0.00%"): P r
    r = Empty: r = Format(1234.567, "0.00%"): P r
    r = Empty: r = Format(-1234.567, "0.00%"): P r
    r = Empty: r = Format(1234567.891, "0.00%"): P r
    r = Empty: r = Format(0.00012345, "0.00%"): P r
    r = Empty: r = Format(1E+15, "0.00%"): P r
    r = Empty: r = Format(1.5E+20, "0.00%"): P r
    r = Empty: r = Format(99.995, "0.00%"): P r
    r = Empty: r = Format(0.004, "0.00%"): P r
    r = Empty: r = Format(-0.004, "0.00%"): P r
    r = Empty: r = Format(100, "0.00%"): P r
    r = Empty: r = Format(0, "0.0E+00"): P r
    r = Empty: r = Format(1, "0.0E+00"): P r
    r = Empty: r = Format(-1, "0.0E+00"): P r
    r = Empty: r = Format(0.5, "0.0E+00"): P r
    r = Empty: r = Format(-0.5, "0.0E+00"): P r
    r = Empty: r = Format(1234.567, "0.0E+00"): P r
    r = Empty: r = Format(-1234.567, "0.0E+00"): P r
    r = Empty: r = Format(1234567.891, "0.0E+00"): P r
    r = Empty: r = Format(0.00012345, "0.0E+00"): P r
    r = Empty: r = Format(1E+15, "0.0E+00"): P r
    r = Empty: r = Format(1.5E+20, "0.0E+00"): P r
    r = Empty: r = Format(99.995, "0.0E+00"): P r
    r = Empty: r = Format(0.004, "0.0E+00"): P r
    r = Empty: r = Format(-0.004, "0.0E+00"): P r
    r = Empty: r = Format(100, "0.0E+00"): P r
    Format_Number3 = Done()
End Function

Public Function Format_Number4() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Format(0, "0.00e-00"): P r
    r = Empty: r = Format(1, "0.00e-00"): P r
    r = Empty: r = Format(-1, "0.00e-00"): P r
    r = Empty: r = Format(0.5, "0.00e-00"): P r
    r = Empty: r = Format(-0.5, "0.00e-00"): P r
    r = Empty: r = Format(1234.567, "0.00e-00"): P r
    r = Empty: r = Format(-1234.567, "0.00e-00"): P r
    r = Empty: r = Format(1234567.891, "0.00e-00"): P r
    r = Empty: r = Format(0.00012345, "0.00e-00"): P r
    r = Empty: r = Format(1E+15, "0.00e-00"): P r
    r = Empty: r = Format(1.5E+20, "0.00e-00"): P r
    r = Empty: r = Format(99.995, "0.00e-00"): P r
    r = Empty: r = Format(0.004, "0.00e-00"): P r
    r = Empty: r = Format(-0.004, "0.00e-00"): P r
    r = Empty: r = Format(100, "0.00e-00"): P r
    r = Empty: r = Format(0, "##0.0E+0"): P r
    r = Empty: r = Format(1, "##0.0E+0"): P r
    r = Empty: r = Format(-1, "##0.0E+0"): P r
    r = Empty: r = Format(0.5, "##0.0E+0"): P r
    r = Empty: r = Format(-0.5, "##0.0E+0"): P r
    r = Empty: r = Format(1234.567, "##0.0E+0"): P r
    r = Empty: r = Format(-1234.567, "##0.0E+0"): P r
    r = Empty: r = Format(1234567.891, "##0.0E+0"): P r
    r = Empty: r = Format(0.00012345, "##0.0E+0"): P r
    r = Empty: r = Format(1E+15, "##0.0E+0"): P r
    r = Empty: r = Format(1.5E+20, "##0.0E+0"): P r
    r = Empty: r = Format(99.995, "##0.0E+0"): P r
    r = Empty: r = Format(0.004, "##0.0E+0"): P r
    r = Empty: r = Format(-0.004, "##0.0E+0"): P r
    r = Empty: r = Format(100, "##0.0E+0"): P r
    r = Empty: r = Format(0, "00000"): P r
    r = Empty: r = Format(1, "00000"): P r
    r = Empty: r = Format(-1, "00000"): P r
    r = Empty: r = Format(0.5, "00000"): P r
    r = Empty: r = Format(-0.5, "00000"): P r
    r = Empty: r = Format(1234.567, "00000"): P r
    r = Empty: r = Format(-1234.567, "00000"): P r
    r = Empty: r = Format(1234567.891, "00000"): P r
    r = Empty: r = Format(0.00012345, "00000"): P r
    r = Empty: r = Format(1E+15, "00000"): P r
    r = Empty: r = Format(1.5E+20, "00000"): P r
    r = Empty: r = Format(99.995, "00000"): P r
    r = Empty: r = Format(0.004, "00000"): P r
    r = Empty: r = Format(-0.004, "00000"): P r
    r = Empty: r = Format(100, "00000"): P r
    r = Empty: r = Format(0, "#,#"): P r
    r = Empty: r = Format(1, "#,#"): P r
    r = Empty: r = Format(-1, "#,#"): P r
    r = Empty: r = Format(0.5, "#,#"): P r
    r = Empty: r = Format(-0.5, "#,#"): P r
    r = Empty: r = Format(1234.567, "#,#"): P r
    r = Empty: r = Format(-1234.567, "#,#"): P r
    r = Empty: r = Format(1234567.891, "#,#"): P r
    r = Empty: r = Format(0.00012345, "#,#"): P r
    r = Empty: r = Format(1E+15, "#,#"): P r
    r = Empty: r = Format(1.5E+20, "#,#"): P r
    r = Empty: r = Format(99.995, "#,#"): P r
    r = Empty: r = Format(0.004, "#,#"): P r
    r = Empty: r = Format(-0.004, "#,#"): P r
    r = Empty: r = Format(100, "#,#"): P r
    r = Empty: r = Format(0, "0,"): P r
    r = Empty: r = Format(1, "0,"): P r
    r = Empty: r = Format(-1, "0,"): P r
    r = Empty: r = Format(0.5, "0,"): P r
    r = Empty: r = Format(1234.567, "0,"): P r
    r = Empty: r = Format(-1234.567, "0,"): P r
    r = Empty: r = Format(1E+15, "0,"): P r
    r = Empty: r = Format(0.004, "0,"): P r
    r = Empty: r = Format(1, "0.0,"): P r
    r = Empty: r = Format(-1, "0.0,"): P r
    r = Empty: r = Format(1234.567, "0.0,"): P r
    r = Empty: r = Format(0.00012345, "0.0,"): P r
    r = Empty: r = Format(99.995, "0.0,"): P r
    r = Empty: r = Format(100, "0.0,"): P r
    r = Empty: r = Format(1, "#,##0,,"): P r
    r = Empty: r = Format(-1, "#,##0,,"): P r
    r = Empty: r = Format(-0.5, "#,##0,,"): P r
    r = Empty: r = Format(1234.567, "#,##0,,"): P r
    r = Empty: r = Format(1234567.891, "#,##0,,"): P r
    r = Empty: r = Format(1.5E+20, "#,##0,,"): P r
    r = Empty: r = Format(-0.004, "#,##0,,"): P r
    r = Empty: r = Format(0, "$#,##0.00"): P r
    r = Empty: r = Format(1, "$#,##0.00"): P r
    r = Empty: r = Format(-1, "$#,##0.00"): P r
    r = Empty: r = Format(0.5, "$#,##0.00"): P r
    r = Empty: r = Format(1234.567, "$#,##0.00"): P r
    r = Empty: r = Format(-1234.567, "$#,##0.00"): P r
    r = Empty: r = Format(1E+15, "$#,##0.00"): P r
    r = Empty: r = Format(0.004, "$#,##0.00"): P r
    r = Empty: r = Format(1, "0.00;(0.00)"): P r
    r = Empty: r = Format(-1, "0.00;(0.00)"): P r
    r = Empty: r = Format(1234.567, "0.00;(0.00)"): P r
    r = Empty: r = Format(0.00012345, "0.00;(0.00)"): P r
    r = Empty: r = Format(99.995, "0.00;(0.00)"): P r
    r = Empty: r = Format(100, "0.00;(0.00)"): P r
    r = Empty: r = Format(1, "0.00;(0.00);zero"): P r
    r = Empty: r = Format(-1, "0.00;(0.00);zero"): P r
    r = Empty: r = Format(-0.5, "0.00;(0.00);zero"): P r
    r = Empty: r = Format(1234.567, "0.00;(0.00);zero"): P r
    r = Empty: r = Format(1234567.891, "0.00;(0.00);zero"): P r
    Format_Number4 = Done()
End Function

Public Function Format_Number5() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Format(1.5E+20, "0.00;(0.00);zero"): P r
    r = Empty: r = Format(-0.004, "0.00;(0.00);zero"): P r
    r = Empty: r = Format(0, "0;;zero"): P r
    r = Empty: r = Format(1, "0;;zero"): P r
    r = Empty: r = Format(-1, "0;;zero"): P r
    r = Empty: r = Format(0.5, "0;;zero"): P r
    r = Empty: r = Format(1234.567, "0;;zero"): P r
    r = Empty: r = Format(-1234.567, "0;;zero"): P r
    r = Empty: r = Format(1E+15, "0;;zero"): P r
    r = Empty: r = Format(0.004, "0;;zero"): P r
    r = Empty: r = Format(1, ";;"): P r
    r = Empty: r = Format(-1, ";;"): P r
    r = Empty: r = Format(1234.567, ";;"): P r
    r = Empty: r = Format(0.00012345, ";;"): P r
    r = Empty: r = Format(99.995, ";;"): P r
    r = Empty: r = Format(100, ";;"): P r
    r = Empty: r = Format(1, "0;-0;;""text"""): P r
    r = Empty: r = Format(-1, "0;-0;;""text"""): P r
    r = Empty: r = Format(-0.5, "0;-0;;""text"""): P r
    r = Empty: r = Format(1234.567, "0;-0;;""text"""): P r
    r = Empty: r = Format(1234567.891, "0;-0;;""text"""): P r
    r = Empty: r = Format(1.5E+20, "0;-0;;""text"""): P r
    r = Empty: r = Format(-0.004, "0;-0;;""text"""): P r
    r = Empty: r = Format(0, """a""0""b"""): P r
    r = Empty: r = Format(1, """a""0""b"""): P r
    r = Empty: r = Format(-1, """a""0""b"""): P r
    r = Empty: r = Format(0.5, """a""0""b"""): P r
    r = Empty: r = Format(1234.567, """a""0""b"""): P r
    r = Empty: r = Format(-1234.567, """a""0""b"""): P r
    r = Empty: r = Format(1E+15, """a""0""b"""): P r
    r = Empty: r = Format(0.004, """a""0""b"""): P r
    r = Empty: r = Format(1, "\a0\b"): P r
    r = Empty: r = Format(-1, "\a0\b"): P r
    r = Empty: r = Format(1234.567, "\a0\b"): P r
    r = Empty: r = Format(0.00012345, "\a0\b"): P r
    r = Empty: r = Format(99.995, "\a0\b"): P r
    r = Empty: r = Format(100, "\a0\b"): P r
    r = Empty: r = Format(1, "0 \#"): P r
    r = Empty: r = Format(-1, "0 \#"): P r
    r = Empty: r = Format(-0.5, "0 \#"): P r
    r = Empty: r = Format(1234.567, "0 \#"): P r
    r = Empty: r = Format(1234567.891, "0 \#"): P r
    r = Empty: r = Format(1.5E+20, "0 \#"): P r
    r = Empty: r = Format(-0.004, "0 \#"): P r
    r = Empty: r = Format(0, "000-000"): P r
    r = Empty: r = Format(1, "000-000"): P r
    r = Empty: r = Format(-1, "000-000"): P r
    r = Empty: r = Format(0.5, "000-000"): P r
    r = Empty: r = Format(1234.567, "000-000"): P r
    r = Empty: r = Format(-1234.567, "000-000"): P r
    r = Empty: r = Format(1E+15, "000-000"): P r
    r = Empty: r = Format(0.004, "000-000"): P r
    r = Empty: r = Format(1, "(0)"): P r
    r = Empty: r = Format(-1, "(0)"): P r
    r = Empty: r = Format(1234.567, "(0)"): P r
    r = Empty: r = Format(0.00012345, "(0)"): P r
    r = Empty: r = Format(99.995, "(0)"): P r
    r = Empty: r = Format(100, "(0)"): P r
    r = Empty: r = Format(1, "-0"): P r
    r = Empty: r = Format(-1, "-0"): P r
    r = Empty: r = Format(-0.5, "-0"): P r
    r = Empty: r = Format(1234.567, "-0"): P r
    r = Empty: r = Format(1234567.891, "-0"): P r
    r = Empty: r = Format(1.5E+20, "-0"): P r
    r = Empty: r = Format(-0.004, "-0"): P r
    r = Empty: r = Format(0, "+0;-0"): P r
    r = Empty: r = Format(1, "+0;-0"): P r
    r = Empty: r = Format(-1, "+0;-0"): P r
    r = Empty: r = Format(0.5, "+0;-0"): P r
    r = Empty: r = Format(1234.567, "+0;-0"): P r
    r = Empty: r = Format(-1234.567, "+0;-0"): P r
    r = Empty: r = Format(1E+15, "+0;-0"): P r
    r = Empty: r = Format(0.004, "+0;-0"): P r
    r = Empty: r = Format(1, "0.0.0"): P r
    r = Empty: r = Format(-1, "0.0.0"): P r
    r = Empty: r = Format(1234.567, "0.0.0"): P r
    r = Empty: r = Format(0.00012345, "0.0.0"): P r
    r = Empty: r = Format(99.995, "0.0.0"): P r
    r = Empty: r = Format(100, "0.0.0"): P r
    r = Empty: r = Format(1, "0..0"): P r
    r = Empty: r = Format(-1, "0..0"): P r
    r = Empty: r = Format(-0.5, "0..0"): P r
    r = Empty: r = Format(1234.567, "0..0"): P r
    r = Empty: r = Format(1234567.891, "0..0"): P r
    r = Empty: r = Format(1.5E+20, "0..0"): P r
    r = Empty: r = Format(-0.004, "0..0"): P r
    r = Empty: r = Format(0, "#,##0.00 \E"): P r
    r = Empty: r = Format(1, "#,##0.00 \E"): P r
    r = Empty: r = Format(-1, "#,##0.00 \E"): P r
    r = Empty: r = Format(0.5, "#,##0.00 \E"): P r
    r = Empty: r = Format(1234.567, "#,##0.00 \E"): P r
    r = Empty: r = Format(-1234.567, "#,##0.00 \E"): P r
    r = Empty: r = Format(1E+15, "#,##0.00 \E"): P r
    r = Empty: r = Format(0.004, "#,##0.00 \E"): P r
    r = Empty: r = Format(1, "0 ""%"""): P r
    r = Empty: r = Format(-1, "0 ""%"""): P r
    r = Empty: r = Format(1234.567, "0 ""%"""): P r
    r = Empty: r = Format(0.00012345, "0 ""%"""): P r
    r = Empty: r = Format(99.995, "0 ""%"""): P r
    r = Empty: r = Format(100, "0 ""%"""): P r
    Format_Number5 = Done()
End Function

Public Function Format_Number6() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Format(1, "%0"): P r
    r = Empty: r = Format(-1, "%0"): P r
    r = Empty: r = Format(-0.5, "%0"): P r
    r = Empty: r = Format(1234.567, "%0"): P r
    r = Empty: r = Format(1234567.891, "%0"): P r
    r = Empty: r = Format(1.5E+20, "%0"): P r
    r = Empty: r = Format(-0.004, "%0"): P r
    r = Empty: r = Format(0, "0%0"): P r
    r = Empty: r = Format(1, "0%0"): P r
    r = Empty: r = Format(-1, "0%0"): P r
    r = Empty: r = Format(0.5, "0%0"): P r
    r = Empty: r = Format(1234.567, "0%0"): P r
    r = Empty: r = Format(-1234.567, "0%0"): P r
    r = Empty: r = Format(1E+15, "0%0"): P r
    r = Empty: r = Format(0.004, "0%0"): P r
    r = Empty: r = Format(1, "0E+0"): P r
    r = Empty: r = Format(-1, "0E+0"): P r
    r = Empty: r = Format(1234.567, "0E+0"): P r
    r = Empty: r = Format(0.00012345, "0E+0"): P r
    r = Empty: r = Format(99.995, "0E+0"): P r
    r = Empty: r = Format(100, "0E+0"): P r
    r = Empty: r = Format(1, "#E+##"): P r
    r = Empty: r = Format(-1, "#E+##"): P r
    r = Empty: r = Format(-0.5, "#E+##"): P r
    r = Empty: r = Format(1234.567, "#E+##"): P r
    r = Empty: r = Format(1234567.891, "#E+##"): P r
    r = Empty: r = Format(1.5E+20, "#E+##"): P r
    r = Empty: r = Format(-0.004, "#E+##"): P r
    r = Empty: r = Format(0, "0:0"): P r
    r = Empty: r = Format(1, "0:0"): P r
    r = Empty: r = Format(-1, "0:0"): P r
    r = Empty: r = Format(0.5, "0:0"): P r
    r = Empty: r = Format(1234.567, "0:0"): P r
    r = Empty: r = Format(-1234.567, "0:0"): P r
    r = Empty: r = Format(1E+15, "0:0"): P r
    r = Empty: r = Format(0.004, "0:0"): P r
    r = Empty: r = Format(1, "0/0"): P r
    r = Empty: r = Format(-1, "0/0"): P r
    r = Empty: r = Format(1234.567, "0/0"): P r
    r = Empty: r = Format(0.00012345, "0/0"): P r
    r = Empty: r = Format(99.995, "0/0"): P r
    r = Empty: r = Format(100, "0/0"): P r
    r = Empty: r = Format(1, "@"): P r
    r = Empty: r = Format(-1, "@"): P r
    r = Empty: r = Format(-0.5, "@"): P r
    r = Empty: r = Format(1234.567, "@"): P r
    r = Empty: r = Format(1234567.891, "@"): P r
    r = Empty: r = Format(1.5E+20, "@"): P r
    r = Empty: r = Format(-0.004, "@"): P r
    r = Empty: r = Format(0, "&"): P r
    r = Empty: r = Format(1, "&"): P r
    r = Empty: r = Format(-1, "&"): P r
    r = Empty: r = Format(0.5, "&"): P r
    r = Empty: r = Format(1234.567, "&"): P r
    r = Empty: r = Format(-1234.567, "&"): P r
    r = Empty: r = Format(1E+15, "&"): P r
    r = Empty: r = Format(0.004, "&"): P r
    r = Empty: r = Format(1, "abc"): P r
    r = Empty: r = Format(-1, "abc"): P r
    r = Empty: r = Format(1234.567, "abc"): P r
    r = Empty: r = Format(0.00012345, "abc"): P r
    r = Empty: r = Format(99.995, "abc"): P r
    r = Empty: r = Format(100, "abc"): P r
    r = Empty: r = Format(1, "0 abc"): P r
    r = Empty: r = Format(-1, "0 abc"): P r
    r = Empty: r = Format(-0.5, "0 abc"): P r
    r = Empty: r = Format(1234.567, "0 abc"): P r
    r = Empty: r = Format(1234567.891, "0 abc"): P r
    r = Empty: r = Format(1.5E+20, "0 abc"): P r
    r = Empty: r = Format(-0.004, "0 abc"): P r
    r = Empty: r = Format(0, "m"): P r
    r = Empty: r = Format(1, "m"): P r
    r = Empty: r = Format(-1, "m"): P r
    r = Empty: r = Format(0.5, "m"): P r
    r = Empty: r = Format(1234.567, "m"): P r
    r = Empty: r = Format(-1234.567, "m"): P r
    r = Empty: r = Format(1E+15, "m"): P r
    r = Empty: r = Format(0.004, "m"): P r
    r = Empty: r = Format(1, "!0"): P r
    r = Empty: r = Format(-1, "!0"): P r
    r = Empty: r = Format(1234.567, "!0"): P r
    r = Empty: r = Format(0.00012345, "!0"): P r
    r = Empty: r = Format(99.995, "!0"): P r
    r = Empty: r = Format(100, "!0"): P r
    r = Empty: r = Format(1, "*x0"): P r
    r = Empty: r = Format(-1, "*x0"): P r
    r = Empty: r = Format(-0.5, "*x0"): P r
    r = Empty: r = Format(1234.567, "*x0"): P r
    r = Empty: r = Format(1234567.891, "*x0"): P r
    r = Empty: r = Format(1.5E+20, "*x0"): P r
    r = Empty: r = Format(-0.004, "*x0"): P r
    r = Empty: r = Format(0, "_x0"): P r
    r = Empty: r = Format(1, "_x0"): P r
    r = Empty: r = Format(-1, "_x0"): P r
    r = Empty: r = Format(0.5, "_x0"): P r
    r = Empty: r = Format(1234.567, "_x0"): P r
    r = Empty: r = Format(-1234.567, "_x0"): P r
    r = Empty: r = Format(1E+15, "_x0"): P r
    r = Empty: r = Format(0.004, "_x0"): P r
    r = Empty: r = Format(1, "[Red]0"): P r
    Format_Number6 = Done()
End Function

Public Function Format_Number7() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Format(-1, "[Red]0"): P r
    r = Empty: r = Format(1234.567, "[Red]0"): P r
    r = Empty: r = Format(0.00012345, "[Red]0"): P r
    r = Empty: r = Format(99.995, "[Red]0"): P r
    r = Empty: r = Format(100, "[Red]0"): P r
    r = Empty: r = Format(1, "0?"): P r
    r = Empty: r = Format(-1, "0?"): P r
    r = Empty: r = Format(-0.5, "0?"): P r
    r = Empty: r = Format(1234.567, "0?"): P r
    r = Empty: r = Format(1234567.891, "0?"): P r
    r = Empty: r = Format(1.5E+20, "0?"): P r
    r = Empty: r = Format(-0.004, "0?"): P r
    r = Empty: r = Format(0, "??0"): P r
    r = Empty: r = Format(1, "??0"): P r
    r = Empty: r = Format(-1, "??0"): P r
    r = Empty: r = Format(0.5, "??0"): P r
    r = Empty: r = Format(1234.567, "??0"): P r
    r = Empty: r = Format(-1234.567, "??0"): P r
    r = Empty: r = Format(1E+15, "??0"): P r
    r = Empty: r = Format(0.004, "??0"): P r
    r = Empty: r = Format(1, "0 " & ChrW(8364)): P r
    r = Empty: r = Format(-1, "0 " & ChrW(8364)): P r
    r = Empty: r = Format(1234.567, "0 " & ChrW(8364)): P r
    r = Empty: r = Format(0.00012345, "0 " & ChrW(8364)): P r
    r = Empty: r = Format(99.995, "0 " & ChrW(8364)): P r
    r = Empty: r = Format(100, "0 " & ChrW(8364)): P r
    r = Empty: r = Format(1, "0,0,0"): P r
    r = Empty: r = Format(-1, "0,0,0"): P r
    r = Empty: r = Format(-0.5, "0,0,0"): P r
    r = Empty: r = Format(1234.567, "0,0,0"): P r
    r = Empty: r = Format(1234567.891, "0,0,0"): P r
    r = Empty: r = Format(1.5E+20, "0,0,0"): P r
    r = Empty: r = Format(-0.004, "0,0,0"): P r
    r = Empty: r = Format(0, "0 , 0"): P r
    r = Empty: r = Format(1, "0 , 0"): P r
    r = Empty: r = Format(-1, "0 , 0"): P r
    r = Empty: r = Format(0.5, "0 , 0"): P r
    r = Empty: r = Format(1234.567, "0 , 0"): P r
    r = Empty: r = Format(-1234.567, "0 , 0"): P r
    r = Empty: r = Format(1E+15, "0 , 0"): P r
    r = Empty: r = Format(0.004, "0 , 0"): P r
    r = Empty: r = Format(1, "#,##0.###"): P r
    r = Empty: r = Format(-1, "#,##0.###"): P r
    r = Empty: r = Format(1234.567, "#,##0.###"): P r
    r = Empty: r = Format(0.00012345, "#,##0.###"): P r
    r = Empty: r = Format(99.995, "#,##0.###"): P r
    r = Empty: r = Format(100, "#,##0.###"): P r
    r = Empty: r = Format(1, "0.0#"): P r
    r = Empty: r = Format(-1, "0.0#"): P r
    r = Empty: r = Format(-0.5, "0.0#"): P r
    r = Empty: r = Format(1234.567, "0.0#"): P r
    r = Empty: r = Format(1234567.891, "0.0#"): P r
    r = Empty: r = Format(1.5E+20, "0.0#"): P r
    r = Empty: r = Format(-0.004, "0.0#"): P r
    r = Empty: r = Format(0, "0#"): P r
    r = Empty: r = Format(1, "0#"): P r
    r = Empty: r = Format(-1, "0#"): P r
    r = Empty: r = Format(0.5, "0#"): P r
    r = Empty: r = Format(1234.567, "0#"): P r
    r = Empty: r = Format(-1234.567, "0#"): P r
    r = Empty: r = Format(1E+15, "0#"): P r
    r = Empty: r = Format(0.004, "0#"): P r
    r = Empty: r = Format(1, "#0#"): P r
    r = Empty: r = Format(-1, "#0#"): P r
    r = Empty: r = Format(1234.567, "#0#"): P r
    r = Empty: r = Format(0.00012345, "#0#"): P r
    r = Empty: r = Format(99.995, "#0#"): P r
    r = Empty: r = Format(100, "#0#"): P r
    r = Empty: r = Format(1, "00.0"): P r
    r = Empty: r = Format(-1, "00.0"): P r
    r = Empty: r = Format(-0.5, "00.0"): P r
    r = Empty: r = Format(1234.567, "00.0"): P r
    r = Empty: r = Format(1234567.891, "00.0"): P r
    r = Empty: r = Format(1.5E+20, "00.0"): P r
    r = Empty: r = Format(-0.004, "00.0"): P r
    r = Empty: r = Format(0, """"""): P r
    r = Empty: r = Format(1, """"""): P r
    r = Empty: r = Format(-1, """"""): P r
    r = Empty: r = Format(0.5, """"""): P r
    r = Empty: r = Format(1234.567, """"""): P r
    r = Empty: r = Format(-1234.567, """"""): P r
    r = Empty: r = Format(1E+15, """"""): P r
    r = Empty: r = Format(0.004, """"""): P r
    r = Empty: r = Format(1, """x"""): P r
    r = Empty: r = Format(-1, """x"""): P r
    r = Empty: r = Format(1234.567, """x"""): P r
    r = Empty: r = Format(0.00012345, """x"""): P r
    r = Empty: r = Format(99.995, """x"""): P r
    r = Empty: r = Format(100, """x"""): P r
    r = Empty: r = Format(1, "\"): P r
    r = Empty: r = Format(-1, "\"): P r
    r = Empty: r = Format(-0.5, "\"): P r
    r = Empty: r = Format(1234.567, "\"): P r
    r = Empty: r = Format(1234567.891, "\"): P r
    r = Empty: r = Format(1.5E+20, "\"): P r
    r = Empty: r = Format(-0.004, "\"): P r
    r = Empty: r = Format(0, "0\"): P r
    r = Empty: r = Format(1, "0\"): P r
    r = Empty: r = Format(-1, "0\"): P r
    r = Empty: r = Format(0.5, "0\"): P r
    Format_Number7 = Done()
End Function

Public Function Format_Number8() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Format(1234.567, "0\"): P r
    r = Empty: r = Format(-1234.567, "0\"): P r
    r = Empty: r = Format(1E+15, "0\"): P r
    r = Empty: r = Format(0.004, "0\"): P r
    r = Empty: r = Format(1, """0"): P r
    r = Empty: r = Format(-1, """0"): P r
    r = Empty: r = Format(1234.567, """0"): P r
    r = Empty: r = Format(0.00012345, """0"): P r
    r = Empty: r = Format(99.995, """0"): P r
    r = Empty: r = Format(100, """0"): P r
    r = Empty: r = Format(1, "0;"): P r
    r = Empty: r = Format(-1, "0;"): P r
    r = Empty: r = Format(-0.5, "0;"): P r
    r = Empty: r = Format(1234.567, "0;"): P r
    r = Empty: r = Format(1234567.891, "0;"): P r
    r = Empty: r = Format(1.5E+20, "0;"): P r
    r = Empty: r = Format(-0.004, "0;"): P r
    r = Empty: r = Format(0, "0;0"): P r
    r = Empty: r = Format(1, "0;0"): P r
    r = Empty: r = Format(-1, "0;0"): P r
    r = Empty: r = Format(0.5, "0;0"): P r
    r = Empty: r = Format(1234.567, "0;0"): P r
    r = Empty: r = Format(-1234.567, "0;0"): P r
    r = Empty: r = Format(1E+15, "0;0"): P r
    r = Empty: r = Format(0.004, "0;0"): P r
    r = Empty: r = Format(1, "0;0;0;0"): P r
    r = Empty: r = Format(-1, "0;0;0;0"): P r
    r = Empty: r = Format(1234.567, "0;0;0;0"): P r
    r = Empty: r = Format(0.00012345, "0;0;0;0"): P r
    r = Empty: r = Format(99.995, "0;0;0;0"): P r
    r = Empty: r = Format(100, "0;0;0;0"): P r
    r = Empty: r = Format(1, "0.00;;zero"): P r
    r = Empty: r = Format(-1, "0.00;;zero"): P r
    r = Empty: r = Format(-0.5, "0.00;;zero"): P r
    r = Empty: r = Format(1234.567, "0.00;;zero"): P r
    r = Empty: r = Format(1234567.891, "0.00;;zero"): P r
    r = Empty: r = Format(1.5E+20, "0.00;;zero"): P r
    r = Empty: r = Format(-0.004, "0.00;;zero"): P r
    Format_Number8 = Done()
End Function

Public Function Format_NumberKinds1() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Format(5): P r
    r = Empty: r = Format(1.5): P r
    r = Empty: r = Format(1234567.5@): P r
    r = Empty: r = Format(CDec("1,50")): P r
    r = Empty: r = Format(True): P r
    r = Empty: r = Format(True, "0.0"): P r
    r = Empty: r = Format(True, "Yes/No"): P r
    r = Empty: r = Format(False, "On/Off"): P r
    r = Empty: r = Format(Null): P r
    r = Empty: r = Format(Null, "0"): P r
    r = Empty: r = Format(Empty): P r
    r = Empty: r = Format(Empty, "0.0"): P r
    r = Empty: r = Format("1234,5", "#,##0.00"): P r
    r = Empty: r = Format("1.234,5", "0"): P r
    r = Empty: r = Format("12.5", "0"): P r
    r = Empty: r = Format("abc", "0"): P r
    r = Empty: r = Format("", "0"): P r
    r = Empty: r = Format(CVErr(5), "0"): P r
    r = Empty: r = Format(1.5!, "0.0000000000"): P r
    r = Empty: r = Format(0.1!, "0.0000000000"): P r
    r = Empty: r = Format(0.1, "0.00000000000000000000"): P r
    r = Empty: r = Format(1/3, "0.00000000000000000000"): P r
    r = Empty: r = Format(1/3): P r
    r = Empty: r = Format(1E+20): P r
    r = Empty: r = Format(1E-10): P r
    r = Empty: r = Format(123456789012345678#, "0"): P r
    r = Empty: r = Format(1.7E+308, "0"): P r
    r = Empty: r = Format(1.7E+308, "0.0E+0"): P r
    r = Empty: r = Format(1E-300, "0.0"): P r
    r = Empty: r = Format(1E-300, "0.0E+0"): P r
    r = Empty: r = Format(0.5, "0"): P r
    r = Empty: r = Format(1.5, "0"): P r
    r = Empty: r = Format(2.5, "0"): P r
    r = Empty: r = Format(-0.5, "0"): P r
    r = Empty: r = Format(0.125, "0.00"): P r
    r = Empty: r = Format(0.375, "0.00"): P r
    r = Empty: r = Format(1.005, "0.00"): P r
    r = Empty: r = Format(2.675, "0.00"): P r
    r = Empty: r = Format(0.285, "0.00"): P r
    r = Empty: r = Format(1.45, "0.0"): P r
    Format_NumberKinds1 = Done()
End Function

Public Function Format_NumberKinds2() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Format(999.995, "#,##0.00"): P r
    r = Empty: r = Format(0.9999, "0.00%"): P r
    r = Empty: r = Format(9.995, "0.00E+00"): P r
    r = Empty: r = Format(CDec("0,125"), "0.00"): P r
    r = Empty: r = Format(0.125@, "0.00"): P r
    r = Empty: r = Format(9007199254740993^, "0"): P r
    r = Empty: r = Format(9007199254740993^, "#,##0"): P r
    r = Empty: r = Format(CDec("79228162514264337593543950335"), "#,##0"): P r
    r = Empty: r = Format(255, "General Number"): P r
    r = Empty: r = Format(5, "general number"): P r
    r = Empty: r = Format(5, "FIXED"): P r
    r = Empty: r = Format(5, " 0 "): P r
    r = Empty: r = Format(5, vbTab & "0"): P r
    Format_NumberKinds2 = Done()
End Function

Public Function Format_Date1() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "General Date"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "General Date"): P r
    r = Empty: r = Format(CDate(0.75), "General Date"): P r
    r = Empty: r = Format(CDate(-1.25), "General Date"): P r
    r = Empty: r = Format(CDate(36526), "General Date"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "Long Date"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "Long Date"): P r
    r = Empty: r = Format(CDate(0.75), "Long Date"): P r
    r = Empty: r = Format(CDate(-1.25), "Long Date"): P r
    r = Empty: r = Format(CDate(36526), "Long Date"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "Medium Date"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "Medium Date"): P r
    r = Empty: r = Format(CDate(0.75), "Medium Date"): P r
    r = Empty: r = Format(CDate(-1.25), "Medium Date"): P r
    r = Empty: r = Format(CDate(36526), "Medium Date"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "Short Date"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "Short Date"): P r
    r = Empty: r = Format(CDate(0.75), "Short Date"): P r
    r = Empty: r = Format(CDate(-1.25), "Short Date"): P r
    r = Empty: r = Format(CDate(36526), "Short Date"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "Long Time"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "Long Time"): P r
    r = Empty: r = Format(CDate(0.75), "Long Time"): P r
    r = Empty: r = Format(CDate(-1.25), "Long Time"): P r
    r = Empty: r = Format(CDate(36526), "Long Time"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "Medium Time"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "Medium Time"): P r
    r = Empty: r = Format(CDate(0.75), "Medium Time"): P r
    r = Empty: r = Format(CDate(-1.25), "Medium Time"): P r
    r = Empty: r = Format(CDate(36526), "Medium Time"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "Short Time"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "Short Time"): P r
    r = Empty: r = Format(CDate(0.75), "Short Time"): P r
    r = Empty: r = Format(CDate(-1.25), "Short Time"): P r
    r = Empty: r = Format(CDate(36526), "Short Time"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "c"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "c"): P r
    r = Empty: r = Format(CDate(0.75), "c"): P r
    r = Empty: r = Format(CDate(-1.25), "c"): P r
    r = Empty: r = Format(CDate(36526), "c"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "d"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "d"): P r
    r = Empty: r = Format(CDate(0.75), "d"): P r
    r = Empty: r = Format(CDate(-1.25), "d"): P r
    r = Empty: r = Format(CDate(36526), "d"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "dd"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "dd"): P r
    r = Empty: r = Format(CDate(0.75), "dd"): P r
    r = Empty: r = Format(CDate(-1.25), "dd"): P r
    r = Empty: r = Format(CDate(36526), "dd"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "ddd"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "ddd"): P r
    r = Empty: r = Format(CDate(0.75), "ddd"): P r
    r = Empty: r = Format(CDate(-1.25), "ddd"): P r
    r = Empty: r = Format(CDate(36526), "ddd"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "dddd"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "dddd"): P r
    r = Empty: r = Format(CDate(0.75), "dddd"): P r
    r = Empty: r = Format(CDate(-1.25), "dddd"): P r
    r = Empty: r = Format(CDate(36526), "dddd"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "ddddd"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "ddddd"): P r
    r = Empty: r = Format(CDate(0.75), "ddddd"): P r
    r = Empty: r = Format(CDate(-1.25), "ddddd"): P r
    r = Empty: r = Format(CDate(36526), "ddddd"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "dddddd"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "dddddd"): P r
    r = Empty: r = Format(CDate(0.75), "dddddd"): P r
    r = Empty: r = Format(CDate(-1.25), "dddddd"): P r
    r = Empty: r = Format(CDate(36526), "dddddd"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "w"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "w"): P r
    r = Empty: r = Format(CDate(0.75), "w"): P r
    r = Empty: r = Format(CDate(-1.25), "w"): P r
    r = Empty: r = Format(CDate(36526), "w"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "ww"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "ww"): P r
    r = Empty: r = Format(CDate(0.75), "ww"): P r
    r = Empty: r = Format(CDate(-1.25), "ww"): P r
    r = Empty: r = Format(CDate(36526), "ww"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "m"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "m"): P r
    r = Empty: r = Format(CDate(0.75), "m"): P r
    r = Empty: r = Format(CDate(-1.25), "m"): P r
    r = Empty: r = Format(CDate(36526), "m"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "mm"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "mm"): P r
    r = Empty: r = Format(CDate(0.75), "mm"): P r
    r = Empty: r = Format(CDate(-1.25), "mm"): P r
    r = Empty: r = Format(CDate(36526), "mm"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "mmm"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "mmm"): P r
    r = Empty: r = Format(CDate(0.75), "mmm"): P r
    r = Empty: r = Format(CDate(-1.25), "mmm"): P r
    r = Empty: r = Format(CDate(36526), "mmm"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "mmmm"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "mmmm"): P r
    r = Empty: r = Format(CDate(0.75), "mmmm"): P r
    r = Empty: r = Format(CDate(-1.25), "mmmm"): P r
    r = Empty: r = Format(CDate(36526), "mmmm"): P r
    Format_Date1 = Done()
End Function

Public Function Format_Date2() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "q"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "q"): P r
    r = Empty: r = Format(CDate(0.75), "q"): P r
    r = Empty: r = Format(CDate(-1.25), "q"): P r
    r = Empty: r = Format(CDate(36526), "q"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "y"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "y"): P r
    r = Empty: r = Format(CDate(0.75), "y"): P r
    r = Empty: r = Format(CDate(-1.25), "y"): P r
    r = Empty: r = Format(CDate(36526), "y"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "yy"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "yy"): P r
    r = Empty: r = Format(CDate(0.75), "yy"): P r
    r = Empty: r = Format(CDate(-1.25), "yy"): P r
    r = Empty: r = Format(CDate(36526), "yy"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "yyyy"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "yyyy"): P r
    r = Empty: r = Format(CDate(0.75), "yyyy"): P r
    r = Empty: r = Format(CDate(-1.25), "yyyy"): P r
    r = Empty: r = Format(CDate(36526), "yyyy"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "yyy"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "yyy"): P r
    r = Empty: r = Format(CDate(0.75), "yyy"): P r
    r = Empty: r = Format(CDate(-1.25), "yyy"): P r
    r = Empty: r = Format(CDate(36526), "yyy"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "h"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "h"): P r
    r = Empty: r = Format(CDate(0.75), "h"): P r
    r = Empty: r = Format(CDate(-1.25), "h"): P r
    r = Empty: r = Format(CDate(36526), "h"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "hh"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "hh"): P r
    r = Empty: r = Format(CDate(0.75), "hh"): P r
    r = Empty: r = Format(CDate(-1.25), "hh"): P r
    r = Empty: r = Format(CDate(36526), "hh"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "n"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "n"): P r
    r = Empty: r = Format(CDate(0.75), "n"): P r
    r = Empty: r = Format(CDate(-1.25), "n"): P r
    r = Empty: r = Format(CDate(36526), "n"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "nn"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "nn"): P r
    r = Empty: r = Format(CDate(0.75), "nn"): P r
    r = Empty: r = Format(CDate(-1.25), "nn"): P r
    r = Empty: r = Format(CDate(36526), "nn"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "s"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "s"): P r
    r = Empty: r = Format(CDate(0.75), "s"): P r
    r = Empty: r = Format(CDate(-1.25), "s"): P r
    r = Empty: r = Format(CDate(36526), "s"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "ss"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "ss"): P r
    r = Empty: r = Format(CDate(0.75), "ss"): P r
    r = Empty: r = Format(CDate(-1.25), "ss"): P r
    r = Empty: r = Format(CDate(36526), "ss"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "ttttt"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "ttttt"): P r
    r = Empty: r = Format(CDate(0.75), "ttttt"): P r
    r = Empty: r = Format(CDate(-1.25), "ttttt"): P r
    r = Empty: r = Format(CDate(36526), "ttttt"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "AM/PM"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "AM/PM"): P r
    r = Empty: r = Format(CDate(0.75), "AM/PM"): P r
    r = Empty: r = Format(CDate(-1.25), "AM/PM"): P r
    r = Empty: r = Format(CDate(36526), "AM/PM"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "am/pm"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "am/pm"): P r
    r = Empty: r = Format(CDate(0.75), "am/pm"): P r
    r = Empty: r = Format(CDate(-1.25), "am/pm"): P r
    r = Empty: r = Format(CDate(36526), "am/pm"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "A/P"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "A/P"): P r
    r = Empty: r = Format(CDate(0.75), "A/P"): P r
    r = Empty: r = Format(CDate(-1.25), "A/P"): P r
    r = Empty: r = Format(CDate(36526), "A/P"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "a/p"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "a/p"): P r
    r = Empty: r = Format(CDate(0.75), "a/p"): P r
    r = Empty: r = Format(CDate(-1.25), "a/p"): P r
    r = Empty: r = Format(CDate(36526), "a/p"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "AMPM"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "AMPM"): P r
    r = Empty: r = Format(CDate(0.75), "AMPM"): P r
    r = Empty: r = Format(CDate(-1.25), "AMPM"): P r
    r = Empty: r = Format(CDate(36526), "AMPM"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "dd/mm/yyyy"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "dd/mm/yyyy"): P r
    r = Empty: r = Format(CDate(0.75), "dd/mm/yyyy"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "dd.mm.yyyy"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "dd.mm.yyyy"): P r
    r = Empty: r = Format(CDate(0.75), "dd.mm.yyyy"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "dd-mm-yyyy hh:mm:ss"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "dd-mm-yyyy hh:mm:ss"): P r
    r = Empty: r = Format(CDate(0.75), "dd-mm-yyyy hh:mm:ss"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "hh:mm"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "hh:mm"): P r
    r = Empty: r = Format(CDate(0.75), "hh:mm"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "h:mm:ss AM/PM"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "h:mm:ss AM/PM"): P r
    r = Empty: r = Format(CDate(0.75), "h:mm:ss AM/PM"): P r
    Format_Date2 = Done()
End Function

Public Function Format_Date3() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "mm:ss"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "mm:ss"): P r
    r = Empty: r = Format(CDate(0.75), "mm:ss"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "m/d/yy h:mm"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "m/d/yy h:mm"): P r
    r = Empty: r = Format(CDate(0.75), "m/d/yy h:mm"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "hh:nn:ss"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "hh:nn:ss"): P r
    r = Empty: r = Format(CDate(0.75), "hh:nn:ss"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "h:n:s"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "h:n:s"): P r
    r = Empty: r = Format(CDate(0.75), "h:n:s"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "hhmmss"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "hhmmss"): P r
    r = Empty: r = Format(CDate(0.75), "hhmmss"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "yyyymmdd"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "yyyymmdd"): P r
    r = Empty: r = Format(CDate(0.75), "yyyymmdd"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "yyyymmddhhmmss"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "yyyymmddhhmmss"): P r
    r = Empty: r = Format(CDate(0.75), "yyyymmddhhmmss"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "yyyy-mm-dd\Thh:nn:ss"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "yyyy-mm-dd\Thh:nn:ss"): P r
    r = Empty: r = Format(CDate(0.75), "yyyy-mm-dd\Thh:nn:ss"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "d mmmm yyyy"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "d mmmm yyyy"): P r
    r = Empty: r = Format(CDate(0.75), "d mmmm yyyy"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "dddd, d. mmmm yyyy"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "dddd, d. mmmm yyyy"): P r
    r = Empty: r = Format(CDate(0.75), "dddd, d. mmmm yyyy"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "hh ""Uhr"""): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "hh ""Uhr"""): P r
    r = Empty: r = Format(CDate(0.75), "hh ""Uhr"""): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "mmm-yy"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "mmm-yy"): P r
    r = Empty: r = Format(CDate(0.75), "mmm-yy"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "ddmmyy"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "ddmmyy"): P r
    r = Empty: r = Format(CDate(0.75), "ddmmyy"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "d/m"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "d/m"): P r
    r = Empty: r = Format(CDate(0.75), "d/m"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "D"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "D"): P r
    r = Empty: r = Format(CDate(0.75), "D"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "DD.MM.YYYY"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "DD.MM.YYYY"): P r
    r = Empty: r = Format(CDate(0.75), "DD.MM.YYYY"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "HH:MM"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "HH:MM"): P r
    r = Empty: r = Format(CDate(0.75), "HH:MM"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "tt"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "tt"): P r
    r = Empty: r = Format(CDate(0.75), "tt"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "TT.MM.JJJJ"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "TT.MM.JJJJ"): P r
    r = Empty: r = Format(CDate(0.75), "TT.MM.JJJJ"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "yyyyy"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "yyyyy"): P r
    r = Empty: r = Format(CDate(0.75), "yyyyy"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "ddddddd"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "ddddddd"): P r
    r = Empty: r = Format(CDate(0.75), "ddddddd"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "mmmmm"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "mmmmm"): P r
    r = Empty: r = Format(CDate(0.75), "mmmmm"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "hhh"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "hhh"): P r
    r = Empty: r = Format(CDate(0.75), "hhh"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "sss"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "sss"): P r
    r = Empty: r = Format(CDate(0.75), "sss"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "nnn"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "nnn"): P r
    r = Empty: r = Format(CDate(0.75), "nnn"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "www"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "www"): P r
    r = Empty: r = Format(CDate(0.75), "www"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "qq"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "qq"): P r
    r = Empty: r = Format(CDate(0.75), "qq"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "mm"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "mm"): P r
    r = Empty: r = Format(CDate(0.75), "mm"): P r
    r = Empty: r = Format(CDate(-1.25), "mm"): P r
    r = Empty: r = Format(CDate(36526), "mm"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "h mm"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "h mm"): P r
    r = Empty: r = Format(CDate(0.75), "h mm"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "s mm"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "s mm"): P r
    r = Empty: r = Format(CDate(0.75), "s mm"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "mm s"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "mm s"): P r
    r = Empty: r = Format(CDate(0.75), "mm s"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "h ""x"" mm"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "h ""x"" mm"): P r
    r = Empty: r = Format(CDate(0.75), "h ""x"" mm"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "hh:mm:ss.000"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "hh:mm:ss.000"): P r
    Format_Date3 = Done()
End Function

Public Function Format_Date4() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Format(CDate(0.75), "hh:mm:ss.000"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "0"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "0"): P r
    r = Empty: r = Format(CDate(0.75), "0"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "0.00"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "0.00"): P r
    r = Empty: r = Format(CDate(0.75), "0.00"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "#"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "#"): P r
    r = Empty: r = Format(CDate(0.75), "#"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "yyyy;x"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "yyyy;x"): P r
    r = Empty: r = Format(CDate(0.75), "yyyy;x"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "dd""d"""): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "dd""d"""): P r
    r = Empty: r = Format(CDate(0.75), "dd""d"""): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "\d"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "\d"): P r
    r = Empty: r = Format(CDate(0.75), "\d"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "x"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "x"): P r
    r = Empty: r = Format(CDate(0.75), "x"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "dd e"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "dd e"): P r
    r = Empty: r = Format(CDate(0.75), "dd e"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "h a"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "h a"): P r
    r = Empty: r = Format(CDate(0.75), "h a"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "[h]:mm"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "[h]:mm"): P r
    r = Empty: r = Format(CDate(0.75), "[h]:mm"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "h:mm A/P"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "h:mm A/P"): P r
    r = Empty: r = Format(CDate(0.75), "h:mm A/P"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "hh.mm"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "hh.mm"): P r
    r = Empty: r = Format(CDate(0.75), "hh.mm"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "mm/dd"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "mm/dd"): P r
    r = Empty: r = Format(CDate(0.75), "mm/dd"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "dd/mm/yyyy hh:mm;@"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "dd/mm/yyyy hh:mm;@"): P r
    r = Empty: r = Format(CDate(0.75), "dd/mm/yyyy hh:mm;@"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "c d"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "c d"): P r
    r = Empty: r = Format(CDate(0.75), "c d"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "ddd dd"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "ddd dd"): P r
    r = Empty: r = Format(CDate(0.75), "ddd dd"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "w q"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "w q"): P r
    r = Empty: r = Format(CDate(0.75), "w q"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "z"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "z"): P r
    r = Empty: r = Format(CDate(0.75), "z"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "/"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "/"): P r
    r = Empty: r = Format(CDate(0.75), "/"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, ":"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, ":"): P r
    r = Empty: r = Format(CDate(0.75), ":"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "d:"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "d:"): P r
    r = Empty: r = Format(CDate(0.75), "d:"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "d,m"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "d,m"): P r
    r = Empty: r = Format(CDate(0.75), "d,m"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "d.0"): P r
    r = Empty: r = Format(#12/31/1999 11:59:59 PM#, "d.0"): P r
    r = Empty: r = Format(CDate(0.75), "d.0"): P r
    Format_Date4 = Done()
End Function

Public Function Format_DateKinds() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Format(36526.5, "dd.mm.yyyy hh:nn"): P r
    r = Empty: r = Format("1.2.2003", "dd/mm/yy"): P r
    r = Empty: r = Format("12:30", "hh.nn"): P r
    r = Empty: r = Format("5", "dd.mm.yyyy"): P r
    r = Empty: r = Format("abc", "dd.mm.yyyy"): P r
    r = Empty: r = Format(#1/2/2003#, "General Number"): P r
    r = Empty: r = Format(#1/2/2003#, "Standard"): P r
    r = Empty: r = Format(#1/2/2003#, "Yes/No"): P r
    r = Empty: r = Format(#1/2/2003#): P r
    r = Empty: r = Format(#1/2/2003#, ""): P r
    r = Empty: r = Format(#1/2/2003 6:00:00 AM#): P r
    r = Empty: r = Format(Null, "dd"): P r
    r = Empty: r = Format(Empty, "dd.mm.yyyy"): P r
    r = Empty: r = Format(True, "dd.mm.yyyy"): P r
    r = Empty: r = Format(2958466, "yyyy"): P r
    r = Empty: r = Format(-657435, "yyyy"): P r
    r = Empty: r = Format(1.5@, "hh:mm"): P r
    r = Empty: r = Format(#12/31/2003#, "ww"): P r
    r = Empty: r = Format(#12/31/2003#, "ww", vbMonday, vbFirstFourDays): P r
    r = Empty: r = Format(#1/2/2003#, "w", vbMonday): P r
    r = Empty: r = Format(#1/2/2003 11:59:59 PM#, "h AM/PM"): P r
    r = Empty: r = Format(#12:00:00 AM#, "h AM/PM"): P r
    r = Empty: r = Format(#12:00:00 PM#, "h AM/PM"): P r
    r = Empty: r = Format(0.9999999, "hh:nn:ss"): P r
    r = Empty: r = Format(36526.9999999, "dd.mm.yyyy hh:nn:ss"): P r
    r = Empty: r = Format(#1/2/0100#, "yyyy yy y"): P r
    r = Empty: r = Format(#1/2/2003#, "ddddd ttttt"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 AM#, "ddddd ttttt"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 PM#, "ttttt"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 PM#, "hh:mm:ss AM/PM"): P r
    r = Empty: r = Format(#1/2/2003 4:05:06 PM#, "c"): P r
    r = Empty: r = Format(CDate(0), "c"): P r
    r = Empty: r = Format(CDate(5), "c"): P r
    Format_DateKinds = Done()
End Function

Public Function Format_Text1() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Format("abc", "@"): P r
    r = Empty: r = Format("", "@"): P r
    r = Empty: r = Format("12", "@"): P r
    r = Empty: r = Format("Aä", "@"): P r
    r = Empty: r = Format(Null, "@"): P r
    r = Empty: r = Format("abcdefgh", "@"): P r
    r = Empty: r = Format("abc", "@@@@@"): P r
    r = Empty: r = Format("", "@@@@@"): P r
    r = Empty: r = Format("12", "@@@@@"): P r
    r = Empty: r = Format("Aä", "@@@@@"): P r
    r = Empty: r = Format(Null, "@@@@@"): P r
    r = Empty: r = Format("abcdefgh", "@@@@@"): P r
    r = Empty: r = Format("abc", "&"): P r
    r = Empty: r = Format("", "&"): P r
    r = Empty: r = Format("12", "&"): P r
    r = Empty: r = Format("Aä", "&"): P r
    r = Empty: r = Format(Null, "&"): P r
    r = Empty: r = Format("abcdefgh", "&"): P r
    r = Empty: r = Format("abc", "&&&&&"): P r
    r = Empty: r = Format("", "&&&&&"): P r
    r = Empty: r = Format("12", "&&&&&"): P r
    r = Empty: r = Format("Aä", "&&&&&"): P r
    r = Empty: r = Format(Null, "&&&&&"): P r
    r = Empty: r = Format("abcdefgh", "&&&&&"): P r
    r = Empty: r = Format("abc", "!@@@@@"): P r
    r = Empty: r = Format("", "!@@@@@"): P r
    r = Empty: r = Format("12", "!@@@@@"): P r
    r = Empty: r = Format("Aä", "!@@@@@"): P r
    r = Empty: r = Format(Null, "!@@@@@"): P r
    r = Empty: r = Format("abcdefgh", "!@@@@@"): P r
    r = Empty: r = Format("abc", "!&&&&&"): P r
    r = Empty: r = Format("", "!&&&&&"): P r
    r = Empty: r = Format("12", "!&&&&&"): P r
    r = Empty: r = Format("Aä", "!&&&&&"): P r
    r = Empty: r = Format(Null, "!&&&&&"): P r
    r = Empty: r = Format("abcdefgh", "!&&&&&"): P r
    r = Empty: r = Format("abc", ">"): P r
    r = Empty: r = Format("", ">"): P r
    r = Empty: r = Format("12", ">"): P r
    r = Empty: r = Format("Aä", ">"): P r
    r = Empty: r = Format(Null, ">"): P r
    r = Empty: r = Format("abcdefgh", ">"): P r
    r = Empty: r = Format("abc", "<"): P r
    r = Empty: r = Format("", "<"): P r
    r = Empty: r = Format("12", "<"): P r
    r = Empty: r = Format("Aä", "<"): P r
    r = Empty: r = Format(Null, "<"): P r
    r = Empty: r = Format("abcdefgh", "<"): P r
    r = Empty: r = Format("abc", ">@"): P r
    r = Empty: r = Format("", ">@"): P r
    r = Empty: r = Format("12", ">@"): P r
    r = Empty: r = Format("Aä", ">@"): P r
    r = Empty: r = Format(Null, ">@"): P r
    r = Empty: r = Format("abcdefgh", ">@"): P r
    r = Empty: r = Format("abc", "<@@@@@"): P r
    r = Empty: r = Format("", "<@@@@@"): P r
    r = Empty: r = Format("12", "<@@@@@"): P r
    r = Empty: r = Format("Aä", "<@@@@@"): P r
    r = Empty: r = Format(Null, "<@@@@@"): P r
    r = Empty: r = Format("abcdefgh", "<@@@@@"): P r
    r = Empty: r = Format("abc", "@@-@@"): P r
    r = Empty: r = Format("", "@@-@@"): P r
    r = Empty: r = Format("12", "@@-@@"): P r
    r = Empty: r = Format("Aä", "@@-@@"): P r
    r = Empty: r = Format(Null, "@@-@@"): P r
    r = Empty: r = Format("abcdefgh", "@@-@@"): P r
    r = Empty: r = Format("abc", "(@@@) @@"): P r
    r = Empty: r = Format("", "(@@@) @@"): P r
    r = Empty: r = Format("12", "(@@@) @@"): P r
    r = Empty: r = Format("Aä", "(@@@) @@"): P r
    r = Empty: r = Format(Null, "(@@@) @@"): P r
    r = Empty: r = Format("abcdefgh", "(@@@) @@"): P r
    r = Empty: r = Format("abc", "@;empty"): P r
    r = Empty: r = Format("", "@;empty"): P r
    r = Empty: r = Format("12", "@;empty"): P r
    r = Empty: r = Format("Aä", "@;empty"): P r
    r = Empty: r = Format(Null, "@;empty"): P r
    r = Empty: r = Format("abcdefgh", "@;empty"): P r
    r = Empty: r = Format("abc", "@;"): P r
    r = Empty: r = Format("", "@;"): P r
    r = Empty: r = Format("12", "@;"): P r
    r = Empty: r = Format("Aä", "@;"): P r
    r = Empty: r = Format(Null, "@;"): P r
    r = Empty: r = Format("abcdefgh", "@;"): P r
    r = Empty: r = Format("abc", """x""@"): P r
    r = Empty: r = Format("", """x""@"): P r
    r = Empty: r = Format("12", """x""@"): P r
    r = Empty: r = Format("Aä", """x""@"): P r
    r = Empty: r = Format(Null, """x""@"): P r
    r = Empty: r = Format("abcdefgh", """x""@"): P r
    r = Empty: r = Format("abc", "x@y"): P r
    r = Empty: r = Format("", "x@y"): P r
    r = Empty: r = Format("12", "x@y"): P r
    r = Empty: r = Format("Aä", "x@y"): P r
    r = Empty: r = Format(Null, "x@y"): P r
    r = Empty: r = Format("abcdefgh", "x@y"): P r
    r = Empty: r = Format("abc", "\@@"): P r
    r = Empty: r = Format("", "\@@"): P r
    r = Empty: r = Format("12", "\@@"): P r
    r = Empty: r = Format("Aä", "\@@"): P r
    Format_Text1 = Done()
End Function

Public Function Format_Text2() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Format(Null, "\@@"): P r
    r = Empty: r = Format("abcdefgh", "\@@"): P r
    r = Empty: r = Format("abc", ">!@@@@@"): P r
    r = Empty: r = Format("", ">!@@@@@"): P r
    r = Empty: r = Format("12", ">!@@@@@"): P r
    r = Empty: r = Format("Aä", ">!@@@@@"): P r
    r = Empty: r = Format(Null, ">!@@@@@"): P r
    r = Empty: r = Format("abcdefgh", ">!@@@@@"): P r
    r = Empty: r = Format("abc", "@@@@@>"): P r
    r = Empty: r = Format("", "@@@@@>"): P r
    r = Empty: r = Format("12", "@@@@@>"): P r
    r = Empty: r = Format("Aä", "@@@@@>"): P r
    r = Empty: r = Format(Null, "@@@@@>"): P r
    r = Empty: r = Format("abcdefgh", "@@@@@>"): P r
    r = Empty: r = Format("abc", "*@"): P r
    r = Empty: r = Format("", "*@"): P r
    r = Empty: r = Format("12", "*@"): P r
    r = Empty: r = Format("Aä", "*@"): P r
    r = Empty: r = Format(Null, "*@"): P r
    r = Empty: r = Format("abcdefgh", "*@"): P r
    r = Empty: r = Format("abc", "@@ @"): P r
    r = Empty: r = Format("", "@@ @"): P r
    r = Empty: r = Format("12", "@@ @"): P r
    r = Empty: r = Format("Aä", "@@ @"): P r
    r = Empty: r = Format(Null, "@@ @"): P r
    r = Empty: r = Format("abcdefgh", "@@ @"): P r
    r = Empty: r = Format("abc", ""): P r
    r = Empty: r = Format("", ""): P r
    r = Empty: r = Format("12", ""): P r
    r = Empty: r = Format("Aä", ""): P r
    r = Empty: r = Format(Null, ""): P r
    r = Empty: r = Format("abcdefgh", ""): P r
    r = Empty: r = Format("abc", "text"): P r
    r = Empty: r = Format("", "text"): P r
    r = Empty: r = Format("12", "text"): P r
    r = Empty: r = Format("Aä", "text"): P r
    r = Empty: r = Format(Null, "text"): P r
    r = Empty: r = Format("abcdefgh", "text"): P r
    r = Empty: r = Format("abc", ">&&"): P r
    r = Empty: r = Format("", ">&&"): P r
    r = Empty: r = Format("12", ">&&"): P r
    r = Empty: r = Format("Aä", ">&&"): P r
    r = Empty: r = Format(Null, ">&&"): P r
    r = Empty: r = Format("abcdefgh", ">&&"): P r
    Format_Text2 = Done()
End Function

Public Function Format_Others() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = FormatNumber(1234.567): P r
    r = Empty: r = FormatNumber(1234.567, 1): P r
    r = Empty: r = FormatNumber(1234.567, 0): P r
    r = Empty: r = FormatNumber(1234.567, -1): P r
    r = Empty: r = FormatNumber(1234.567, 10): P r
    r = Empty: r = FormatNumber(0.5): P r
    r = Empty: r = FormatNumber(0.5, 2, vbFalse): P r
    r = Empty: r = FormatNumber(0.5, 2, vbTrue): P r
    r = Empty: r = FormatNumber(-0.5, 2, vbFalse, vbTrue): P r
    r = Empty: r = FormatNumber(-1234.5, 2, vbTrue, vbFalse, vbFalse): P r
    r = Empty: r = FormatNumber(1234.5, 2, , , vbFalse): P r
    r = Empty: r = FormatNumber("1234,5"): P r
    r = Empty: r = FormatNumber("abc"): P r
    r = Empty: r = FormatNumber(Null): P r
    r = Empty: r = FormatNumber(Empty): P r
    r = Empty: r = FormatNumber(2.5, 0): P r
    r = Empty: r = FormatNumber(3.5, 0): P r
    r = Empty: r = FormatNumber(1.005, 2): P r
    r = Empty: r = FormatNumber(True): P r
    r = Empty: r = FormatNumber(1E+20): P r
    r = Empty: r = FormatNumber(-0.001): P r
    r = Empty: r = FormatNumber(1234.567, 100): P r
    r = Empty: r = FormatNumber(1.5, 256): P r
    r = Empty: r = FormatNumber(1.5, -2): P r
    r = Empty: r = FormatCurrency(1234.567): P r
    r = Empty: r = FormatCurrency(-1234.567): P r
    r = Empty: r = FormatCurrency(1234.567, 0): P r
    r = Empty: r = FormatCurrency(-1234.567, 1, , vbTrue): P r
    r = Empty: r = FormatCurrency(0.5, , vbFalse): P r
    r = Empty: r = FormatCurrency(-0.5, 2, vbFalse, vbFalse, vbFalse): P r
    r = Empty: r = FormatCurrency("abc"): P r
    r = Empty: r = FormatCurrency(1234567.891, , , , vbFalse): P r
    r = Empty: r = FormatPercent(0.1234): P r
    r = Empty: r = FormatPercent(0.12345, 1): P r
    r = Empty: r = FormatPercent(-0.5): P r
    r = Empty: r = FormatPercent(-0.5, 0, , vbTrue): P r
    r = Empty: r = FormatPercent(12.3456): P r
    r = Empty: r = FormatPercent(0.001, 2, vbFalse): P r
    r = Empty: r = FormatPercent(1234.5, 0, , , vbFalse): P r
    r = Empty: r = FormatDateTime(#1/2/2003 4:05:06 AM#): P r
    r = Empty: r = FormatDateTime(#1/2/2003 4:05:06 PM#, vbLongDate): P r
    r = Empty: r = FormatDateTime(#1/2/2003 4:05:06 PM#, vbShortDate): P r
    r = Empty: r = FormatDateTime(#1/2/2003 4:05:06 PM#, vbLongTime): P r
    r = Empty: r = FormatDateTime(#1/2/2003 4:05:06 PM#, vbShortTime): P r
    r = Empty: r = FormatDateTime(#1/2/2003#, vbGeneralDate): P r
    r = Empty: r = FormatDateTime(#4:05:06 PM#, vbGeneralDate): P r
    r = Empty: r = FormatDateTime("1.2.2003", vbLongDate): P r
    r = Empty: r = FormatDateTime(5, 9): P r
    r = Empty: r = FormatDateTime("abc"): P r
    r = Empty: r = FormatDateTime(Null): P r
    r = Empty: r = FormatDateTime(0, vbLongDate): P r
    Format_Others = Done()
End Function
