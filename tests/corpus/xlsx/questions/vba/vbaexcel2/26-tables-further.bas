' What tables, their styles, icon sets, texts split and outlines do in the cases the questions before left open.
'== Questions
Option Explicit

Private Sub Sales(ws As Worksheet, Optional address As String = "B2")
    With ws.Range(address)
        .Resize(1, 3).Value = Array("Item", "Count", "Price")
        .Offset(1).Resize(1, 3).Value = Array("pen", 3, 1.5)
        .Offset(2).Resize(1, 3).Value = Array("ink", 1, 4)
        .Offset(3).Resize(1, 3).Value = Array("pad", 2, 2.25)
    End With
End Sub

Private Function Table(ws As Worksheet) As ListObject
    ws.Cells.Clear
    Sales ws
    Set Table = ws.ListObjects.Add(xlSrcRange, ws.Range("B2:D5"), , xlYes)
    Table.Name = "T"
End Function

Private Function Numbers(first As Long, last As Long) As String
    Dim i As Long, k As Long, t As String
    For i = first To last
        t = t & i & " " & ThisWorkbook.IconSets(i).ID & ":"
        For k = 1 To ThisWorkbook.IconSets(i).Count
            t = t & " " & ThisWorkbook.IconSets(i).Item(k).Index
        Next
        t = t & vbLf
    Next
    Numbers = t
End Function

Public Function Icons_Three() As String
    P Numbers(1, 7): Er
    Icons_Three = Done()
End Function

Public Function Icons_Four() As String
    P Numbers(8, 14): Er
    Icons_Four = Done()
End Function

Public Function Icons_Five() As String
    P Numbers(15, 20): Er
    Icons_Five = Done()
End Function

Public Function Icon_Parents() As String
    On Error Resume Next
    P TypeName(ThisWorkbook.IconSets(1).Parent): Er: P TypeName(ThisWorkbook.IconSets.Parent): Er: P TypeName(ThisWorkbook.IconSets(1)(1).Parent): Er
    Icon_Parents = Done()
End Function

Public Function Icon_Beyond() As String
    On Error Resume Next
    P ThisWorkbook.IconSets(1)(4).Index: Er
    Icon_Beyond = Done()
End Function

Public Function Icon_None() As String
    On Error Resume Next
    P ThisWorkbook.IconSets(1)(0).Index: Er
    Icon_None = Done()
End Function

Public Function Icon_Set_None() As String
    On Error Resume Next
    P ThisWorkbook.IconSets(0).ID: Er
    Icon_Set_None = Done()
End Function

Public Function Icon_Set_Beyond() As String
    On Error Resume Next
    P ThisWorkbook.IconSets(21).ID: Er
    Icon_Set_Beyond = Done()
End Function

Public Function Icon_Set_Named() As String
    On Error Resume Next
    P ThisWorkbook.IconSets("3Arrows").ID: Er
    Icon_Set_Named = Done()
End Function

Public Function Style_Names() As String
    Dim s As TableStyle
    On Error Resume Next
    For Each s In ThisWorkbook.TableStyles
        P s.Name & " | " & s.NameLocal & " | " & s.BuiltIn & " " & s.ShowAsAvailableTableStyle & " " & s.ShowAsAvailablePivotTableStyle & " " & s.ShowAsAvailableSlicerStyle & " " & s.ShowAsAvailableTimelineStyle & " " & s.TableStyleElements.Count: Er
    Next
    Style_Names = Done()
End Function

Public Function List_Members() As String
    Dim ws As Worksheet, t As ListObject, c As ListColumn
    On Error Resume Next
    Set ws = Fresh
    Set t = Table(ws)
    t.Refresh: Note
    t.Unlink: Note
    P TypeName(t.TableObject): Er
    P t.ShowAutoFilterDropDown: Er: t.ShowAutoFilterDropDown = False: Note: P t.ShowAutoFilterDropDown: Er: P t.ShowAutoFilter: Er: P t.AutoFilter Is Nothing: Er
    t.ShowAutoFilterDropDown = True: Note: t.Range.AutoFilter 2, VisibleDropDown:=False: Note: P t.ShowAutoFilterDropDown: Er
    t.ShowAutoFilter = False: Note: P t.ShowAutoFilterDropDown: Er: P t.AutoFilter Is Nothing: Er: t.ShowAutoFilterDropDown = True: Note: P t.ShowAutoFilter: Er
    P t.ListColumns.Add(0).Index: Er: P t.ListColumns.Add(9).Index: Er: P t.ListColumns.Add("Item").Index: Er: P t.ListColumns.Count: Er
    P t.ListRows("x").Index: Er: P t.ListRows("2").Index: Er
    Set c = t.ListColumns(1): P c.SharePointFormula: Er: P TypeName(c.XPath): Er: P TypeName(c.Parent): Er
    With c.ListDataFormat
        P .AllowFillIn: Er: P .DecimalPlaces: Er: P .DefaultValue: Er: P .IsPercent: Er: P .lcid: Er: P .MaxCharacters: Er: P .MaxNumber: Er: P .MinNumber: Er: P .ReadOnly: Er: P .Required: Er: P .Type: Er: P .Choices: Er
    End With
    P TypeName(t.ListRows(1).Parent): Er: P TypeName(t.ListRows.Parent): Er: P TypeName(t.ListColumns.Parent): Er: P TypeName(t.Parent): Er: P TypeName(ws.ListObjects.Parent): Er
    P t.ListRows(1).InvalidData: Er: P t.SourceType: Er: P t.Active: Er: ws.Range("B3").Select: P t.Active: Er
    t.Unlist: Note: P t.Range.Address: Er: P t.ListColumns.Count: Er: P c.Name: Er: P t.Parent.Name: Er: t.Delete: Note
    List_Members = Done()
End Function

Public Function New_Style() As String
    Dim ws As Worksheet, t As ListObject
    On Error Resume Next
    Set ws = Fresh
    P ThisWorkbook.DefaultTableStyle: Er: P ThisWorkbook.DefaultPivotTableStyle: Er
    ThisWorkbook.DefaultTableStyle = "TableStyleDark3": Note: P ThisWorkbook.DefaultTableStyle: Er
    Set t = Table(ws): P t.TableStyle.Name: Er
    ThisWorkbook.DefaultTableStyle = "none": Note: P ThisWorkbook.DefaultTableStyle: Er
    ThisWorkbook.DefaultTableStyle = "": Note: P ThisWorkbook.DefaultTableStyle: Er
    Set t = Table(ws): P t.TableStyle.Name: Er: P t.TableStyle: Er
    ThisWorkbook.DefaultPivotTableStyle = "PivotStyleDark3": Note: P ThisWorkbook.DefaultPivotTableStyle: Er
    ThisWorkbook.DefaultTableStyle = "PivotStyleDark3": Note: P ThisWorkbook.DefaultTableStyle: Er
    ThisWorkbook.DefaultTableStyle = "TableStyleMedium2": Note: P ThisWorkbook.DefaultTableStyle: Er
    ThisWorkbook.DefaultSlicerStyle = "SlicerStyleDark1": Note: P ThisWorkbook.DefaultSlicerStyle: Er: P ThisWorkbook.DefaultTimelineStyle: Er
    New_Style = Done()
End Function

Private Sub Split(ws As Worksheet, text As Variant, Optional way As Long)
    ws.Range("C1:M1").Clear
    ws.Range("A1").Value = text
    Err.Clear
    If way = 0 Then ws.Range("A1").TextToColumns ws.Range("C1"), xlDelimited, Other:=True, OtherChar:="|", Comma:=False, Tab:=False, Semicolon:=False, Space:=False
    If way = 1 Then ws.Range("A1").TextToColumns ws.Range("C1"), xlDelimited
    If way = 2 Then ws.Range("A1").TextToColumns ws.Range("C1"), xlDelimited, Semicolon:=True
    If way = 3 Then ws.Range("A1").TextToColumns ws.Range("C1"), xlDelimited, Comma:=True
    Note
    P Held(ws.Range("C1:H1")) & "   " & ws.Range("C1").NumberFormat & " " & ws.Range("D1").NumberFormat & " " & ws.Range("E1").NumberFormat & " " & ws.Range("F1").NumberFormat & " " & ws.Range("G1").NumberFormat & " " & ws.Range("H1").NumberFormat: Er
End Sub

Public Function Entries() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    Split ws, "1.5|2,5|1.234,5|1,234.5|1.234|1,234"
    Split ws, "1.2.2024|31.12.2003|1/2/2024|13/2/2024|2024-05-06|1-Feb-24"
    Split ws, "12:30|WAHR|TRUE|#NV|#N/A|1.2"
    Split ws, "'=1+1|=SUMME(1;2)|=SUM(1,2)|=A1&""x""|+5|-5"
    Split ws, "5%|5-|5,5-|5.5-|(3)|1E3"
    Split ws, "12 " & ChrW(8364) & "|$12|12 $|Mai 24|May 24|1 1/2"
    Split ws, "5.6.|1.13|13.1|1/13|13/1|1-2"
    Split ws, "007|1.000|1,000|1.000.000|1,000,000|10.10.10"
    Split ws, 1.5: Split ws, 1234567.891: Split ws, DateSerial(2024, 2, 1): Split ws, True: Split ws, CVErr(2042): Split ws, 0.000001234
    ws.Range("A1").NumberFormat = "0.00": Split ws, 1.5: ws.Range("A1").NumberFormat = "General"
    ws.Range("C1:M1").Clear: ws.Range("A1").Formula = "=1.5+2": ws.Range("A1").TextToColumns ws.Range("C1"), xlDelimited, Other:=True, OtherChar:="|": Note: P Held(ws.Range("C1:D1")): Er
    ws.Range("C1:M1").Clear: ws.Range("A1").Value = "1.5|2,5": ws.Range("A1").TextToColumns ws.Range("C1"), xlDelimited, Other:=True, OtherChar:="|", DecimalSeparator:=".", ThousandsSeparator:=",": Note: P Held(ws.Range("C1:D1")): Er
    Split ws, "1.5|2,5"
    ws.Range("C1:M1").Clear: ws.Range("A1").Value = "a|b|c|d": ws.Range("A1").TextToColumns ws.Range("C1"), xlDelimited, Other:=True, OtherChar:="|", FieldInfo:=Array(Array(1, 1), Array(3, 9)): Note: P Held(ws.Range("C1:F1")): Er
    ws.Range("C1:M1").Clear: ws.Range("A1").Value = "1|2|3|4": ws.Range("A1").TextToColumns ws.Range("C1"), xlDelimited, Other:=True, OtherChar:="|", FieldInfo:=Array(Array(3, 2), Array(1, 1)): Note: P Held(ws.Range("C1:F1")): Er
    Entries = Done()
End Function

Public Function Kept_Delimiters() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    Split ws, "a,b;c d|e", 3
    Split ws, "a,b;c d|e", 1
    Split ws, "a,b;c d|e", 2
    Split ws, "a,b;c d|e", 1
    Split ws, "a,b;c d|e", 0
    Split ws, "a,b;c d|e", 1
    Split ws, "a,b;c d|e", 3
    ws.Range("C1:M1").Clear: ws.Range("A1").Value = "a,,b": ws.Range("A1").TextToColumns ws.Range("C1"), xlDelimited, xlTextQualifierNone, True, Comma:=True: Note: P Held(ws.Range("C1:F1")): Er
    Split ws, "a,,""b,c""", 1
    ws.Range("C1:M1").Clear: ws.Range("A1").Value = "5-,1.5": ws.Range("A1").TextToColumns ws.Range("C1"), xlDelimited, Comma:=True, DecimalSeparator:=".", ThousandsSeparator:=",", TrailingMinusNumbers:=False: Note: P Held(ws.Range("C1:F1")): Er
    Split ws, "5-,1.5", 1
    ws.Range("C1:M1").Clear: ws.Range("A1").Value = "ab cd": ws.Range("A1").TextToColumns ws.Range("C1"), xlFixedWidth, FieldInfo:=Array(Array(0, 1), Array(1, 1)): Note: P Held(ws.Range("C1:F1")): Er
    Split ws, "ab,cd", 1
    ws.Range("C1:M1").Clear: ws.Range("A1").Value = "ab cd": ws.Range("A1").TextToColumns ws.Range("C1"), xlFixedWidth: Note: P Held(ws.Range("C1:F1")): Er
    Kept_Delimiters = Done()
End Function

Private Sub A(ws As Worksheet, Optional area As String = "A1:J12")
    Dim i As Long, t As String
    On Error Resume Next
    ws.Range(area).AutoOutline
    Note
    For i = 1 To 12: t = t & ws.Rows(i).OutlineLevel: Next
    t = t & " "
    For i = 1 To 10: t = t & ws.Columns(i).OutlineLevel: Next
    P t & " " & ws.Outline.SummaryRow & " " & ws.Outline.SummaryColumn: Er
    ws.Cells.ClearOutline
    ws.Outline.SummaryRow = xlSummaryBelow
    ws.Outline.SummaryColumn = xlSummaryOnRight
    ws.Cells.Clear
    ws.Range("A1:C5").Value = 2
    Err.Clear
End Sub

Public Function Outlined_Again() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1:C5").Value = 2
    ws.Range("A6").Formula = "=SUM(A1:A5)/B6": A ws
    ws.Range("A6").Formula = "=SUM(A1:A5)/B1": A ws
    ws.Range("A6").Formula = "=SUM(A1:A5)/B8": A ws
    ws.Range("B6").Formula = "=SUM(B1:B5)/A6": A ws
    ws.Range("A6").Formula = "=SUM(C1:C5,A1:A5)": A ws
    ws.Range("A6").Formula = "=SUM(C1:C5)+SUM(A1:A5)": A ws
    ws.Range("B6").Formula = "=SUM(A1:C5)": A ws
    ws.Range("A6").Formula = "=VLOOKUP(1,A1:A5,1)": A ws
    ws.Range("A6").Formula = "=SUMPRODUCT(A1:A5,B1:B5)": A ws
    ws.Range("A6").Formula = "=SUMPRODUCT(A1:A5,C1:C5)": A ws
    ws.Range("A6").Formula = "=SUM(A:A)": A ws
    ws.Range("B6").Formula = "=SUM(A:A)": A ws
    ws.Range("A6").Formula = "=SUM(A1:A5)": ws.Range("A7").Formula = "=AVERAGE(A1:A5)": ws.Range("A8").Formula = "=MAX(A1:A5)": A ws
    ws.Range("A6").Formula = "=SUM(A1:A5)": ws.Range("A7").Formula = "=SUM(A1:A6)": ws.Range("A8").Formula = "=SUM(A1:A7)": A ws
    ws.Range("A1").Formula = "=SUM(A3:A5)": ws.Range("A2").Formula = "=AVERAGE(A3:A5)": A ws
    ws.Names.Add "Part", ws.Range("A1:A5"): ws.Range("A6").Formula = "=SUM(Part)": A ws
    ws.Range("A6").FormulaArray = "=SUM(A1:A5*2)": A ws
    ws.Range("A6").Formula = "=SUM(OFFSET(A1,0,0,5,1))": A ws
    ws.Range("A6").Formula = "=IF(A1>0,SUM(A2:A5),0)": A ws
    ws.Range("A6").Formula = "=SUM(A5:A1)": A ws
    ws.Range("A3").Formula = "=SUM(A1:A2)": ws.Range("A8").Formula = "=SUM(A4:A7)": ws.Rows("1:2").Hidden = True: A ws
    ws.Rows.Hidden = False
    ws.Range("A3").Formula = "=SUM(A1:A2)": ws.Range("C6").Formula = "=SUM(C4:C5)": A ws, "A1:B12"
    ws.Rows("8:9").Group: ws.Range("A3").Formula = "=SUM(A1:A2)": A ws, "A1:B6"
    Outlined_Again = Done()
End Function

Private Sub Tell(what As String, ws As Worksheet, t As ListObject)
    P what & ": " & At(t.Range) & " " & Held(ws.Range("B2:F8")): Er
    t.Unlist
End Sub

Public Function Around_Tables() As String
    Dim ws As Worksheet, t As ListObject
    On Error Resume Next
    Set ws = Fresh
    Set t = Table(ws): ws.Range("B7").Value = "below": ws.Range("F4").Value = "beside": t.DataBodyRange.Delete: Note: Tell "all rows deleted", ws, t
    Set t = Table(ws): ws.Range("B7").Value = "below": ws.Rows("3:5").Delete: Note: Tell "whole rows deleted", ws, t
    Set t = Table(ws): ws.Range("B7").Value = "below": ws.Rows("3:6").Delete: Note: Tell "whole rows and one more", ws, t
    Set t = Table(ws): ws.Range("B7").Value = "below": ws.Range("B3:D5").Delete xlShiftUp: Note: Tell "cells deleted", ws, t
    Set t = Table(ws): t.ShowTotals = True: ws.Range("B8").Value = "below": t.DataBodyRange.Delete: Note: Tell "with totals", ws, t
    Set t = Table(ws): t.DataBodyRange.Rows(1).Delete: Note: Tell "a row", ws, t
    Set t = Table(ws): ws.Range("B3:C3").Delete: Note: Tell "a part of a row", ws, t
    Set t = Table(ws): ws.Range("D3").Copy ws.Range("E3"): Note: Tell "Copy beside", ws, t
    Set t = Table(ws): ws.Range("D2:D5").Copy ws.Range("E2"): Note: Tell "a column copied beside", ws, t
    Set t = Table(ws): ws.Range("B5:D5").Copy ws.Range("B6"): Note: Tell "a row copied below", ws, t
    Set t = Table(ws): ws.Range("B2:D5").Copy ws.Range("B6"): Note: Tell "itself copied below", ws, t
    Set t = Table(ws): ws.Range("H1").Value = 9: ws.Range("H1").Cut ws.Range("B6"): Note: Tell "Cut below", ws, t
    Set t = Table(ws): ws.Range("C4:C6").FillDown: Note: Tell "FillDown beyond", ws, t
    Set t = Table(ws): ws.Range("C4:C5").AutoFill ws.Range("C4:C7"): Note: Tell "AutoFill beyond", ws, t
    Set t = Table(ws): ws.Range("D3:E3").FillRight: Note: Tell "FillRight beyond", ws, t
    Set t = Table(ws): ws.Range("B6").Font.Bold = True: Note: Tell "a format below", ws, t
    Set t = Table(ws): ws.Range("B6").FormulaArray = "=1+1": Note: Tell "FormulaArray below", ws, t
    Set t = Table(ws): ws.Range("H1").Value = "x,y": ws.Range("H1").TextToColumns ws.Range("B6"), xlDelimited, Comma:=True: Note: Tell "split below", ws, t
    Set t = Table(ws): ws.Range("B6:D6").Value = Array(1, 2, 3): Note: Tell "an array below", ws, t
    Set t = Table(ws): ws.Range("B6,D6").Value = 1: Note: Tell "two cells below", ws, t
    Around_Tables = Done()
End Function

Public Function Filters_And_Sorts() As String
    Dim ws As Worksheet, t As ListObject
    On Error Resume Next
    Set ws = Fresh
    Set t = Table(ws)
    t.Range.AutoFilter 3, Operator:=xlTop10Items: Note: P t.AutoFilter.Filters(3).On: Er: P t.AutoFilter.Filters(3).Criteria1: Er
    t.Range.AutoFilter 3, Operator:=xlFilterCellColor: Note: P t.AutoFilter.Filters(3).On: Er
    t.Range.AutoFilter 3, Operator:=xlFilterDynamic: Note: P t.AutoFilter.Filters(3).On: Er
    t.Range.AutoFilter 3, Operator:=xlFilterValues: Note: P t.AutoFilter.Filters(3).On: Er
    t.Range.AutoFilter 3
    t.Range.Sort Key1:=ws.Range("B3"), Order1:=xlAscending, Orientation:=xlLeftToRight, Header:=xlNo: Note: P Held(t.Range): Er
    t.Range.Sort Key1:=ws.Range("B2"), Order1:=xlAscending, Orientation:=xlTopToBottom, Header:=xlYes: Note: P Held(t.Range): Er
    t.Unlist: t.Range.ClearFormats
    ws.Range("B2:D5").Sort Key1:=ws.Range("C2"), Order1:=xlDescending, Header:=xlYes: Note: P Held(ws.Range("B2:D5")): Er
    ws.Range("B2:D5").Sort Key1:=ws.Range("D2"): Note: P Held(ws.Range("B2:D5")): Er
    Filters_And_Sorts = Done()
End Function
