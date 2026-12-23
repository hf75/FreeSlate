' Compiled one by one: every module is a program of its own, with those whose names begin with its name and "_".
' What does not compile answers with the words of Excel's message; what does, with "ok".
'== TUnknown1
Option Explicit
Public Function Unknown1() As String
    Unknown1 = "ok"
    Nope y
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown2
Option Explicit
Public Function Unknown2() As String
    Unknown2 = "ok"
    Call Nope(y)
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown3
Option Explicit
Public Function Unknown3() As String
    Unknown3 = "ok"
    Dim x: x = Nope(y)
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown4
Option Explicit
Public Function Unknown4() As String
    Unknown4 = "ok"
    Nope y, 1
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown5
Option Explicit
Public Function Unknown5() As String
    Unknown5 = "ok"
    Nope 1, y
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown6
Option Explicit
Public Function Unknown6() As String
    Unknown6 = "ok"
    Nope(y) = 5
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown7
Option Explicit
Public Function Unknown7() As String
    Unknown7 = "ok"
    y.Nope z
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown8
Option Explicit
Public Function Unknown8() As String
    Unknown8 = "ok"
    y.Nope
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown9
Option Explicit
Public Function Unknown9() As String
    Unknown9 = "ok"
    Two y, z, w
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown10
Option Explicit
Public Function Unknown10() As String
    Unknown10 = "ok"
    Two y
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown11
Option Explicit
Public Function Unknown11() As String
    Unknown11 = "ok"
    Nope Nope2(1)
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown12
Option Explicit
Public Function Unknown12() As String
    Unknown12 = "ok"
    Nope (y)
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown13
Option Explicit
Public Function Unknown13() As String
    Unknown13 = "ok"
    Nope y(1)
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown14
Option Explicit
Public Function Unknown14() As String
    Unknown14 = "ok"
    Two y, Nope(1)
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown15
Option Explicit
Public Function Unknown15() As String
    Unknown15 = "ok"
    Two 1, 2, y
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown16
Option Explicit
Public Function Unknown16() As String
    Unknown16 = "ok"
    Dim x: x = Two2(y)
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown17
Option Explicit
Public Function Unknown17() As String
    Unknown17 = "ok"
    Dim x: x = Two2(1, 2, y)
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown18
Option Explicit
Public Function Unknown18() As String
    Unknown18 = "ok"
    Set Nope(y) = Nothing
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown19
Option Explicit
Public Function Unknown19() As String
    Unknown19 = "ok"
    Dim x: x = y + Nope(1)
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown20
Option Explicit
Public Function Unknown20() As String
    Unknown20 = "ok"
    Dim x: x = Nope(1) + y
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown21
Option Explicit
Public Function Unknown21() As String
    Unknown21 = "ok"
    y = Nope(1)
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown22
Option Explicit
Public Function Unknown22() As String
    Unknown22 = "ok"
    y = z
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown23
Option Explicit
Public Function Unknown23() As String
    Unknown23 = "ok"
    Nope(1) = z
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown24
Option Explicit
Public Function Unknown24() As String
    Unknown24 = "ok"
    Dim x: x(y) = z
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown25
Option Explicit
Public Function Unknown25() As String
    Unknown25 = "ok"
    Dim x(5): x(y) = z
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown26
Option Explicit
Public Function Unknown26() As String
    Unknown26 = "ok"
    Set y = z
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown27
Option Explicit
Public Function Unknown27() As String
    Unknown27 = "ok"
    Dim o As Collection: o.Nope y
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown28
Option Explicit
Public Function Unknown28() As String
    Unknown28 = "ok"
    Dim o As Collection: o.Add
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown29
Option Explicit
Public Function Unknown29() As String
    Unknown29 = "ok"
    Dim o As Collection: o.Add y, z, 1, 2, 3
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown30
Option Explicit
Public Function Unknown30() As String
    Unknown30 = "ok"
    Dim o As Collection: o.Item(y) = z
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown31
Option Explicit
Public Function Unknown31() As String
    Unknown31 = "ok"
    Nope a:=y
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown32
Option Explicit
Public Function Unknown32() As String
    Unknown32 = "ok"
    Two a:=y, a:=z
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown33
Option Explicit
Public Function Unknown33() As String
    Unknown33 = "ok"
    Two c:=y
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown34
Option Explicit
Public Function Unknown34() As String
    Unknown34 = "ok"
    Left y
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown35
Option Explicit
Public Function Unknown35() As String
    Unknown35 = "ok"
    Left y, z, w
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown36
Option Explicit
Public Function Unknown36() As String
    Unknown36 = "ok"
    Dim x: x = Left(y, z, w)
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown37
Option Explicit
Public Function Unknown37() As String
    Unknown37 = "ok"
    Dim x: x = UBound(y)
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown38
Option Explicit
Public Function Unknown38() As String
    Unknown38 = "ok"
    Mid(y, z) = w
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown39
Option Explicit
Public Function Unknown39() As String
    Unknown39 = "ok"
    Mid(y, 1) = 5
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown40
Option Explicit
Public Function Unknown40() As String
    Unknown40 = "ok"
    RaiseEvent Nope(y)
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown41
Option Explicit
Public Function Unknown41() As String
    Unknown41 = "ok"
    Dim n As Long: n.x = y
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TUnknown42
Option Explicit
Public Function Unknown42() As String
    Unknown42 = "ok"
    Dim n As Long: n(y) = z
End Function
Sub Two(a, b): End Sub
Function Two2(a, b): End Function
'== TDrawn1
Option Explicit
Public Function Drawn1() As String
    Drawn1 = "ok"
    Dim o As Object: Set o = New Collection: With o: .Line (1, 2)-(3, 4): End With
End Function
'== TDrawn2
Option Explicit
Public Function Drawn2() As String
    Drawn2 = "ok"
    Dim o As Object: Set o = New Collection: With o: .Circle (1, 2), 3: End With
End Function
'== TDrawn3
Option Explicit
Public Function Drawn3() As String
    Drawn3 = "ok"
    Dim o As Object: Set o = New Collection: With o: .PSet (1, 2): End With
End Function
'== TDrawn4
Option Explicit
Public Function Drawn4() As String
    Drawn4 = "ok"
    Dim o As Object: Set o = New Collection: With o: .Scale = 5: End With
End Function
'== TDrawn5
Option Explicit
Public Function Drawn5() As String
    Drawn5 = "ok"
    Dim o As Object: Set o = New Collection: With o: .Circle 5: End With
End Function
'== TDrawn6
Option Explicit
Public Function Drawn6() As String
    Drawn6 = "ok"
    Dim o As Object: Set o = New Collection: With o: .Scale 5: End With
End Function
'== TDrawn7
Option Explicit
Public Function Drawn7() As String
    Drawn7 = "ok"
    Dim o As Object: Set o = New Collection: With o: .Line 5, 6: End With
End Function
'== TDrawn8
Option Explicit
Public Function Drawn8() As String
    Drawn8 = "ok"
    Dim o As Object: Set o = New Collection: With o: .Scale: End With
End Function
'== TDrawn9
Option Explicit
Public Function Drawn9() As String
    Drawn9 = "ok"
    Dim o As Object: Set o = New Collection: With o: .Line = 5: End With
End Function
'== TDrawn10
Option Explicit
Public Function Drawn10() As String
    Drawn10 = "ok"
    Dim o As Object: Set o = New Collection: With o: .Scale (1, 2)-(3, 4): End With
End Function
'== TDrawn11
Option Explicit
Public Function Drawn11() As String
    Drawn11 = "ok"
    Dim o As Object: Set o = New Collection: o.Scale.x = 5
End Function
'== TDrawn12
Option Explicit
Public Function Drawn12() As String
    Drawn12 = "ok"
    Dim o As Object: Set o = New Collection: o.Circle.x = 5
End Function
'== TDrawn13
Option Explicit
Public Function Drawn13() As String
    Drawn13 = "ok"
    Dim o As Object: Set o = New Collection: Dim x: x = o.Scale
End Function
'== TDrawn14
Option Explicit
Public Function Drawn14() As String
    Drawn14 = "ok"
    Dim o As Object: Set o = New Collection: Dim x: x = o.Circle(5)
End Function
'== TDrawn15
Option Explicit
Public Function Drawn15() As String
    Drawn15 = "ok"
    Dim o As Object: Set o = New Collection: o.Line.x = 5
End Function
'== TDrawn16
Option Explicit
Public Function Drawn16() As String
    Drawn16 = "ok"
    Dim o As Object: Set o = New Collection: o.Line(1).x = 5
End Function
'== TDrawn17
Option Explicit
Public Function Drawn17() As String
    Drawn17 = "ok"
    Dim o As Object: Set o = New Collection: o.Scale(1).x = 5
End Function
'== TDrawn18
Option Explicit
Public Function Drawn18() As String
    Drawn18 = "ok"
    Dim o As Object: Set o = New Collection: o.Circle
End Function
'== TDrawn19
Option Explicit
Public Function Drawn19() As String
    Drawn19 = "ok"
    Dim o As Object: Set o = New Collection: o.PSet
End Function
'== TDrawn20
Option Explicit
Public Function Drawn20() As String
    Drawn20 = "ok"
    Dim o As Object: Set o = New Collection: o.Line
End Function
'== TDrawn21
Option Explicit
Public Function Drawn21() As String
    Drawn21 = "ok"
    Dim o As Object: Set o = New Collection: If True Then o.Scale Else o.Scale
End Function
'== TDrawn22
Option Explicit
Public Function Drawn22() As String
    Drawn22 = "ok"
    Dim o As Object: Set o = New Collection: Set o.Line = o
End Function
'== TDrawn23
Option Explicit
Public Function Drawn23() As String
    Drawn23 = "ok"
    Dim o As Object: Set o = New Collection: Set o.Scale = o
End Function
'== TDrawn24
Option Explicit
Public Function Drawn24() As String
    Drawn24 = "ok"
    Dim o As Object: Set o = New Collection: Let o.Scale = 5
End Function
'== TDrawn25
Option Explicit
Public Function Drawn25() As String
    Drawn25 = "ok"
    Dim o As Object: Set o = New Collection: Call o.Scale
End Function
'== TDrawn26
Option Explicit
Public Function Drawn26() As String
    Drawn26 = "ok"
    Dim o As Object: Set o = New Collection: Call o.Scale(5)
End Function
'== TDrawn27
Option Explicit
Public Function Drawn27() As String
    Drawn27 = "ok"
    Dim o As Object: Set o = New Collection: Call o.Circle(5)
End Function
'== TDrawn28
Option Explicit
Public Function Drawn28() As String
    Drawn28 = "ok"
    Dim o As Object: Set o = New Collection: Call o.Line(5)
End Function
'== TDrawn29
Option Explicit
Public Function Drawn29() As String
    Drawn29 = "ok"
    Dim o As Object: Set o = New Collection: o!Line = 5
End Function
'== TDrawn30
Option Explicit
Public Function Drawn30() As String
    Drawn30 = "ok"
    Dim o As Object: Set o = New Collection: o!Scale = 5
End Function
'== TDrawn31
Option Explicit
Public Function Drawn31() As String
    Drawn31 = "ok"
    Dim o As Object: Set o = New Collection: o.Print!x = 5
End Function
'== TNumbers1
Option Explicit
Public Function Numbers1() As String
    Numbers1 = "ok"
    Dim x As ColorConstants
End Function
'== TNumbers2
Option Explicit
Public Function Numbers2() As String
    Numbers2 = "ok"
    Dim x As Constants
End Function
'== TNumbers3
Option Explicit
Public Function Numbers3() As String
    Numbers3 = "ok"
    Dim x As VBA.ColorConstants
End Function
'== TNumbers4
Option Explicit
Public Function Numbers4() As String
    Numbers4 = "ok"
    Dim x As FormShowConstants
End Function
'== TNumbers5
Option Explicit
Public Function Numbers5() As String
    Numbers5 = "ok"
    Dim x As VBA.FormShowConstants
End Function
'== TNumbers6
Option Explicit
Public Function Numbers6() As String
    Numbers6 = "ok"
    Dim x: x = ColorConstants
End Function
'== TNumbers7
Option Explicit
Public Function Numbers7() As String
    Numbers7 = "ok"
    Dim x: x = VBA.ColorConstants
End Function
'== TNumbers8
Option Explicit
Public Function Numbers8() As String
    Numbers8 = "ok"
    ColorConstants.vbRed = 5
End Function
'== TNumbers9
Option Explicit
Public Function Numbers9() As String
    Numbers9 = "ok"
    vbRed = 5
End Function
'== TNumbers10
Option Explicit
Public Function Numbers10() As String
    Numbers10 = "ok"
    VBA.vbRed = 5
End Function
'== TNumbers11
Option Explicit
Public Function Numbers11() As String
    Numbers11 = "ok"
End Function
Const c = ColorConstants.vbRed
'== TNumbers12
Option Explicit
Public Function Numbers12() As String
    Numbers12 = "ok"
End Function
Const c = VBA.ColorConstants.vbRed
'== TNumbers13
Option Explicit
Public Function Numbers13() As String
    Numbers13 = "ok"
End Function
Const c = VBA.vbRed
'== TNumbers14
Option Explicit
Public Function Numbers14() As String
    Numbers14 = "ok"
    Select Case 5: Case ColorConstants.vbRed: End Select
End Function
'== TNumbers15
Option Explicit
Public Function Numbers15() As String
    Numbers15 = "ok"
    Dim x: x = ColorConstants.vbNope
End Function
'== TNumbers16
Option Explicit
Public Function Numbers16() As String
    Numbers16 = "ok"
    Dim x: x = VBA.ColorConstants.vbNope
End Function
'== TNumbers17
Option Explicit
Public Function Numbers17() As String
    Numbers17 = "ok"
    Dim x: x = Constants.vbCrLf
End Function
'== TNumbers18
Option Explicit
Public Function Numbers18() As String
    Numbers18 = "ok"
    Dim x: x = Constants.vbRed
End Function
'== TNumbers19
Option Explicit
Public Function Numbers19() As String
    Numbers19 = "ok"
    Dim x: Set x = VBA.Global.UserForms
End Function
'== TNumbers20
Option Explicit
Public Function Numbers20() As String
    Numbers20 = "ok"
    Dim x: Set x = Global.UserForms
End Function
'== TNumbers21
Option Explicit
Public Function Numbers21() As String
    Numbers21 = "ok"
    Dim x: Set x = VBA.VBEGlobal
End Function
'== TNumbers22
Option Explicit
Public Function Numbers22() As String
    Numbers22 = "ok"
    Dim x: x = ColorConstants.vbRed.x
End Function
'== TNumbers23
Option Explicit
Public Function Numbers23() As String
    Numbers23 = "ok"
    Dim ColorConstants: ColorConstants = 5
End Function
'== TNumbers24
Option Explicit
Public Function Numbers24() As String
    Numbers24 = "ok"
    Dim x As LONG_PTR: x = 5
End Function
'== TNumbers25
Option Explicit
Public Function Numbers25() As String
    Numbers25 = "ok"
    Dim x As VBA.LONG_PTR
End Function
'== TNumbers26
Option Explicit
Public Function Numbers26() As String
    Numbers26 = "ok"
    Dim a(ColorConstants.vbRed)
End Function
'== TNumbers27
Option Explicit
Public Function Numbers27() As String
    Numbers27 = "ok"
    Dim x As KeyCodeConstants
End Function
'== TNumbers28
Option Explicit
Public Function Numbers28() As String
    Numbers28 = "ok"
    ColorConstants
End Function
'== TNumbers29
Option Explicit
Public Function Numbers29() As String
    Numbers29 = "ok"
    ColorConstants.vbRed
End Function
'== TNumbers30
Option Explicit
Public Function Numbers30() As String
    Numbers30 = "ok"
    vbRed
End Function
'== TNumbers31
Option Explicit
Public Function Numbers31() As String
    Numbers31 = "ok"
    Constants 5
End Function
'== TNumbers32
Option Explicit
Public Function Numbers32() As String
    Numbers32 = "ok"
    Dim x As New RegExp: x.Pattern = "a": If Not x.Test("xay") Then Error 1000
End Function
'== TNumbers33
Option Explicit
Public Function Numbers33() As String
    Numbers33 = "ok"
    Dim x As Match: Set x = New Match
End Function
'== TNumbers34
Option Explicit
Public Function Numbers34() As String
    Numbers34 = "ok"
    Dim x As MatchCollection, y As SubMatches, z As Match
End Function
'== TNumbers35
Option Explicit
Public Function Numbers35() As String
    Numbers35 = "ok"
    Dim x: Set x = New VBA.RegExp: If TypeName(x) <> "RegExp" Then Error 1000
End Function
'== TNumbers36
Option Explicit
Public Function Numbers36() As String
    Numbers36 = "ok"
    Dim x: x = RegExp
End Function
'== TNumbers37
Option Explicit
Public Function Numbers37() As String
    Numbers37 = "ok"
    Dim x: x = Match(1)
End Function
'== TLoads1
Option Explicit
Public Function Loads1() As String
    Loads1 = "ok"
    Dim c As New Collection: On Error Resume Next: Load c: If Err <> 361 Then Error 1000
End Function
'== TLoads2
Option Explicit
Public Function Loads2() As String
    Loads2 = "ok"
    Load 5
End Function
'== TLoads3
Option Explicit
Public Function Loads3() As String
    Loads3 = "ok"
    Dim c As Collection: Load c, c
End Function
'== TLoads4
Option Explicit
Public Function Loads4() As String
    Loads4 = "ok"
    Load
End Function
'== TLoads5
Option Explicit
Public Function Loads5() As String
    Loads5 = "ok"
    Dim x: x = Load(Nothing)
End Function
'== TLoads6
Option Explicit
Public Function Loads6() As String
    Loads6 = "ok"
    Load = 5
End Function
'== TLoads7
Option Explicit
Public Function Loads7() As String
    Loads7 = "ok"
    Dim Load: Load = 5
End Function
'== TLoads8
Option Explicit
Public Function Loads8() As String
    Loads8 = "ok"
    Dim x: Set x = UserForms
End Function
'== TLoads9
Option Explicit
Public Function Loads9() As String
    Loads9 = "ok"
    Dim x: x = UserForms
End Function
'== TLoads10
Option Explicit
Public Function Loads10() As String
    Loads10 = "ok"
    UserForms = 5
End Function
'== TLoads11
Option Explicit
Public Function Loads11() As String
    Loads11 = "ok"
    Set UserForms = Nothing
End Function
'== TLoads12
Option Explicit
Public Function Loads12() As String
    Loads12 = "ok"
    Dim x: x = UserForms.Count: If x <> 0 Then Error 1000
End Function
'== TLoads13
Option Explicit
Public Function Loads13() As String
    Loads13 = "ok"
    Dim x: Set x = UserForms(0)
End Function
'== TLoads14
Option Explicit
Public Function Loads14() As String
    Loads14 = "ok"
    Dim x: Set x = UserForms.Item(0)
End Function
'== TLoads15
Option Explicit
Public Function Loads15() As String
    Loads15 = "ok"
    Dim x: Set x = UserForms.Add("Nope")
End Function
'== TLoads16
Option Explicit
Public Function Loads16() As String
    Loads16 = "ok"
    UserForms
End Function
'== TLoads17
Option Explicit
Public Function Loads17() As String
    Loads17 = "ok"
    Dim x: x = UserForms.Nope
End Function
'== TLoads18
Option Explicit
Public Function Loads18() As String
    Loads18 = "ok"
    Load "x"
End Function
'== TLoads19
Option Explicit
Public Function Loads19() As String
    Loads19 = "ok"
    Dim x: Load x
End Function
'== TLoads20
Option Explicit
Public Function Loads20() As String
    Loads20 = "ok"
    Dim x: Set x = Nothing: Load x
End Function
'== TLoads21
Option Explicit
Public Function Loads21() As String
    Loads21 = "ok"
    Dim x: Set x = New Collection: Unload x
End Function
'== TLoads22
Option Explicit
Public Function Loads22() As String
    Loads22 = "ok"
    Unload
End Function
'== TLoads23
Option Explicit
Public Function Loads23() As String
    Loads23 = "ok"
    Unload Nothing
End Function
'== TLoads24
Option Explicit
Public Function Loads24() As String
    Loads24 = "ok"
    Load Nothing
End Function
'== TLoads25
Option Explicit
Public Function Loads25() As String
    Loads25 = "ok"
    Dim x: x = VBA.UserForms.Count
End Function
'== TLoads26
Option Explicit
Public Function Loads26() As String
    Loads26 = "ok"
    VBA.Load Nothing
End Function
'== TLoads27
Option Explicit
Public Function Loads27() As String
    Loads27 = "ok"
    Call Load(Nothing)
End Function
'== TLoads28
Option Explicit
Public Function Loads28() As String
    Loads28 = "ok"
    Call Unload(Err)
End Function
'== TLoads29
Option Explicit
Public Function Loads29() As String
    Loads29 = "ok"
    Dim x: x = TypeName(UserForms): If x <> "Object" Then Error 1000
End Function
'== TLoads30
Option Explicit
Public Function Loads30() As String
    Loads30 = "ok"
    Dim x: For Each x In UserForms: Next
End Function
'== TLoads31
Option Explicit
Public Function Loads31() As String
    Loads31 = "ok"
    Dim x: x = UserForms.Parent
End Function
'== TLoads32
Option Explicit
Public Function Loads32() As String
    Loads32 = "ok"
    Dim x: x = UserForms.Add()
End Function
'== TLoads33
Option Explicit
Public Function Loads33() As String
    Loads33 = "ok"
    Dim x: x = UserForms("a")
End Function
'== TLoads34
Option Explicit
Public Function Loads34() As String
    Loads34 = "ok"
    Dim x: x = UserForms(-1)
End Function
'== TLoads35
Option Explicit
Public Function Loads35() As String
    Loads35 = "ok"
    UserForms.Remove 1
End Function
'== TGiven1
Option Explicit
Public Function Given1() As String
    Given1 = "ok"
    Dim v: v = Array(1, 5): Q v(1): If v(1) <> 6 Then Error 1000
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub Q(x As Long): x = x + 1: End Sub
Sub R(x, y): x = x + 1: y = y + 1: End Sub
Sub S(ParamArray a()): a(0) = a(0) + 1: End Sub
Function F(x): x = x + 1: F = x: End Function
Sub T(x): Set x = New Collection: End Sub
Sub U(x): x = Array(7, 8): End Sub
'== TGiven2
Option Explicit
Public Function Given2() As String
    Given2 = "ok"
    Dim v: v = Array(1, 5): Q v(1): If v(1) <> 5 Then Error 1000
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub Q(x As Long): x = x + 1: End Sub
Sub R(x, y): x = x + 1: y = y + 1: End Sub
Sub S(ParamArray a()): a(0) = a(0) + 1: End Sub
Function F(x): x = x + 1: F = x: End Function
Sub T(x): Set x = New Collection: End Sub
Sub U(x): x = Array(7, 8): End Sub
'== TGiven3
Option Explicit
Public Function Given3() As String
    Given3 = "ok"
    Dim v: v = Array(1, Array(2, 3)): P v(1)(0): If v(1)(0) <> 3 Then Error 1000
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub Q(x As Long): x = x + 1: End Sub
Sub R(x, y): x = x + 1: y = y + 1: End Sub
Sub S(ParamArray a()): a(0) = a(0) + 1: End Sub
Function F(x): x = x + 1: F = x: End Function
Sub T(x): Set x = New Collection: End Sub
Sub U(x): x = Array(7, 8): End Sub
'== TGiven4
Option Explicit
Public Function Given4() As String
    Given4 = "ok"
    Dim v: v = Array(1, 5): R v(0), v(0): If v(0) <> 3 Then Error 1000
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub Q(x As Long): x = x + 1: End Sub
Sub R(x, y): x = x + 1: y = y + 1: End Sub
Sub S(ParamArray a()): a(0) = a(0) + 1: End Sub
Function F(x): x = x + 1: F = x: End Function
Sub T(x): Set x = New Collection: End Sub
Sub U(x): x = Array(7, 8): End Sub
'== TGiven5
Option Explicit
Public Function Given5() As String
    Given5 = "ok"
    Dim v: v = Array(1, 5): S v(0): If v(0) <> 2 Then Error 1000
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub Q(x As Long): x = x + 1: End Sub
Sub R(x, y): x = x + 1: y = y + 1: End Sub
Sub S(ParamArray a()): a(0) = a(0) + 1: End Sub
Function F(x): x = x + 1: F = x: End Function
Sub T(x): Set x = New Collection: End Sub
Sub U(x): x = Array(7, 8): End Sub
'== TGiven6
Option Explicit
Public Function Given6() As String
    Given6 = "ok"
    Dim v: v = Array(1, 5): Dim x: x = F(v(0)) + v(0): If x <> 4 Then Error 1000
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub Q(x As Long): x = x + 1: End Sub
Sub R(x, y): x = x + 1: y = y + 1: End Sub
Sub S(ParamArray a()): a(0) = a(0) + 1: End Sub
Function F(x): x = x + 1: F = x: End Function
Sub T(x): Set x = New Collection: End Sub
Sub U(x): x = Array(7, 8): End Sub
'== TGiven7
Option Explicit
Public Function Given7() As String
    Given7 = "ok"
    Dim v: v = Array(1, 5): P (v(0)): If v(0) <> 1 Then Error 1000
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub Q(x As Long): x = x + 1: End Sub
Sub R(x, y): x = x + 1: y = y + 1: End Sub
Sub S(ParamArray a()): a(0) = a(0) + 1: End Sub
Function F(x): x = x + 1: F = x: End Function
Sub T(x): Set x = New Collection: End Sub
Sub U(x): x = Array(7, 8): End Sub
'== TGiven8
Option Explicit
Public Function Given8() As String
    Given8 = "ok"
    Dim v: v = Array(1, 5): T v(0): If TypeName(v(0)) <> "Collection" Then Error 1000
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub Q(x As Long): x = x + 1: End Sub
Sub R(x, y): x = x + 1: y = y + 1: End Sub
Sub S(ParamArray a()): a(0) = a(0) + 1: End Sub
Function F(x): x = x + 1: F = x: End Function
Sub T(x): Set x = New Collection: End Sub
Sub U(x): x = Array(7, 8): End Sub
'== TGiven9
Option Explicit
Public Function Given9() As String
    Given9 = "ok"
    Dim v: v = Array(1, 5): U v(0): If v(0)(1) <> 8 Then Error 1000
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub Q(x As Long): x = x + 1: End Sub
Sub R(x, y): x = x + 1: y = y + 1: End Sub
Sub S(ParamArray a()): a(0) = a(0) + 1: End Sub
Function F(x): x = x + 1: F = x: End Function
Sub T(x): Set x = New Collection: End Sub
Sub U(x): x = Array(7, 8): End Sub
'== TGiven10
Option Explicit
Public Function Given10() As String
    Given10 = "ok"
    Dim a(3) As Long, v: v = a: P v(1): If v(1) <> 1 Or a(1) <> 0 Then Error 1000
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub Q(x As Long): x = x + 1: End Sub
Sub R(x, y): x = x + 1: y = y + 1: End Sub
Sub S(ParamArray a()): a(0) = a(0) + 1: End Sub
Function F(x): x = x + 1: F = x: End Function
Sub T(x): Set x = New Collection: End Sub
Sub U(x): x = Array(7, 8): End Sub
'== TGiven11
Option Explicit
Public Function Given11() As String
    Given11 = "ok"
    Dim a(3) As Long, v: v = a: U v(1)
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub Q(x As Long): x = x + 1: End Sub
Sub R(x, y): x = x + 1: y = y + 1: End Sub
Sub S(ParamArray a()): a(0) = a(0) + 1: End Sub
Function F(x): x = x + 1: F = x: End Function
Sub T(x): Set x = New Collection: End Sub
Sub U(x): x = Array(7, 8): End Sub
'== TGiven12
Option Explicit
Public Function Given12() As String
    Given12 = "ok"
    Dim v: Set v = New Collection: v.Add 5: P v(1): If v(1) <> 5 Then Error 1000
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub Q(x As Long): x = x + 1: End Sub
Sub R(x, y): x = x + 1: y = y + 1: End Sub
Sub S(ParamArray a()): a(0) = a(0) + 1: End Sub
Function F(x): x = x + 1: F = x: End Function
Sub T(x): Set x = New Collection: End Sub
Sub U(x): x = Array(7, 8): End Sub
'== TGiven13
Option Explicit
Public Function Given13() As String
    Given13 = "ok"
    Dim v: v = 5: P v(1)
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub Q(x As Long): x = x + 1: End Sub
Sub R(x, y): x = x + 1: y = y + 1: End Sub
Sub S(ParamArray a()): a(0) = a(0) + 1: End Sub
Function F(x): x = x + 1: F = x: End Function
Sub T(x): Set x = New Collection: End Sub
Sub U(x): x = Array(7, 8): End Sub
'== TGiven14
Option Explicit
Public Function Given14() As String
    Given14 = "ok"
    Dim v: P v(1)
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub Q(x As Long): x = x + 1: End Sub
Sub R(x, y): x = x + 1: y = y + 1: End Sub
Sub S(ParamArray a()): a(0) = a(0) + 1: End Sub
Function F(x): x = x + 1: F = x: End Function
Sub T(x): Set x = New Collection: End Sub
Sub U(x): x = Array(7, 8): End Sub
'== TGiven15
Option Explicit
Public Function Given15() As String
    Given15 = "ok"
    Dim v: v = Array(1): P v(7)
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub Q(x As Long): x = x + 1: End Sub
Sub R(x, y): x = x + 1: y = y + 1: End Sub
Sub S(ParamArray a()): a(0) = a(0) + 1: End Sub
Function F(x): x = x + 1: F = x: End Function
Sub T(x): Set x = New Collection: End Sub
Sub U(x): x = Array(7, 8): End Sub
'== TGiven16
Option Explicit
Public Function Given16() As String
    Given16 = "ok"
    Dim v: v = Array(1): P v(0, 0)
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub Q(x As Long): x = x + 1: End Sub
Sub R(x, y): x = x + 1: y = y + 1: End Sub
Sub S(ParamArray a()): a(0) = a(0) + 1: End Sub
Function F(x): x = x + 1: F = x: End Function
Sub T(x): Set x = New Collection: End Sub
Sub U(x): x = Array(7, 8): End Sub
'== TGiven17
Option Explicit
Public Function Given17() As String
    Given17 = "ok"
    Dim v, w: v = Array(1): w = v: P v(0): If w(0) <> 1 Then Error 1000
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub Q(x As Long): x = x + 1: End Sub
Sub R(x, y): x = x + 1: y = y + 1: End Sub
Sub S(ParamArray a()): a(0) = a(0) + 1: End Sub
Function F(x): x = x + 1: F = x: End Function
Sub T(x): Set x = New Collection: End Sub
Sub U(x): x = Array(7, 8): End Sub
'== TGiven18
Option Explicit
Public Function Given18() As String
    Given18 = "ok"
    Dim v: v = Array(1): Call P(v(0)): If v(0) <> 2 Then Error 1000
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub Q(x As Long): x = x + 1: End Sub
Sub R(x, y): x = x + 1: y = y + 1: End Sub
Sub S(ParamArray a()): a(0) = a(0) + 1: End Sub
Function F(x): x = x + 1: F = x: End Function
Sub T(x): Set x = New Collection: End Sub
Sub U(x): x = Array(7, 8): End Sub
'== TGiven19
Option Explicit
Public Function Given19() As String
    Given19 = "ok"
    Dim v: ReDim v(2, 2): P v(1, 2): If v(1, 2) <> 1 Then Error 1000
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub Q(x As Long): x = x + 1: End Sub
Sub R(x, y): x = x + 1: y = y + 1: End Sub
Sub S(ParamArray a()): a(0) = a(0) + 1: End Sub
Function F(x): x = x + 1: F = x: End Function
Sub T(x): Set x = New Collection: End Sub
Sub U(x): x = Array(7, 8): End Sub
'== TGiven20
Option Explicit
Public Function Given20() As String
    Given20 = "ok"
    Dim v: v = Array(1): P ByVal v(0)
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub Q(x As Long): x = x + 1: End Sub
Sub R(x, y): x = x + 1: y = y + 1: End Sub
Sub S(ParamArray a()): a(0) = a(0) + 1: End Sub
Function F(x): x = x + 1: F = x: End Function
Sub T(x): Set x = New Collection: End Sub
Sub U(x): x = Array(7, 8): End Sub
'== TFields1
Option Explicit
Public Function Fields1() As String
    Fields1 = "ok"
    Dim c As New TFields1_C: c.V = Array(1, 2): P c.V(0): If c.V(0) <> 1 Then Error 1000
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub Q(x As Long): x = x + 1: End Sub
Sub R(x, y): x = x + 1: y = y + 1: End Sub
Sub S(ParamArray a()): a(0) = a(0) + 1: End Sub
Function F(x): x = x + 1: F = x: End Function
Sub T(x): Set x = New Collection: End Sub
Sub U(x): x = Array(7, 8): End Sub
'== TFields1_C class
Public V
Property Get P(): P = V: End Property
Sub M(x): x = x + 1: End Sub
'== TFields2
Option Explicit
Public Function Fields2() As String
    Fields2 = "ok"
    Dim c As New TFields2_C: c.V = Array(1, 2): P c.V(0): If c.V(0) <> 2 Then Error 1000
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub Q(x As Long): x = x + 1: End Sub
Sub R(x, y): x = x + 1: y = y + 1: End Sub
Sub S(ParamArray a()): a(0) = a(0) + 1: End Sub
Function F(x): x = x + 1: F = x: End Function
Sub T(x): Set x = New Collection: End Sub
Sub U(x): x = Array(7, 8): End Sub
'== TFields2_C class
Public V
Property Get P(): P = V: End Property
Sub M(x): x = x + 1: End Sub
'== TFields3
Option Explicit
Public Function Fields3() As String
    Fields3 = "ok"
    Dim c As New TFields3_C: c.V = Array(1, 2): P c.P()(0): If c.V(0) <> 1 Then Error 1000
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub Q(x As Long): x = x + 1: End Sub
Sub R(x, y): x = x + 1: y = y + 1: End Sub
Sub S(ParamArray a()): a(0) = a(0) + 1: End Sub
Function F(x): x = x + 1: F = x: End Function
Sub T(x): Set x = New Collection: End Sub
Sub U(x): x = Array(7, 8): End Sub
'== TFields3_C class
Public V
Property Get P(): P = V: End Property
Sub M(x): x = x + 1: End Sub
'== TFields4
Option Explicit
Public Function Fields4() As String
    Fields4 = "ok"
    Dim c As New TFields4_C, o As Object, v: Set o = c: v = Array(1): o.M v(0): If v(0) <> 2 Then Error 1000
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub Q(x As Long): x = x + 1: End Sub
Sub R(x, y): x = x + 1: y = y + 1: End Sub
Sub S(ParamArray a()): a(0) = a(0) + 1: End Sub
Function F(x): x = x + 1: F = x: End Function
Sub T(x): Set x = New Collection: End Sub
Sub U(x): x = Array(7, 8): End Sub
'== TFields4_C class
Public V
Property Get P(): P = V: End Property
Sub M(x): x = x + 1: End Sub
'== TFields5
Option Explicit
Public Function Fields5() As String
    Fields5 = "ok"
    Dim c As New TFields5_C, v: v = Array(1): c.M v(0): If v(0) <> 2 Then Error 1000
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub Q(x As Long): x = x + 1: End Sub
Sub R(x, y): x = x + 1: y = y + 1: End Sub
Sub S(ParamArray a()): a(0) = a(0) + 1: End Sub
Function F(x): x = x + 1: F = x: End Function
Sub T(x): Set x = New Collection: End Sub
Sub U(x): x = Array(7, 8): End Sub
'== TFields5_C class
Public V
Property Get P(): P = V: End Property
Sub M(x): x = x + 1: End Sub
'== TFields6
Option Explicit
Public Function Fields6() As String
    Fields6 = "ok"
    Dim c As New TFields6_C, o As Object: Set o = c: o.V = Array(1, 2): P o.V(0): If o.V(0) <> 1 Then Error 1000
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub Q(x As Long): x = x + 1: End Sub
Sub R(x, y): x = x + 1: y = y + 1: End Sub
Sub S(ParamArray a()): a(0) = a(0) + 1: End Sub
Function F(x): x = x + 1: F = x: End Function
Sub T(x): Set x = New Collection: End Sub
Sub U(x): x = Array(7, 8): End Sub
'== TFields6_C class
Public V
Property Get P(): P = V: End Property
Sub M(x): x = x + 1: End Sub
'== TFields7
Option Explicit
Public Function Fields7() As String
    Fields7 = "ok"
    Dim c As New TFields7_C, v: v = Array(1): CallByName c, "M", VbMethod, v(0): If v(0) <> 1 Then Error 1000
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub Q(x As Long): x = x + 1: End Sub
Sub R(x, y): x = x + 1: y = y + 1: End Sub
Sub S(ParamArray a()): a(0) = a(0) + 1: End Sub
Function F(x): x = x + 1: F = x: End Function
Sub T(x): Set x = New Collection: End Sub
Sub U(x): x = Array(7, 8): End Sub
'== TFields7_C class
Public V
Property Get P(): P = V: End Property
Sub M(x): x = x + 1: End Sub
'== TFields8
Option Explicit
Public Function Fields8() As String
    Fields8 = "ok"
    Dim c As New TFields8_C: c.V = Array(1, 2): c.V(0) = 5: If c.V(0) <> 1 Then Error 1000
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub Q(x As Long): x = x + 1: End Sub
Sub R(x, y): x = x + 1: y = y + 1: End Sub
Sub S(ParamArray a()): a(0) = a(0) + 1: End Sub
Function F(x): x = x + 1: F = x: End Function
Sub T(x): Set x = New Collection: End Sub
Sub U(x): x = Array(7, 8): End Sub
'== TFields8_C class
Public V
Property Get P(): P = V: End Property
Sub M(x): x = x + 1: End Sub
'== TFields9
Option Explicit
Public Function Fields9() As String
    Fields9 = "ok"
    Dim c As New TFields9_C: c.V = Array(1, 2): Mid(c.V(0), 1) = "7"
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub Q(x As Long): x = x + 1: End Sub
Sub R(x, y): x = x + 1: y = y + 1: End Sub
Sub S(ParamArray a()): a(0) = a(0) + 1: End Sub
Function F(x): x = x + 1: F = x: End Function
Sub T(x): Set x = New Collection: End Sub
Sub U(x): x = Array(7, 8): End Sub
'== TFields9_C class
Public V
Property Get P(): P = V: End Property
Sub M(x): x = x + 1: End Sub
'== TElse1
Option Explicit
Private Type Rec
a As Long
b() As Long
End Type
Public Function Else1() As String
    Else1 = "ok"
    Dim x: If 0 Then x = [a1]
End Function
'== TElse2
Option Explicit
Private Type Rec
a As Long
b() As Long
End Type
Public Function Else2() As String
    Else2 = "ok"
    Exit Function
    a:
    GoTo a
    b: GoTo b
End Function
'== TElse3
Option Explicit
Private Type Rec
a As Long
b() As Long
End Type
Public Function Else3() As String
    Else3 = "ok"
    Dim x: x = [If]
End Function
'== TElse4
Option Explicit
Private Type Rec
a As Long
b() As Long
End Type
Public Function Else4() As String
    Else4 = "ok"
    [a b] : GoTo c
    c:
End Function
'== TElse5
Option Explicit
Private Type Rec
a As Long
b() As Long
End Type
Public Function Else5() As String
    Else5 = "ok"
    Debug.Print Tab(5); 5; Tab(3)
End Function
'== TElse6
Option Explicit
Private Type Rec
a As Long
b() As Long
End Type
Public Function Else6() As String
    Else6 = "ok"
    Dim r As Rec: r .a = 5
End Function
'== TElse7
Option Explicit
Private Type Rec
a As Long
b() As Long
End Type
Public Function Else7() As String
    Else7 = "ok"
    Dim r As Rec: r!a = 5
End Function
'== TElse8
Option Explicit
Private Type Rec
a As Long
b() As Long
End Type
Public Function Else8() As String
    Else8 = "ok"
    Dim c As New Collection: ReDim c.Item(5)
End Function
'== TElse9
Option Explicit
Private Type Rec
a As Long
b() As Long
End Type
Public Function Else9() As String
    Else9 = "ok"
    Dim c As New Collection: ReDim c.Nope(5)
End Function
'== TElse10
Option Explicit
Private Type Rec
a As Long
b() As Long
End Type
Public Function Else10() As String
    Else10 = "ok"
    Dim o As Object: ReDim o.Nope(5)
End Function
'== TElse11
Option Explicit
Private Type Rec
a As Long
b() As Long
End Type
Public Function Else11() As String
    Else11 = "ok"
    Dim r As Rec: ReDim r.a(5)
End Function
'== TElse12
Option Explicit
Private Type Rec
a As Long
b() As Long
End Type
Public Function Else12() As String
    Else12 = "ok"
    Dim r As Rec: ReDim r.b(5)
End Function
