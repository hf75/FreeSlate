'== Labels form
'= Caption="Labels" Width=252 Height=200
'+ Label E0 6 6 42 18 Caption="Ef 0" SpecialEffect=0
'+ Label E1 54 6 42 18 Caption="Ef 1" SpecialEffect=1
'+ Label E2 102 6 42 18 Caption="Ef 2" SpecialEffect=2
'+ Label E3 150 6 42 18 Caption="Ef 3" SpecialEffect=3
'+ Label E6 198 6 42 18 Caption="Ef 6" SpecialEffect=6
'+ Label B1 6 30 60 18 Caption="Border" BorderStyle=1 BorderColor=&00FF0000
'+ Label B2 72 30 60 18 Caption="Border" BorderStyle=1
'+ Label A1 6 54 60 14 Caption="Left" BackColor=&00C0FFFF TextAlign=1
'+ Label A2 72 54 60 14 Caption="Middle" BackColor=&00C0FFFF TextAlign=2
'+ Label A3 138 54 60 14 Caption="Right" BackColor=&00C0FFFF TextAlign=3
'+ Label W1 6 72 60 40 Caption="Words that go on over several lines of it" BackColor=&00FFE0C0
'+ Label W2 72 72 60 40 Caption="Words that go on over several lines" WordWrap=False BackColor=&00FFE0C0
'+ Label W3 138 72 60 40 Caption="One\nTwo\nThree" TextAlign=2 BackColor=&00FFE0C0
'+ Label K1 6 118 60 14 Caption="Accelerate" Accelerator="c"
'+ Label D1 72 118 60 14 Caption="Disabled" Enabled=False
'+ Label D2 138 118 60 14 Caption="Dis&abled" Accelerator="a" Enabled=False BackColor=&00FFFFFF
'+ Label F1 6 136 90 24 Caption="Big one" FontSize=16 FontBold=True
'+ Label F2 102 136 90 24 Caption="Arial it." FontName="Arial" FontSize=12 FontItalic=True FontUnderline=True ForeColor=&000000FF
'+ Label T1 6 164 60 14 Caption="Through" BackStyle=0 BackColor=&0000FF00
'+ Label P1 72 164 90 30 Caption="Picture" Picture=#_sign.bmp PicturePosition=1 BackColor=&00FFFFFF
Option Explicit

'== Buttons form
'= Caption="Buttons" Width=240 Height=138
'+ CommandButton Focus 6 6 72 24 Caption="Focus"
'+ CommandButton Plain 84 6 72 24 Caption="Plain"
'+ CommandButton Deflt 162 6 72 24 Caption="Default" Default=True
'+ CommandButton Dis 6 36 72 24 Caption="Disabled" Enabled=False
'+ CommandButton Acc 84 36 72 24 Caption="Accelerate" Accelerator="c"
'+ CommandButton Col 162 36 72 24 Caption="Colored" BackColor=&0080FFFF ForeColor=&00FF0000
'+ CommandButton Wrap 6 66 72 36 Caption="A caption that takes some lines" WordWrap=True
'+ CommandButton NoWrap 84 66 72 36 Caption="A caption that takes one"
'+ CommandButton Lines 162 66 72 36 Caption="Two\nLines"
'+ CommandButton Bold 6 108 72 24 Caption="Bold 10" FontBold=True FontSize=10
'+ CommandButton Small 84 108 20 12 Caption="..."
'+ CommandButton Trans 162 108 72 24 Caption="Through" BackStyle=0
Option Explicit

'== PictureButtons form
'= Caption="PictureButtons" Width=246 Height=174
'+ CommandButton P0 6 6 54 36 Caption="At 0" Picture=#_sign.bmp PicturePosition=0
'+ CommandButton P1 66 6 54 36 Caption="At 1" Picture=#_sign.bmp PicturePosition=1
'+ CommandButton P2 126 6 54 36 Caption="At 2" Picture=#_sign.bmp PicturePosition=2
'+ CommandButton P3 186 6 54 36 Caption="At 3" Picture=#_sign.bmp PicturePosition=3
'+ CommandButton P4 6 48 54 36 Caption="At 4" Picture=#_sign.bmp PicturePosition=4
'+ CommandButton P5 66 48 54 36 Caption="At 5" Picture=#_sign.bmp PicturePosition=5
'+ CommandButton P6 126 48 54 36 Caption="At 6" Picture=#_sign.bmp PicturePosition=6
'+ CommandButton P7 186 48 54 36 Caption="At 7" Picture=#_sign.bmp PicturePosition=7
'+ CommandButton P8 6 90 54 36 Caption="At 8" Picture=#_sign.bmp PicturePosition=8
'+ CommandButton P9 66 90 54 36 Caption="At 9" Picture=#_sign.bmp PicturePosition=9
'+ CommandButton P10 126 90 54 36 Caption="At 10" Picture=#_sign.bmp PicturePosition=10
'+ CommandButton P11 186 90 54 36 Caption="At 11" Picture=#_sign.bmp PicturePosition=11
'+ CommandButton P12 6 132 54 36 Caption="At 12" Picture=#_sign.bmp PicturePosition=12
'+ CommandButton Only 66 132 54 36 Caption="" Picture=#_sign.bmp
'+ CommandButton Off 126 132 54 36 Caption="Off" Picture=#_sign.bmp Enabled=False
Option Explicit

'== Choices form
'= Caption="Choices" Width=246 Height=200
'+ CheckBox C1 6 6 72 18 Caption="Off"
'+ CheckBox C2 6 26 72 18 Caption="On" Value=True GroupName="g"
'+ CheckBox C3 6 46 72 18 Caption="Neither" TripleState=True Value=Null
'+ CheckBox C4 6 66 72 18 Caption="Disabled" Enabled=False
'+ CheckBox C5 6 86 72 18 Caption="Dis. on" Enabled=False Value=True GroupName="h"
'+ CheckBox C6 6 106 72 18 Caption="Flat" SpecialEffect=0 Value=True GroupName="i"
'+ CheckBox C7 6 126 72 18 Caption="Left" Alignment=0 Value=True GroupName="j"
'+ CheckBox C8 6 146 72 18 Caption="Color" BackColor=&00C0FFC0 Accelerator="o"
'+ CheckBox C9 6 166 72 30 Caption="A text of some lines beside it" WordWrap=True
'+ OptionButton O1 86 6 72 18 Caption="Off"
'+ OptionButton O2 86 26 72 18 Caption="On" Value=True GroupName="g"
'+ OptionButton O3 86 46 72 18 Caption="Neither" TripleState=True Value=Null
'+ OptionButton O4 86 66 72 18 Caption="Disabled" Enabled=False
'+ OptionButton O5 86 86 72 18 Caption="Dis. on" Enabled=False Value=True GroupName="h"
'+ OptionButton O6 86 106 72 18 Caption="Flat" SpecialEffect=0 Value=True GroupName="i"
'+ OptionButton O7 86 126 72 18 Caption="Left" Alignment=0 Value=True GroupName="j"
'+ OptionButton O8 86 146 72 18 Caption="Color" BackColor=&00C0FFC0 Accelerator="o"
'+ OptionButton O9 86 166 72 30 Caption="A text of some lines beside it" WordWrap=True
'+ ToggleButton T1 166 6 72 18 Caption="Off"
'+ ToggleButton T2 166 26 72 18 Caption="On" Value=True
'+ ToggleButton T3 166 46 72 18 Caption="Neither" TripleState=True Value=Null
'+ ToggleButton T4 166 66 72 18 Caption="Disabled" Enabled=False
'+ ToggleButton T5 166 86 72 18 Caption="Dis. on" Enabled=False Value=True
'+ ToggleButton T6 166 106 72 18 Caption="Color on" BackColor=&00C0FFC0 Value=True
'+ ToggleButton T7 166 126 72 38 Caption="Picture" Picture=#_sign.bmp
Option Explicit

'== Texts form
'= Caption="Texts" Width=246 Height=192
'+ TextBox E0 6 6 42 18 Value="Ef 0" SpecialEffect=0
'+ TextBox E1 54 6 42 18 Value="Ef 1" SpecialEffect=1
'+ TextBox E2 102 6 42 18 Value="Ef 2" SpecialEffect=2
'+ TextBox E3 150 6 42 18 Value="Ef 3" SpecialEffect=3
'+ TextBox E6 198 6 42 18 Value="Ef 6" SpecialEffect=6
'+ TextBox B1 6 30 60 18 Value="Border" SpecialEffect=0 BorderStyle=1 BorderColor=&00FF0000
'+ TextBox A2 72 30 60 18 Value="Middle" TextAlign=2
'+ TextBox A3 138 30 60 18 Value="Right" TextAlign=3
'+ TextBox M1 6 54 72 42 Value="Words that go on over several lines and more of them than fit" MultiLine=True
'+ TextBox M2 84 54 72 42 Value="Words that go on over several lines and more of them than fit" MultiLine=True ScrollBars=2
'+ TextBox M3 162 54 72 42 Value="One\nTwo that is long and goes on\nThree\nFour\nFive\nSix" MultiLine=True WordWrap=False ScrollBars=3
'+ TextBox P1 6 102 60 18 Value="secret" PasswordChar="*"
'+ TextBox D1 72 102 60 18 Value="Disabled" Enabled=False
'+ TextBox L1 138 102 60 18 Value="Locked" Locked=True
'+ TextBox F1 6 126 90 24 Value="Arial 14" FontName="Arial" FontSize=14
'+ TextBox S1 102 126 60 18 Value="No margin" SelectionMargin=False
'+ TextBox C1 168 126 60 18 Value="Color" BackColor=&00C0FFFF ForeColor=&000000FF
'+ TextBox H1 6 156 60 30 Value="A long text in one line" ScrollBars=1
'+ TextBox T1 72 156 60 18 Value="Through" BackStyle=0
Option Explicit

'== Lists form
'= Caption="Lists" Width=294 Height=192
'+ ListBox L1 6 6 66 60
'+ ListBox L2 78 6 66 60 ListStyle=1
'+ ListBox L3 150 6 66 60 MultiSelect=1
'+ ListBox L4 222 6 66 60 MultiSelect=1 ListStyle=1
'+ ListBox C1 6 72 100 60 ColumnCount=3 ColumnWidths="30 pt;40 pt;50 pt"
'+ ListBox H1 112 72 100 60 ColumnCount=2 ColumnHeads=True RowSource="Sheet1!A2:B6"
'+ ListBox N1 218 72 70 60 IntegralHeight=False SpecialEffect=3
'+ ListBox D1 6 138 66 48 Enabled=False
'+ ListBox F1 78 138 66 48 SpecialEffect=0 BorderStyle=1 TextAlign=2
'+ ListBox G1 150 138 66 48 FontSize=12 TextAlign=3 SpecialEffect=1
'+ ListBox R1 222 138 66 48 SpecialEffect=6 BackColor=&00C0FFFF ForeColor=&00FF0000
Option Explicit

'== Combos form
'= Caption="Combos" Width=240 Height=108
'+ ComboBox C1 6 6 72 18 Value="Text"
'+ ComboBox C2 84 6 72 18 Style=2
'+ ComboBox C3 162 6 72 18 DropButtonStyle=0 ShowDropButtonWhen=2
'+ ComboBox C4 6 30 72 18 DropButtonStyle=2 ShowDropButtonWhen=2 Value="Ellipsis"
'+ ComboBox C5 84 30 72 18 DropButtonStyle=3 ShowDropButtonWhen=2 Value="Reduce"
'+ ComboBox C6 162 30 72 18 ShowDropButtonWhen=0 Value="Never"
'+ ComboBox C7 6 54 72 18 ShowDropButtonWhen=2 Enabled=False Value="Disabled"
'+ ComboBox C8 84 54 72 18 ShowDropButtonWhen=2 SpecialEffect=0 BorderStyle=1 Value="Border"
'+ ComboBox C9 162 54 72 18 ShowDropButtonWhen=2 SpecialEffect=3 Value="Etched"
'+ ComboBox D1 6 78 72 24 ShowDropButtonWhen=2 FontSize=12 Value="Big"
'+ ComboBox D2 84 78 72 18 ShowDropButtonWhen=1 Value="Focus"
'+ ComboBox D3 162 78 72 18 ShowDropButtonWhen=2 TextAlign=3 Value="Right" SpecialEffect=1
Option Explicit

'== Dropped form
'= Caption="Dropped" Width=240 Height=108
'+ ComboBox C1 6 6 72 18 ShowDropButtonWhen=2
'+ ComboBox C2 100 6 90 18 ColumnCount=2 ColumnWidths="40 pt;50 pt" ListWidth=120 ListRows=4 ListStyle=1
Option Explicit

'== Frames form
'= Caption="Frames" Width=306 Height=176
'+ Frame E0 6 6 54 36 Caption="Ef 0" SpecialEffect=0
'+ Frame N0 6 48 54 24 Caption="" SpecialEffect=0
'+ Frame E1 66 6 54 36 Caption="Ef 1" SpecialEffect=1
'+ Frame N1 66 48 54 24 Caption="" SpecialEffect=1
'+ Frame E2 126 6 54 36 Caption="Ef 2" SpecialEffect=2
'+ Frame N2 126 48 54 24 Caption="" SpecialEffect=2
'+ Frame E3 186 6 54 36 Caption="Ef 3" SpecialEffect=3
'+ Frame N3 186 48 54 24 Caption="" SpecialEffect=3
'+ Frame E6 246 6 54 36 Caption="Ef 6" SpecialEffect=6
'+ Frame N6 246 48 54 24 Caption="" SpecialEffect=6
'+ Frame B1 6 78 60 36 Caption="Border" BorderStyle=1 SpecialEffect=0
'+ Frame B2 72 78 60 36 Caption="Blue" BorderStyle=1 SpecialEffect=0 BorderColor=&00FF0000 ForeColor=&000000FF
'+ Frame D1 138 78 60 36 Caption="Disabled" Enabled=False
'+ Frame S1 204 78 90 60 Caption="Scrolls" ScrollBars=3 ScrollHeight=200 ScrollWidth=200 ScrollTop=20
'+ CommandButton Within in S1 6 30 60 24 Caption="Inside"
'+ Frame P1 6 120 60 48 Caption="Picture" Picture=#_sign.bmp PictureAlignment=2
'+ Frame T1 72 120 60 48 Caption="Tiled" Picture=#_sign.bmp PictureTiling=True
'+ Frame F1 138 120 60 48 Caption="Bold" FontBold=True FontSize=12 BackColor=&00C0FFFF
'+ Frame F2 in F1 6 6 40 20 Caption="in it"
Option Explicit

'== Pages form
'= Caption="Pages" Width=384 Height=204
'+ MultiPage M1 6 6 120 60
'+ MultiPage M2 132 6 120 60 Style=1
'+ MultiPage M3 258 6 60 60 Style=2
'+ MultiPage M4 6 72 120 60 TabOrientation=1
'+ MultiPage M5 132 72 120 60 TabOrientation=2
'+ MultiPage M6 258 72 120 60 TabOrientation=3
'+ MultiPage M7 6 138 120 60 TabFixedWidth=30 TabFixedHeight=20 BackColor=&00C0FFFF
'+ MultiPage M8 132 138 120 60 Enabled=False
'+ MultiPage M9 258 138 120 60 FontSize=11 ForeColor=&000000FF
'+ CommandButton Go in M1.Page1 6 6 60 20 Caption="Inside"
Option Explicit

'== Strips form
'= Caption="Strips" Width=384 Height=204
'+ TabStrip M1 6 6 120 60
'+ TabStrip M2 132 6 120 60 Style=1
'+ TabStrip M3 258 6 60 60 Style=2
'+ TabStrip M4 6 72 120 60 TabOrientation=1
'+ TabStrip M5 132 72 120 60 TabOrientation=2
'+ TabStrip M6 258 72 120 60 TabOrientation=3
'+ TabStrip M7 6 138 120 60 MultiRow=True
'+ TabStrip M8 132 138 120 60
'+ TabStrip M9 258 138 120 60 Style=1 MultiRow=True
Option Explicit

'== Bars form
'= Caption="Bars" Width=210 Height=138
'+ ScrollBar V1 6 6 12 80
'+ ScrollBar V2 24 6 12 80 Value=5000
'+ ScrollBar V3 42 6 20 80 Max=10 LargeChange=5 Value=3
'+ ScrollBar V4 68 6 12 80 ProportionalThumb=False Value=16000
'+ ScrollBar V5 86 6 12 80 Enabled=False
'+ ScrollBar V6 104 6 12 20
'+ ScrollBar H1 122 6 80 12 Max=100 Value=50
'+ ScrollBar H2 122 24 80 12 Orientation=1 BackColor=&00C0FFFF ForeColor=&000000FF
'+ ScrollBar H3 122 42 80 20 Orientation=0 Max=100 LargeChange=50
'+ ScrollBar H4 122 68 24 12
'+ SpinButton S1 6 92 12 30
'+ SpinButton S2 24 92 30 12
'+ SpinButton S3 60 92 20 40 Enabled=False
'+ SpinButton S4 86 92 24 24
'+ SpinButton S5 116 92 60 20 Orientation=1 BackColor=&00C0FFFF ForeColor=&000000FF
Option Explicit

'== Images form
'= Caption="Images" Width=252 Height=162
'+ Image M0 6 6 54 48 Picture=#_field.bmp PictureSizeMode=0
'+ Image M1 66 6 54 48 Picture=#_field.bmp PictureSizeMode=1
'+ Image M3 126 6 54 48 Picture=#_field.bmp PictureSizeMode=3
'+ Image A0 6 60 42 36 Picture=#_sign.bmp PictureAlignment=0
'+ Image A1 54 60 42 36 Picture=#_sign.bmp PictureAlignment=1
'+ Image A2 102 60 42 36 Picture=#_sign.bmp PictureAlignment=2
'+ Image A3 150 60 42 36 Picture=#_sign.bmp PictureAlignment=3
'+ Image A4 198 60 42 36 Picture=#_sign.bmp PictureAlignment=4
'+ Image E0 6 102 42 24 SpecialEffect=0 BorderStyle=0
'+ Image E1 54 102 42 24 SpecialEffect=1 BorderStyle=0
'+ Image E2 102 102 42 24 SpecialEffect=2 BorderStyle=0
'+ Image E3 150 102 42 24 SpecialEffect=3 BorderStyle=0
'+ Image E6 198 102 42 24 SpecialEffect=6 BorderStyle=0
'+ Image T1 186 6 54 48 Picture=#_sign.bmp PictureTiling=True
'+ Image B1 6 132 42 24 BorderColor=&00FF0000 BackColor=&00C0FFFF
'+ Image N1 54 132 42 24 BackStyle=0
'+ Image D1 102 132 42 24 Picture=#_sign.bmp Enabled=False
Option Explicit

'== FormBorder form
'= Caption="FormBorder" Width=120 Height=60 BorderStyle=1 BorderColor=&000000FF BackColor=&00C0FFFF
'+ Label L1 6 6 60 12 Caption="Border"
Option Explicit

'== FormRaised form
'= Caption="FormRaised" Width=120 Height=60 SpecialEffect=1
'+ Label L1 6 6 60 12 Caption="Effect" BackStyle=0
Option Explicit

'== FormSunken form
'= Caption="FormSunken" Width=120 Height=60 SpecialEffect=2
'+ Label L1 6 6 60 12 Caption="Effect" BackStyle=0
Option Explicit

'== FormEtched form
'= Caption="FormEtched" Width=120 Height=60 SpecialEffect=3
'+ Label L1 6 6 60 12 Caption="Effect" BackStyle=0
Option Explicit

'== FormBump form
'= Caption="FormBump" Width=120 Height=60 SpecialEffect=6
'+ Label L1 6 6 60 12 Caption="Effect" BackStyle=0
Option Explicit

'== FormTiled form
'= Caption="FormTiled" Width=120 Height=60 Picture=#_sign.bmp PictureTiling=True
'+ Label L1 6 6 60 12 Caption="Through" BackStyle=0
Option Explicit

'== FormPictured form
'= Caption="FormPictured" Width=120 Height=60 Picture=#_field.bmp PictureSizeMode=3
'+ Label L1 6 6 60 12 Caption="Behind"
Option Explicit

'== FormScrolls form
'= Caption="FormScrolls" Width=150 Height=90 ScrollBars=3 ScrollWidth=300 ScrollHeight=200 KeepScrollBarsVisible=3
'+ Label L1 6 6 60 12 Caption="Scrolled"
'+ CommandButton B1 100 100 60 24 Caption="Far"
Option Explicit

'== FormZoomed form
'= Caption="FormZoomed" Width=240 Height=150 Zoom=150
'+ Label L1 6 6 60 12 Caption="Zoomed"
'+ TextBox T1 6 20 60 18 Value="Text"
'+ CheckBox C1 6 42 60 18 Caption="Check" Value=True
'+ OptionButton O1 70 42 60 18 Caption="Option" Value=True
'+ CommandButton B1 70 6 60 24 Caption="Button"
'+ ComboBox D1 6 64 60 18 ShowDropButtonWhen=2 Value="Combo"
'+ ListBox L2 70 64 60 30
'+ ScrollBar S1 140 6 12 60
Option Explicit

'== Questions
Option Explicit

Private Sub Away()
    Do While UserForms.Count > 0
        Unload UserForms(0)
    Loop
End Sub

Private Sub Fill(list As Object, ByVal count As Long)
    Dim i As Long
    For i = 1 To count
        list.AddItem Choose((i - 1) Mod 6 + 1, "Apple", "Pear", "Plum", "Quince", "Cherry", "Fig")
    Next
End Sub

Public Function LookLabels() As String
    Away
    Labels.Show vbModeless
    DoEvents
End Function

Public Function LookButtons() As String
    Away
    Buttons.Show vbModeless
    DoEvents
End Function

Public Function LookPictureButtons() As String
    Away
    PictureButtons.Show vbModeless
    DoEvents
End Function

Public Function LookChoices() As String
    Away
    Choices.Show vbModeless
    DoEvents
End Function

Public Function LookTexts() As String
    Away
    Texts.Show vbModeless
    DoEvents
End Function

Public Function LookLists() As String
    Away
    Dim i As Long, texts As Variant, numbers As Variant
    texts = Array("Name", "Apple", "Pear", "Plum", "Quince", "Cherry"): numbers = Array("Number", 1, 2.5, 30, 400, 5000)
    For i = 0 To 5: Sheet1.Cells(i + 1, 1).Value = texts(i): Sheet1.Cells(i + 1, 2).Value = numbers(i): Next
    With Lists
        Fill .L1, 9: .L1.ListIndex = 1
        Fill .L2, 3: .L2.ListIndex = 1
        Fill .L3, 4: .L3.Selected(0) = True: .L3.Selected(2) = True
        Fill .L4, 9: .L4.Selected(0) = True: .L4.Selected(2) = True
        Fill .C1, 4: .C1.List(0, 1) = "red": .C1.List(1, 1) = "green and more": .C1.List(1, 2) = "x": .C1.ListIndex = 1
        .H1.ListIndex = 0
        Fill .N1, 6: Fill .D1, 3: Fill .F1, 3: Fill .G1, 2: Fill .R1, 5
        .D1.ListIndex = 0: .R1.ListIndex = 1
    End With
    Lists.Show vbModeless
    DoEvents
End Function

Public Function LookCombos() As String
    Away
    With Combos
        Fill .C1, 3: Fill .C2, 3: .C2.ListIndex = 1
    End With
    Combos.Show vbModeless
    DoEvents
End Function

Public Function LookFrames() As String
    Away
    Frames.Show vbModeless
    DoEvents
End Function

Public Function LookPages() As String
    Away
    Pages.Show vbModeless
    DoEvents
End Function

Public Function LookStrips() As String
    Away
    Dim i As Long
    With Strips
        For i = 3 To 7
            .M7.Tabs.Add , "Tab" & i
            .M8.Tabs.Add , "Tab" & i
            .M9.Tabs.Add , "Tab" & i
        Next
        .M7.Value = 1
        .M8.Tabs(1).Enabled = False
        .M8.Tabs(0).Accelerator = "a"
    End With
    Strips.Show vbModeless
    DoEvents
End Function

Public Function LookBars() As String
    Away
    Bars.Show vbModeless
    DoEvents
End Function

Public Function LookImages() As String
    Away
    Images.Show vbModeless
    DoEvents
End Function

Public Function LookFormBorder() As String
    Away
    FormBorder.Show vbModeless
    DoEvents
End Function

Public Function LookFormRaised() As String
    Away
    FormRaised.Show vbModeless
    DoEvents
End Function

Public Function LookFormSunken() As String
    Away
    FormSunken.Show vbModeless
    DoEvents
End Function

Public Function LookFormEtched() As String
    Away
    FormEtched.Show vbModeless
    DoEvents
End Function

Public Function LookFormBump() As String
    Away
    FormBump.Show vbModeless
    DoEvents
End Function

Public Function LookFormTiled() As String
    Away
    FormTiled.Show vbModeless
    DoEvents
End Function

Public Function LookFormPictured() As String
    Away
    FormPictured.Show vbModeless
    DoEvents
End Function

Public Function LookFormScrolls() As String
    Away
    FormScrolls.Show vbModeless
    DoEvents
End Function

Public Function LookFormZoomed() As String
    Away
    FormZoomed.Show vbModeless
    DoEvents
End Function

Public Function LookFirstList() As String
    Away
    Fill Dropped.C1, 9
    Dropped.C1.ListIndex = 2
    Dropped.Show vbModeless
    DoEvents
    Dropped.C1.DropDown
    DoEvents
End Function

Public Function LookSecondList() As String
    Away
    Fill Dropped.C2, 6
    Dropped.C2.List(0, 1) = "red"
    Dropped.C2.List(1, 1) = "green"
    Dropped.C2.ListIndex = 1
    Dropped.Show vbModeless
    Dropped.C2.SetFocus
    DoEvents
    Dropped.C2.DropDown
    DoEvents
End Function

Public Function LookPressed() As String
    Away
    Buttons.Show vbModeless
    DoEvents
    Hands.Down "Buttons", 100, 12
End Function

Public Function LookSelected() As String
    Away
    Texts.Show vbModeless
    DoEvents
    Texts.M2.SetFocus
    Texts.M2.SelStart = 6
    Texts.M2.SelLength = 30
    DoEvents
End Function

Public Function LookFocused() As String
    Away
    Choices.Show vbModeless
    DoEvents
    Choices.O9.SetFocus
    DoEvents
End Function

Public Function LookToggled() As String
    Away
    Choices.Show vbModeless
    DoEvents
    Choices.T1.SetFocus
    DoEvents
End Function

Public Function LookPageFocused() As String
    Away
    Pages.Show vbModeless
    DoEvents
    Pages.M1.Value = 1
    Pages.M1.SetFocus
    DoEvents
End Function

Public Function LookBarFocused() As String
    Away
    Bars.Show vbModeless
    DoEvents
    Bars.V2.SetFocus
    DoEvents
End Function
