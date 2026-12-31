' SmartArt diagrams: the lists to choose from, new diagrams, their points and where they go, looks, the shapes of points and their texts, protected
' sheets, what becomes of held objects, the clipboard. What depends on whose definitions draw a diagram is not asked: names, kinds, places and sizes of
' its shapes, and the sizes of its texts.
Option Explicit

' A diagram with a text for its points, made by adding at the top and demoting: "1:A 2:A1 1:B".
Private Function Built(layout As Long, points As String) As Shape
    Dim s As Shape, i As Long, j As Long, n As Object, all As Variant
    Set s = Fresh.Shapes.AddSmartArt(Application.SmartArtLayouts(layout), 10, 10, 400, 300)
    Do While s.SmartArt.AllNodes.Count > 0
        s.SmartArt.AllNodes(1).Delete
    Loop
    all = Split(points, " ")
    For i = 0 To UBound(all)
        Set n = s.SmartArt.Nodes.Add
        n.TextFrame2.TextRange.Text = Mid$(all(i), 3)
        For j = 2 To CLng(Left$(all(i), 1))
            s.SmartArt.AllNodes(i + 1).Demote
        Next
    Next
    Set Built = s
End Function

' The same made by adding below, for layouts that show points of every level in shapes of their own; "2a:" is an assistant.
Private Function Grown(layout As Long, points As String) As Object
    Dim a As Object, i As Long, all As Variant, n As Object, last(0 To 9) As Object, level As Long
    Set a = Fresh.Shapes.AddSmartArt(Application.SmartArtLayouts(layout), 10, 10, 400, 300).SmartArt
    Do While a.AllNodes.Count > 1
        a.AllNodes(a.AllNodes.Count).Delete
    Loop
    all = Split(points, " ")
    For i = 0 To UBound(all)
        level = CLng(Left$(all(i), 1))
        If i = 0 Then
            Set n = a.AllNodes(1)
        ElseIf level = 1 Then
            Set n = last(1).AddNode(2)
        ElseIf Mid$(all(i), 2, 1) = "a" Then
            Set n = last(level - 1).AddNode(1, 2)
        Else
            Set n = last(level - 1).AddNode(5)
        End If
        n.TextFrame2.TextRange.Text = Mid$(all(i), InStr(all(i), ":") + 1)
        Set last(level) = n
    Next
    Set Grown = a
End Function

' The points in their order: level, an a behind it for an assistant, text.
Private Function Tree(a As Object) As String
    Dim n As Object, s As String
    On Error Resume Next
    For Each n In a.AllNodes
        s = s & " " & n.Level & IIf(n.Type = 2, "a", "") & ":" & n.TextFrame2.TextRange.Text
    Next
    Tree = Mid$(s, 2)
End Function

' Notes the error of what was tried and how many points there are now.
Private Sub Tried(s As Shape, what As String)
    Dim e As Long
    e = Err.Number
    Err.Clear
    T what & " " & e & " | " & s.SmartArt.AllNodes.Count
End Sub

Function Lists() As String
    Dim l As Object, which As Variant, k As Variant, i As Long, x As Object
    On Error Resume Next
    For Each which In Array("SmartArtLayouts", "SmartArtQuickStyles", "SmartArtColors")
        Set l = CallByName(Application, CStr(which), VbGet): Er
        P TypeName(l): Er
        Q l, "Count", "Creator", "Parent", "Application"
        P l.Parent Is Application: Er
        P l Is CallByName(Application, CStr(which), VbGet): Er
        P TypeName(l(1)): Er
        Q l(1), "Creator", "Parent", "Application"
        P l(1) Is l(1): Er
        P l(1).Parent Is l: Er
        P Len(l(1).Name) > 0: Er
        For Each k In Array(0, -1, 1000, 1.4, 1.6, "2", "x", "", True, Empty, Null)
            P l(k).Id: Er
        Next
        P l(Nothing).Id: Er
        P l(l(1)).Id: Er
        P l(l(1).Id).Id = l(1).Id: Er
        P l(UCase$(l(1).Id)).Id: Er
        P l(l(1).Name).Id: Er
        P l.Item(l.Count).Id = l(l.Count).Id: Er
        i = 0
        For Each x In l
            i = i + 1
        Next
        P i: Er
        l(1).Name = "x": Er
    Next
    Lists = Done()
End Function

Private Function Told(l As Object) As String
    Dim x As Object
    On Error Resume Next
    For Each x In l
        T x.Id & " " & x.Category: Er
    Next
    Told = Done()
End Function

Function LayoutIds() As String
    LayoutIds = Told(Application.SmartArtLayouts)
End Function

Function StyleIds() As String
    StyleIds = Told(Application.SmartArtQuickStyles)
End Function

Function ColorIds() As String
    ColorIds = Told(Application.SmartArtColors)
End Function

Function Made() As String
    Dim s As Shape, a As Object
    On Error Resume Next
    Set s = Fresh.Shapes.AddSmartArt(Application.SmartArtLayouts(1)): Er
    Ps Round(s.Left, 1), Round(s.Top, 1), s.Width, s.Height: Er
    Q s, "Name", "Type", "AutoShapeType", "HasSmartArt", "HasChart", "Child", "Connector", "ConnectionSiteCount", "Placement"
    Q s, "LockAspectRatio", "Rotation", "HorizontalFlip", "VerticalFlip", "ShapeStyle", "BackgroundStyle", "BlackWhiteMode", "AlternativeText", "Title", "Visible", "ZOrderPosition"
    P TypeName(s.DrawingObject): Er
    P s.TopLeftCell: Er
    P s.BottomRightCell: Er
    P s.Fill.Visible: Er
    P s.Fill.Type: Er
    P s.Fill.Transparency: Er
    P s.Line.Visible: Er
    P s.TextFrame2.HasText: Er
    P s.TextFrame2.TextRange.Text: Er
    P s.TextFrame2.VerticalAnchor: Er
    P s.TextFrame.Characters.Text: Er
    P TypeName(s.TextEffect): Er
    P TypeName(s.Chart): Er
    Set a = s.SmartArt: Er
    P TypeName(a): Er
    Q a, "Creator", "Parent", "Application", "AllNodes", "Nodes", "Layout", "QuickStyle", "Color", "Reverse"
    P a Is s.SmartArt: Er
    P a.Parent.Name: Er
    P a.Layout.Id: Er
    P a.QuickStyle.Id: Er
    P a.Color.Id: Er
    P a.Layout.Name = Application.SmartArtLayouts(1).Name: Er
    P a.Layout.Description = Application.SmartArtLayouts(1).Description: Er
    P a.Layout.Category: Er
    P TypeName(a.Layout.Parent): Er
    P TypeName(a.QuickStyle.Parent): Er
    P TypeName(a.Color.Parent): Er
    P TypeName(a.AllNodes.Parent): Er
    P TypeName(a.Nodes.Parent): Er
    Q a.AllNodes, "Count", "Creator", "Application"
    Q a.AllNodes(1), "Creator", "Application", "Parent", "Level", "Type", "Hidden", "Nodes", "Shapes", "TextFrame2", "ParentNode", "OrgChartLayout"
    P a.AllNodes Is a.AllNodes: Er
    P a.AllNodes(1) Is a.AllNodes(1): Er
    P a.AllNodes(1) Is a.Nodes(1): Er
    P a.AllNodes(0).Level: Er
    P a.AllNodes(6).Level: Er
    P a.AllNodes(-1).Level: Er
    P a.AllNodes("1").Level: Er
    P a.AllNodes("x").Level: Er
    P a.AllNodes(1.6).Level: Er
    P a.AllNodes(1).Nodes.Count: Er
    P a.AllNodes(1).Nodes(1).Level: Er
    s.AutoShapeType = 5: Er
    s.Rotation = 10: Er
    s.Flip 0: Er
    s.ShapeStyle = 5: Er
    P s.ShapeStyle: Er
    s.BackgroundStyle = 3: Er
    P s.BackgroundStyle: Er
    s.PickUp: Er
    s.Apply: Er
    s.SetShapesDefaultProperties: Er
    s.RerouteConnections: Er
    s.BlackWhiteMode = 3: Er
    P s.BlackWhiteMode: Er
    s.Ungroup: Er
    s.Fill.ForeColor.RGB = 255: Er
    P s.Fill.ForeColor.RGB: Er
    s.Line.Weight = 2: Er
    P s.Line.Weight: Er
    P s.Duplicate.Name: Er
    P s.Parent.Shapes.Count: Er
    Made = Done()
End Function

Function Places() As String
    Dim w As Worksheet, o As Object, s As Shape, i As Long
    On Error Resume Next
    Set w = Fresh
    w.Range("D9").Select
    Set o = w.Shapes
    Set s = o.AddSmartArt(Application.SmartArtLayouts(1), 30, 40): Er
    Ps Round(s.Left, 2), Round(s.Top, 2), s.Width, s.Height: Er
    Set s = o.AddSmartArt(Application.SmartArtLayouts(1), 30, 40, 200): Er
    Ps Round(s.Left, 2), Round(s.Top, 2), s.Width, s.Height: Er
    Set s = o.AddSmartArt(Application.SmartArtLayouts(1), , , 200, 100): Er
    Ps Round(s.Left, 2), Round(s.Top, 2), s.Width, s.Height: Er
    Set s = o.AddSmartArt(Application.SmartArtLayouts(1), -5, -7, 200, 100): Er
    Ps Round(s.Left, 2), Round(s.Top, 2), s.Width, s.Height: Er
    Set s = o.AddSmartArt(Application.SmartArtLayouts(1), 10, 10, -3, 100): Er
    Ps Round(s.Left, 2), Round(s.Top, 2), s.Width, s.Height: Er
    Set s = o.AddSmartArt(Application.SmartArtLayouts(97), 10, 10, 0, 0): Er
    Ps Round(s.Left, 2), Round(s.Top, 2), s.Width, s.Height: Er
    P s.SmartArt.AllNodes.Count: Er
    s.SmartArt.AllNodes(1).TextFrame2.TextRange.Text = "x": Er
    s.Width = 300: Er
    s.Height = 200: Er
    P s.SmartArt.AllNodes(1).Shapes(1).Width > 10: Er
    s.SmartArt.AllNodes(1).AddNode 5: Er
    P s.SmartArt.AllNodes.Count: Er
    Set s = Nothing
    Set s = o.AddSmartArt(1): Er
    Set s = o.AddSmartArt("urn:microsoft.com/office/officeart/2005/8/layout/default"): Er
    Set s = o.AddSmartArt(Application.SmartArtColors(1)): Er
    Set s = o.AddSmartArt(): Er
    For i = 1 To w.Shapes.Count
        T w.Shapes(i).Name
    Next
    Places = Done()
End Function

' With how many points on which levels a new diagram begins.
Private Function Begun(first As Long, last As Long) As String
    Dim w As Worksheet, s As Shape, i As Long, n As Object, r As String
    On Error Resume Next
    Set w = Fresh
    For i = first To last
        Set s = w.Shapes.AddSmartArt(Application.SmartArtLayouts(i), 10, 10, 400, 300): Er
        r = ""
        For Each n In s.SmartArt.AllNodes
            r = r & n.Level & IIf(n.Type = 2, "a", "")
        Next
        T i & " " & r & " " & s.SmartArt.Nodes.Count
        s.Delete
    Next
    Begun = Done()
End Function

Function Begun1() As String
    Begun1 = Begun(1, 53)
End Function

Function Begun2() As String
    Begun2 = Begun(54, 106)
End Function

Function Begun3() As String
    Begun3 = Begun(107, 159)
End Function

' A point added at every place beside the second one, as a point and as an assistant.
Private Function Ways(layout As Long) As String
    Dim a As Object, k As Long, kind As Long, n As Object, i As Long
    On Error Resume Next
    For kind = 1 To 2
        For k = 0 To 6
            Set a = Fresh.Shapes.AddSmartArt(Application.SmartArtLayouts(layout), 10, 10, 400, 300).SmartArt
            For i = 1 To a.AllNodes.Count
                a.AllNodes(i).TextFrame2.TextRange.Text = Chr$(64 + i)
            Next
            If k = 0 And kind = 1 Then T "layout " & layout & ": " & Tree(a)
            Set n = Nothing
            Err.Clear
            Set n = a.AllNodes(2).AddNode(k, kind): Er
            n.TextFrame2.TextRange.Text = "new"
            Err.Clear
            T k & " " & kind & " -> " & Tree(a)
        Next
    Next
    Ways = Done()
End Function

Function Ways1() As String
    Ways1 = Ways(1)
End Function

Function Ways5() As String
    Ways5 = Ways(5)
End Function

Function Ways7() As String
    Ways7 = Ways(7)
End Function

Function Ways39() As String
    Ways39 = Ways(39)
End Function

Function Ways93() As String
    Ways93 = Ways(93)
End Function

Function Ways97() As String
    Ways97 = Ways(97)
End Function

' Diagrams emptied and filled again.
Function Emptied() As String
    Dim s As Shape, a As Object, k As Variant, i As Long, n As Object
    On Error Resume Next
    For Each k In Array(1, 93, 97, 39, 76)
        Set s = Fresh.Shapes.AddSmartArt(Application.SmartArtLayouts(CLng(k)), 10, 10, 400, 300)
        Set a = s.SmartArt
        For i = 1 To 9
            If a.AllNodes.Count = 0 Then Exit For
            a.AllNodes(1).Delete: Er
        Next
        T k & " emptied: " & a.AllNodes.Count & " " & a.Nodes.Count
        a.Nodes.Add.TextFrame2.TextRange.Text = "A": Er
        a.Nodes.Add.TextFrame2.TextRange.Text = "B": Er
        T Tree(a)
        a.AllNodes.Add.TextFrame2.TextRange.Text = "C": Er
        T Tree(a)
        a.AllNodes(2).Demote: Er
        T Tree(a)
        a.Nodes(1).Nodes.Add.TextFrame2.TextRange.Text = "D": Er
        T Tree(a)
        a.AllNodes.Add.TextFrame2.TextRange.Text = "E": Er
        T Tree(a)
    Next
    Emptied = Done()
End Function

' What becomes of the points when each of them is deleted or moved.
Private Function Moved(what As String, layout As Long, points As String) As String
    Dim a As Object, i As Long
    On Error Resume Next
    Set a = Grown(layout, points): Er
    T what & " " & layout & ": " & Tree(a)
    For i = 1 To UBound(Split(points, " ")) + 1
        Set a = Grown(layout, points)
        Err.Clear
        CallByName a.AllNodes(i), what, VbMethod: Er
        T i & " -> " & Tree(a)
    Next
    Moved = Done()
End Function

Function DeletedTree() As String
    DeletedTree = Moved("Delete", 97, "1:A 2:B 3:C 4:D 3:E 2:F 3:G")
End Function

Function PromotedTree() As String
    PromotedTree = Moved("Promote", 97, "1:A 2:B 3:C 4:D 3:E 2:F 3:G")
End Function

Function DemotedTree() As String
    DemotedTree = Moved("Demote", 97, "1:A 2:B 3:C 4:D 3:E 2:F 3:G")
End Function

Function RaisedUpTree() As String
    RaisedUpTree = Moved("ReorderUp", 97, "1:A 2:B 3:C 4:D 3:E 2:F 3:G")
End Function

Function LoweredDownTree() As String
    LoweredDownTree = Moved("ReorderDown", 97, "1:A 2:B 3:C 4:D 3:E 2:F 3:G")
End Function

Function DeletedStaff() As String
    DeletedStaff = Moved("Delete", 93, "1:A 2a:P 2a:Q 2:B 3a:R 3:C 2:D")
End Function

Function PromotedStaff() As String
    PromotedStaff = Moved("Promote", 93, "1:A 2a:P 2a:Q 2:B 3a:R 3:C 2:D")
End Function

Function DemotedStaff() As String
    DemotedStaff = Moved("Demote", 93, "1:A 2a:P 2a:Q 2:B 3a:R 3:C 2:D")
End Function

Function RaisedUpStaff() As String
    RaisedUpStaff = Moved("ReorderUp", 93, "1:A 2a:P 2a:Q 2:B 3a:R 3:C 2:D")
End Function

Function LoweredDownStaff() As String
    LoweredDownStaff = Moved("ReorderDown", 93, "1:A 2a:P 2a:Q 2:B 3a:R 3:C 2:D")
End Function

' The same in a layout that shows lower points within the shape of the one above them.
Function MovedWithin() As String
    Dim s As Shape, what As Variant, i As Long, k As Long, n As Object
    On Error Resume Next
    For Each what In Array("Delete", "Promote", "Demote", "ReorderUp", "ReorderDown")
        For i = 1 To 4
            Set s = Built(1, "1:A 2:A1 3:A2 1:B")
            Err.Clear
            CallByName s.SmartArt.AllNodes(i), CStr(what), VbMethod: Er
            T what & " " & i & " -> " & Tree(s.SmartArt)
        Next
    Next
    For i = 1 To 4
        For k = 1 To 5
            Set s = Built(1, "1:A 2:A1 3:A2 1:B")
            Set n = Nothing
            Err.Clear
            Set n = s.SmartArt.AllNodes(i).AddNode(k): Er
            n.TextFrame2.TextRange.Text = "new"
            Err.Clear
            T k & " at " & i & " -> " & Tree(s.SmartArt)
        Next
    Next
    MovedWithin = Done()
End Function

' Where a new point goes by itself.
Function Added() As String
    Dim a As Object, i As Long, k As Variant, points As Variant, n As Object
    On Error Resume Next
    For Each k In Array(97, 93)
        For Each points In Array("1:A 2:B 2:C 2:D", "1:A 2:B 3:b1 3:b2 3:b3 2:C 2:D")
            For i = 0 To UBound(Split(points, " ")) + 1
                Set a = Grown(CLng(k), CStr(points))
                Set n = Nothing
                Err.Clear
                If i = 0 Then Set n = a.Nodes.Add Else Set n = a.AllNodes(i).AddNode(1)
                Er
                n.TextFrame2.TextRange.Text = "new"
                Err.Clear
                T k & " " & i & " -> " & Tree(a)
            Next
        Next
    Next
    Added = Done()
End Function

' Another layout, other colors, another style.
Function Looks() As String
    Dim s As Shape, a As Object, n As Object, k As Variant, all As Object
    On Error Resume Next
    Set s = Built(5, "1:A 2:A1 2:A2 1:B 2:B1 3:B1x 1:C")
    Set a = s.SmartArt
    Set all = a.AllNodes
    For Each k In Array(39, 97, 93, 121, 1, 73, 119, 5)
        Set n = a.AllNodes(1)
        a.Layout = Application.SmartArtLayouts(CLng(k)): Er
        T k & " " & a.Layout.Id & " " & Tree(a)
        P n.Level: Er
        P all.Count: Er
    Next
    Set n = a.AllNodes(1)
    a.Layout = Application.SmartArtLayouts(5): Er
    P n.Level: Er
    a.Layout = 39: Er
    a.Layout = "urn:microsoft.com/office/officeart/2005/8/layout/process1": Er
    a.Layout = Nothing: Er
    Set a.Layout = Application.SmartArtLayouts(39): Er
    a.Layout = Application.SmartArtColors(3): Er
    P a.Layout.Id: Er
    a.Color = Application.SmartArtColors(3): Er
    P a.Color.Id: Er
    Set a.Color = Application.SmartArtColors(5): Er
    a.Color = 7: Er
    a.Color = Nothing: Er
    a.Color = Application.SmartArtLayouts(1): Er
    P a.Color.Id: Er
    a.QuickStyle = Application.SmartArtQuickStyles(4): Er
    P a.QuickStyle.Id: Er
    Set a.QuickStyle = Application.SmartArtQuickStyles(6): Er
    a.QuickStyle = "x": Er
    a.QuickStyle = Nothing: Er
    a.QuickStyle = Application.SmartArtColors(2): Er
    P a.QuickStyle.Id: Er
    P a.Color Is Application.SmartArtColors(3): Er
    P a.Color.Name = Application.SmartArtColors(3).Name: Er
    a.Reset: Er
    P a.Color.Id: Er
    P a.QuickStyle.Id: Er
    P a.Layout.Id: Er
    T Tree(a)
    Looks = Done()
End Function

' What colors, styles and the same once more leave of looks made by hand.
Function Kept() As String
    Dim s As Shape, a As Object, n As Object, w As Single, g As Object
    On Error Resume Next
    Set s = Built(1, "1:A 1:B 1:C 1:D")
    Set a = s.SmartArt
    Set n = a.AllNodes(1)
    Set g = n.Shapes(1)
    s.Fill.ForeColor.RGB = 99
    g.Fill.ForeColor.RGB = 77
    g.Line.Weight = 7
    n.TextFrame2.TextRange.Font.Bold = msoTrue
    n.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = 88
    n.Smaller
    n.Smaller
    w = g.Width
    a.Layout = Application.SmartArtLayouts(1): Er
    P Abs(g.Width - w) < 0.5: Er
    Ps g.Fill.ForeColor.RGB, g.Line.Weight, n.TextFrame2.TextRange.Font.Bold, n.TextFrame2.TextRange.Font.Fill.ForeColor.RGB: Er
    a.Color = a.Color: Er
    P Abs(g.Width - w) < 0.5: Er
    P g.Fill.ForeColor.RGB = 77: Er
    P g.Line.Weight = 7: Er
    P n.TextFrame2.TextRange.Font.Bold: Er
    P n.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = 88: Er
    P s.Fill.ForeColor.RGB: Er
    g.Fill.ForeColor.RGB = 77
    a.QuickStyle = Application.SmartArtQuickStyles(5): Er
    P Abs(g.Width - w) < 0.5: Er
    P g.Fill.ForeColor.RGB = 77: Er
    P s.Fill.ForeColor.RGB: Er
    g.Fill.ForeColor.RGB = 77
    a.Reset: Er
    P Abs(g.Width - w) < 0.5: Er
    P g.Fill.ForeColor.RGB = 77: Er
    P n.TextFrame2.TextRange.Font.Bold: Er
    P s.Fill.ForeColor.RGB: Er
    Kept = Done()
End Function

' From right to left, and the ways an organization chart hangs its points.
Function Turned() As String
    Dim s As Shape, a As Object, k As Variant, v As Variant
    On Error Resume Next
    For Each k In Array(1, 97, 79, 121)
        Set a = Built(CLng(k), "1:A 1:B 1:C").SmartArt: Er
        P a.Reverse: Er
        For Each v In Array(-1, 0, 1, 5, -3, "x")
            a.Reverse = v: Er
            P a.Reverse: Er
        Next
        a.Reset: Er
        P a.Reverse: Er
    Next
    Set a = Grown(93, "1:A 2:B 2:C 2:D")
    For Each v In Array(1, 2, 3, 4, -2, 0, 5, "2", True)
        a.AllNodes(1).OrgChartLayout = v: Er
        P a.AllNodes(1).OrgChartLayout: Er
    Next
    a.AllNodes(3).OrgChartLayout = 3: Er
    P a.AllNodes(3).OrgChartLayout: Er
    P a.AllNodes(2).OrgChartLayout: Er
    a.Reset: Er
    P a.AllNodes(1).OrgChartLayout: Er
    P a.AllNodes(3).OrgChartLayout: Er
    For Each k In Array(94, 95, 99, 97, 1)
        Set a = Built(CLng(k), "1:A").SmartArt: Er
        P a.AllNodes(1).OrgChartLayout: Er
        a.AllNodes(1).OrgChartLayout = 2: Er
        P a.AllNodes(1).OrgChartLayout: Er
    Next
    Turned = Done()
End Function

' Points the layout does not show.
Function Hidden() As String
    Dim a As Object, i As Long, n As Object, k As Variant, h As String
    On Error Resume Next
    For Each k In Array(73, 119, 104, 58, 106, 107, 33, 76, 103, 91)
        Set a = Built(1, "1:A 2:A1 2:A2 2:A3 2:A4 2:A5 1:B 2:B1 1:C 1:D 1:E 1:F 1:G 1:H").SmartArt
        a.Layout = Application.SmartArtLayouts(CLng(k)): Er
        h = ""
        For Each n In a.AllNodes
            h = h & " " & n.TextFrame2.TextRange.Text & n.Hidden
        Next
        T k & h
    Next
    Set a = Built(1, "1:A 2:A1 1:B 1:C 1:D 1:E 2:E1 1:F").SmartArt
    a.Layout = Application.SmartArtLayouts(73): Er
    Set n = a.AllNodes(6)
    Q n, "Level", "Type", "Hidden", "OrgChartLayout", "Shapes"
    P n.TextFrame2.TextRange.Text: Er
    P n.Nodes.Count: Er
    n.Larger: Er
    n.TextFrame2.TextRange.Text = "changed": Er
    n.AddNode 2: Er
    T Tree(a)
    n.AddNode 5: Er
    T Tree(a)
    a.AllNodes(7).Demote: Er
    T Tree(a)
    a.AllNodes(7).ReorderUp: Er
    T Tree(a)
    a.AllNodes(7).Promote: Er
    T Tree(a)
    a.AllNodes(7).Delete: Er
    T Tree(a)
    Hidden = Done()
End Function

' What the old frame of a text tells and takes in a diagram.
Private Sub Frames(f As Object)
    On Error Resume Next
    P TypeName(f): Er
    P TypeName(f.Parent): Er
    Setting f, "MarginLeft", 3
    Setting f, "MarginBottom", 4
    Setting f, "Orientation", 2
    Setting f, "Orientation", 1
    Setting f, "AutoMargins", True
    Setting f, "AutoSize", True
    Setting f, "ReadingOrder", -5004
    Setting f, "HorizontalAlignment", -4108
    Setting f, "VerticalAlignment", -4107
    Setting f, "HorizontalOverflow", 1
    Setting f, "VerticalOverflow", 1
    P TypeName(f.Characters): Er
End Sub

' What the styles of a point's shape tell after a look was made by hand.
Function Dressed() As String
    Dim g As Object, i As Long
    On Error Resume Next
    For i = 1 To 16
        Set g = Fresh.Shapes.AddSmartArt(Application.SmartArtLayouts(1), 10, 10, 400, 300).SmartArt.AllNodes(1).Shapes(1)
        If i > 12 Then g.ShapeStyle = 9
        Select Case i
            Case 1: g.Fill.ForeColor.RGB = 4: g.Fill.Visible = msoFalse
            Case 2: g.Fill.Transparency = 0.5
            Case 3: g.Fill.TwoColorGradient 1, 1
            Case 4: g.Line.Weight = 4
            Case 5: g.Line.Visible = msoFalse
            Case 6: g.Shadow.Visible = msoTrue
            Case 7: g.Glow.Radius = 4
            Case 8: g.SoftEdge.Radius = 4
            Case 9: g.ThreeD.BevelTopType = 3
            Case 10: g.Rotation = 4
            Case 11: g.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = 5
            Case 12: g.ShapeStyle = 43
            Case 13: g.Line.Weight = 4
            Case 14: g.Fill.ForeColor.RGB = 4: g.ShapeStyle = 8
            Case 15: g.ShapeStyle = 0
            Case 16: g.ShapeStyle = 78
        End Select
        Er
        Ps i, g.ShapeStyle, g.BackgroundStyle, g.GraphicStyle: Er
    Next
    Dressed = Done()
End Function

' The shapes of a point: what they tell, what can be done to them.
Function Pieces() As String
    Dim s As Shape, r As Object, g As Object, x As Object, i As Long
    On Error Resume Next
    Set s = Built(5, "1:A 2:A1 1:B")
    Set r = s.SmartArt.AllNodes(1).Shapes
    Set g = r(1)
    P TypeName(r): Er
    P TypeName(g): Er
    P r.Count > 0: Er
    P TypeName(r.Parent): Er
    P TypeName(g.Parent): Er
    P r(0).Left: Er
    P r(99).Left: Er
    P r("x").Left: Er
    P TypeName(s.GroupItems): Er
    P TypeName(s.GroupItems(1)): Er
    P s.GroupItems.Count > 1: Er
    P s.GroupItems(0).Left: Er
    P s.GroupItems(99).Left: Er
    For i = 1 To 2
        If i = 1 Then Set x = g Else Set x = s.GroupItems(1)
        Q x, "Creator", "Type", "Child", "Connector", "HasChart", "HasSmartArt", "HorizontalFlip", "VerticalFlip", "Rotation", "ShapeStyle", "BackgroundStyle"
        Q x, "Name", "ID", "Visible", "Title", "AlternativeText", "LockAspectRatio", "BlackWhiteMode", "ZOrderPosition", "ConnectionSiteCount", "Decorative"
        Q x, "ParentGroup", "GroupItems", "DrawingObject", "Chart", "SmartArt", "Placement", "OnAction", "TextFrame", "TopLeftCell", "Hyperlink", "Locked"
        x.Left = 5: Er
        x.Width = 50: Er
        x.IncrementTop 5: Er
        x.Name = "x": Er
        x.Visible = msoFalse: Er
        x.AlternativeText = "said": Er
        P x.AlternativeText: Er
        x.Title = "titled": Er
        x.Rotation = 20: Er
        P x.Rotation: Er
        x.Rotation = 0: Er
        x.Flip 0: Er
        x.PickUp: Er
        x.Apply: Er
        x.ZOrder 0: Er
        x.ScaleWidth 2, msoFalse: Er
        x.Duplicate: Er
        x.ShapeStyle = 7: Er
        P x.ShapeStyle: Er
        x.Fill.ForeColor.RGB = 77: Er
        P x.Fill.ForeColor.RGB: Er
        x.Line.Weight = 3: Er
        P x.Line.Weight: Er
        x.Shadow.Visible = msoTrue: Er
        P x.Shadow.Visible: Er
        x.Glow.Radius = 6: Er
        P x.Glow.Radius: Er
        x.AutoShapeType = 5: Er
        x.Adjustments(1) = 0.3: Er
        P x.Adjustments(1): Er
        x.Adjustments(9) = 0.3: Er
    Next
    Frames g.TextFrame
    Frames s.GroupItems(1).TextFrame
    Frames s.TextFrame
    s.SmartArt.AllNodes(3).Shapes(1).Delete: Tried s, "delete"
    T Tree(s.SmartArt)
    Pieces = Done()
End Function

Private Sub Setting(n As Object, what As String, ByVal v As Variant)
    Dim e As Long
    On Error Resume Next
    CallByName n, what, VbLet, v
    e = Err.Number
    Err.Clear
    T what & " := " & v & " -> " & e & " | " & Show(CallByName(n, what, VbGet))
    Err.Clear
End Sub

' The text of a point.
Function Words() As String
    Dim s As Shape, f As Object, r As Object, v As Variant
    On Error Resume Next
    Set s = Built(1, "1:A 1:B")
    Set f = s.SmartArt.AllNodes(1).TextFrame2
    For Each v In Array(0, -1)
        Setting f, "WordWrap", v
        Setting f, "NoTextRotation", v
    Next
    For Each v In Array(0, 1, 2)
        Setting f, "AutoSize", v
    Next
    Setting f, "HorizontalAnchor", 2
    Setting f, "VerticalAnchor", 1
    Setting f, "VerticalAnchor", 4
    Setting f, "Orientation", 2
    Setting f, "Orientation", 1
    Setting f, "MarginLeft", 5
    Setting f, "MarginTop", 3
    f.Column.Number = 2: Er
    P f.Column.Number: Er
    f.Column.Spacing = 5: Er
    P f.Column.Spacing: Er
    Set r = f.TextRange
    r.Text = "one" & vbCr & "two" & vbLf & "three": Er
    P r.Text: Er
    P r.Length: Er
    P r.Paragraphs.Count: Er
    P r.Paragraphs(2).Text: Er
    r.Paragraphs(2).ParagraphFormat.Bullet.Visible = msoTrue: Er
    P r.Paragraphs(2).ParagraphFormat.Bullet.Visible: Er
    P r.Paragraphs(1).ParagraphFormat.Bullet.Visible: Er
    r.Characters(1, 2).Font.Bold = msoTrue: Er
    P r.Font.Bold: Er
    P r.Runs.Count: Er
    P r.Characters(1, 2).Font.Bold: Er
    r.Font.Size = 9: Er
    P r.Font.Size: Er
    r.InsertAfter "!": Er
    P r.Text: Er
    r.InsertBefore "?": Er
    P r.Text: Er
    P r.Find("two").Start: Er
    r.Replace "two", "2": Er
    P r.Text: Er
    P s.SmartArt.AllNodes(1).Shapes(1).TextFrame2.TextRange.Text: Er
    P s.SmartArt.AllNodes.Count: Er
    r.Text = "": Er
    P f.HasText: Er
    P f.TextRange.Text: Er
    P f.TextRange.Paragraphs.Count: Er
    f.TextRange.Text = "again": Er
    f.DeleteText: Er
    P f.HasText: Er
    f.TextRange.Text = "last": Er
    P f.HasText: Er
    T Tree(s.SmartArt)
    ' A point nobody wrote into.
    Set f = Fresh.Shapes.AddSmartArt(Application.SmartArtLayouts(1), 10, 10, 400, 300).SmartArt.AllNodes(1).TextFrame2
    P f.HasText: Er
    P f.TextRange.Text: Er
    P f.TextRange.Length: Er
    P f.TextRange.Paragraphs.Count: Er
    Words = Done()
End Function

' On a protected sheet.
Function Shut() As String
    Dim s As Shape, n As Object, w As Worksheet, g As Object
    On Error Resume Next
    Set s = Grown(97, "1:A 2:B").Parent
    Set w = s.Parent
    Set n = s.SmartArt.AllNodes(1)
    Set g = n.Shapes(1)
    w.Protect: Er
    s.SmartArt.Layout = Application.SmartArtLayouts(1): Tried s, "Layout"
    s.SmartArt.Color = Application.SmartArtColors(1): Tried s, "Color"
    s.SmartArt.QuickStyle = Application.SmartArtQuickStyles(1): Tried s, "QuickStyle"
    s.SmartArt.Reverse = msoTrue: Tried s, "Reverse"
    s.SmartArt.Reset: Tried s, "Reset"
    n.AddNode: Tried s, "AddNode"
    n.Larger: Tried s, "Larger"
    n.Promote: Tried s, "Promote"
    n.Demote: Tried s, "Demote"
    n.ReorderDown: Tried s, "ReorderDown"
    s.SmartArt.AllNodes.Add: Tried s, "Add"
    g.Fill.ForeColor.RGB = 77: Tried s, "Fill"
    P g.Fill.ForeColor.RGB: Er
    g.Line.Weight = 7: Tried s, "Line"
    P g.Line.Weight: Er
    g.ShapeStyle = 7: Tried s, "ShapeStyle"
    g.AlternativeText = "x": Tried s, "AlternativeText"
    g.Rotation = 7: Tried s, "Rotation"
    g.Delete: Tried s, "Delete of a shape"
    n.TextFrame2.TextRange.Text = "x": Tried s, "Text"
    n.TextFrame2.TextRange.Font.Bold = msoTrue: Tried s, "Bold"
    n.TextFrame2.MarginLeft = 3: Tried s, "MarginLeft"
    s.Fill.ForeColor.RGB = 77: Tried s, "Fill of the diagram"
    P s.Fill.ForeColor.RGB: Er
    s.Duplicate: Tried s, "Duplicate"
    s.Delete: Tried s, "Delete"
    w.Shapes.AddSmartArt Application.SmartArtLayouts(1): Er
    P w.Shapes.Count: Er
    w.Unprotect
    Shut = Done()
End Function

' Held objects after their point, their layout or their diagram is gone.
Function Gone() As String
    Dim s As Shape, a As Object, n As Object, g As Object, c As Object, f As Object, all As Object, m As Object
    On Error Resume Next
    Set s = Built(1, "1:A 1:B 1:C")
    Set a = s.SmartArt
    Set n = a.AllNodes(2)
    Set m = a.AllNodes(3)
    Set g = n.Shapes(1)
    Set f = n.TextFrame2
    n.Delete: Er
    P n.Level: Er
    P f.HasText: Er
    P g.Rotation: Er
    P m.TextFrame2.TextRange.Text: Er
    a.AllNodes(1).AddNode(3).TextFrame2.TextRange.Text = "D": Er
    P m.TextFrame2.TextRange.Text: Er
    a.Layout = Application.SmartArtLayouts(5): Er
    P m.Level: Er
    Set n = a.AllNodes(1)
    Set g = n.Shapes(1)
    Set c = a.Color
    Set f = n.TextFrame2
    Set all = a.AllNodes
    s.Delete: Er
    P a.Layout.Id: Er
    P a.Nodes.Count: Er
    P a.Reverse: Er
    a.Reset: Er
    P TypeName(a.Parent): Er
    P n.Level: Er
    P n.Shapes.Count: Er
    P g.Left: Er
    P c.Id: Er
    P f.HasText: Er
    P all.Count: Er
    Gone = Done()
End Function

' Copies, cuts or pastes, and again while another program has the clipboard.
Private Sub Clip(o As Object, how As String)
    Dim i As Long, e As Long
    On Error Resume Next
    For i = 1 To 20
        Select Case how
            Case "Copy": o.Copy
            Case "Cut": o.Cut
            Case "Paste": o.Paste
        End Select
        e = Err.Number
        Err.Clear
        If e <> -2147221040 Then Exit For
        DoEvents
    Next
    T how & " " & e
End Sub

' Copied to another sheet.
Function Copied() As String
    Dim s As Shape, v As Worksheet
    On Error Resume Next
    Set s = Built(5, "1:A 1:B")
    Clip s, "Copy"
    Set v = s.Parent.Parent.Worksheets.Add: Er
    Clip v, "Paste"
    P v.Shapes.Count: Er
    P v.Shapes(1).Name: Er
    P v.Shapes(1).Type: Er
    T Tree(v.Shapes(1).SmartArt)
    v.Shapes(1).SmartArt.AllNodes(1).TextFrame2.TextRange.Text = "second": Er
    s.SmartArt.AllNodes(2).TextFrame2.TextRange.Text = "first": Er
    T Tree(v.Shapes(1).SmartArt)
    T Tree(s.SmartArt)
    v.Copy v: Er
    P ActiveSheet.Shapes.Count: Er
    T Tree(ActiveSheet.Shapes(1).SmartArt)
    ActiveSheet.Shapes(1).SmartArt.AllNodes(1).TextFrame2.TextRange.Text = "third": Er
    T Tree(ActiveSheet.Shapes(1).SmartArt)
    T Tree(v.Shapes(1).SmartArt)
    Copied = Done()
End Function

' Cut and pasted on the same sheet.
Function Cut() As String
    Dim w As Worksheet, s As Shape
    On Error Resume Next
    Set s = Built(1, "1:A 1:B")
    Set w = s.Parent
    Clip s, "Cut"
    P w.Shapes.Count: Er
    ' Excel has what was cut only after it has seen to its messages.
    DoEvents
    w.Range("C5").Select: Er
    Clip w, "Paste"
    P w.Shapes.Count: Er
    P w.Shapes(1).Name: Er
    P w.Shapes(1).Left = w.Range("C5").Left: Er
    P w.Shapes(1).Width: Er
    T Tree(w.Shapes(1).SmartArt)
    P TypeName(Selection): Er
    Cut = Done()
End Function
