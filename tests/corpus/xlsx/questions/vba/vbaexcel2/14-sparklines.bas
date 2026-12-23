' Sparklines: their groups, their looks, their axes.
'== Questions
Option Explicit

Public Function Groups() As String
    Dim ws As Worksheet, g As Object
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1:C4").Value = [{1,2,3;4,-5,6;7,8,9;3,2,1}]
    P ws.Range("E1").SparklineGroups.Count: Er: P TypeName(ws.Range("E1").SparklineGroups): Er
    Set g = ws.Range("E1:E4").SparklineGroups.Add(xlSparkLine, "A1:C4"): Note: P TypeName(g): Er: P g.Count: Er: P g.Type: Er: P g.Location.Address: Er: P g.SourceData: Er: P g.DateRange: Er
    P g.DisplayBlanksAs: Er: P g.DisplayHidden: Er: P g.LineWeight: Er: P g.PlotBy: Er: P g.SeriesColor.Color: Er: P g.SeriesColor.ThemeColor: Er: P g.SeriesColor.TintAndShade: Er
    P g.Points.Negative.Visible: Er: P g.Points.Markers.Visible: Er: P g.Points.Highpoint.Visible: Er: P g.Points.Lowpoint.Visible: Er: P g.Points.Firstpoint.Visible: Er: P g.Points.Lastpoint.Visible: Er: P g.Points.Negative.Color.Color: Er: P g.Points.Markers.Color.Color: Er
    P g.Axes.Horizontal.Axis.Visible: Er: P g.Axes.Horizontal.Axis.Color.Color: Er: P g.Axes.Horizontal.IsDateAxis: Er: P g.Axes.Horizontal.RightToLeftPlotOrder: Er: P g.Axes.Vertical.MinScaleType: Er: P g.Axes.Vertical.MaxScaleType: Er: P g.Axes.Vertical.CustomMinScaleValue: Er
    P g(1).Location.Address: Er: P g(1).SourceData: Er: P g.Item(4).SourceData: Er: P g(5): Er
    P ws.Range("E2").SparklineGroups.Count: Er: P ws.Range("E2").SparklineGroups(1).Location.Address: Er: P ws.Cells.SparklineGroups.Count: Er: P ws.Range("F1").SparklineGroups(1): Er
    g.Type = xlSparkColumn: Note: P g.Type: Er: g.Points.Negative.Visible = True: Note: P g.Points.Negative.Visible: Er: g.SeriesColor.Color = vbRed: Note: P g.SeriesColor.Color: Er: g.Points.Highpoint.Color.Color = 5: Note: P g.Points.Highpoint.Color.Color: Er
    g.LineWeight = 2.25: Note: P g.LineWeight: Er: g.DisplayBlanksAs = xlZero: Note: P g.DisplayBlanksAs: Er: g.DisplayHidden = True: P g.DisplayHidden: Er
    g.Axes.Horizontal.Axis.Visible = True: Note: P g.Axes.Horizontal.Axis.Visible: Er: g.Axes.Vertical.MinScaleType = xlSparkScaleCustom: Note: g.Axes.Vertical.CustomMinScaleValue = -10: Note: P g.Axes.Vertical.CustomMinScaleValue: Er: g.Axes.Vertical.MaxScaleType = xlSparkScaleGroup: Note: P g.Axes.Vertical.MaxScaleType: Er
    ws.Range("G1").SparklineGroups.Add Type:=xlSparkColumnStacked100, SourceData:="Data!A1:A4": Note: P ws.Range("G1").SparklineGroups(1).Type: Er: P ws.Range("G1").SparklineGroups(1).SourceData: Er
    P ws.Range("H1:H2").SparklineGroups.Add(xlSparkLine, "A1:C4"): Er: P ws.Range("H1").SparklineGroups.Add(9, "A1:C1"): Er: P ws.Range("H1").SparklineGroups.Add(xlSparkLine, "nothing"): Er
    P ws.Range("H1:J1").SparklineGroups.Add(xlSparkLine, "A1:C4").PlotBy: Er: P ws.Range("H1").SparklineGroups(1)(1).SourceData: Er
    g.ModifySourceData "A1:B4": Note: P g.SourceData: Er: P g(2).SourceData: Er: g.ModifyLocation ws.Range("L1:L4"): Note: P g.Location.Address: Er: P ws.Range("E1").SparklineGroups.Count: Er
    g(1).ModifySourceData "A2:C2": Note: P g(1).SourceData: Er: P g.SourceData: Er
    ws.Range("L2").SparklineGroups.Clear: Note: P g.Count: Er: P ws.Cells.SparklineGroups.Count: Er
    ws.Range("L1").SparklineGroups.Ungroup: Note: P ws.Cells.SparklineGroups.Count: Er: ws.Range("L1:L4").SparklineGroups.Group ws.Range("L1"): Note: P ws.Cells.SparklineGroups.Count: Er
    ws.Range("L1").SparklineGroups.ClearGroups: Note: P ws.Cells.SparklineGroups.Count: Er
    ws.Range("G1").Copy ws.Range("G9"): P ws.Range("G9").SparklineGroups(1).SourceData: Er
    ws.Range("G1").SparklineGroups(1).Delete: Note: P ws.Range("G1").SparklineGroups.Count: Er
    ws.Range("H1:J1").ClearContents: P ws.Range("H1").SparklineGroups.Count: Er: ws.Range("H1:J1").Clear: P ws.Range("H1").SparklineGroups.Count: Er
    Groups = Done()
End Function
