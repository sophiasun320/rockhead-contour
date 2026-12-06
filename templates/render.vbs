Option Explicit
Dim args, app, doc, msg
SetLocale 1033
Set args = WScript.Arguments
On Error Resume Next
Set app = CreateObject("Surfer.Application")
If Err.Number = 0 Then Set doc = app.Documents.Open(args(0))
If Err.Number = 0 Then ExportMaps
msg = Err.Description
If IsObject(doc) Then doc.Close 2
If IsObject(app) Then app.Quit
If Len(msg) > 0 Then
    WScript.StdErr.WriteLine msg
    WScript.Quit 1
End If

Sub ExportMaps()
    On Error Goto 0
    Dim frame, contour, ids, levels, axis, lev, low, high, stylePath, post
    Set frame = doc.Shapes.Item(1)
    Set contour = frame.Overlays.Item(1)
    Set ids = frame.Overlays.Item(2)
    Set levels = frame.Overlays.Item(3)
    low = CDbl(args(9))
    high = CDbl(args(10))
    Dim drawContour, interval, firstLabel
    interval = CInt(args(12))
    drawContour = (low < high)
    ' A horizontal plane has no isolines. Export the empty contour pass natively.
    If drawContour Then
        stylePath = args(1) & ".lvl"
        Set lev = contour.Levels
        lev.SaveFile stylePath
        contour.GridFile = args(1)
        lev.LoadFile stylePath
        If interval <> 1 Or low < -40 Or high > 20 Then
            low = interval * Int(low / interval)
            high = -interval * Int(-high / interval)
            If (high - low) / interval > 2000 Then Err.Raise 5, , "Too many contour levels."
            lev.AutoGenerate low, high, interval
            firstLabel = 1 + ((((2-low) / interval) Mod 3 + 3) Mod 3)
            If firstLabel > lev.Count Then firstLabel = 1
            lev.SetLabelFrequency firstLabel, 1, 2
        End If
    End If
    For Each post In Array(ids, levels)
        post.SetInputData args(2), 2, 3, post.LabCol, post.SymCol, post.AngleCol
    Next
    ' Draw one native cross per hole. The second post layer supplies only elevation text.
    ids.Symbol.Index = 0
    ids.Symbol.Size = 0.05
    levels.Symbol.Set = "Arial"
    levels.Symbol.Index = 0
    frame.SetLimits CDbl(args(5)), CDbl(args(6)), CDbl(args(7)), CDbl(args(8))
    frame.xMapPerPU = CDbl(args(11))
    frame.yMapPerPU = CDbl(args(11))
    For Each axis In frame.Axes
        axis.Visible = False
    Next
    contour.Visible = drawContour
    ids.Visible = False
    levels.Visible = False
    ExportSelection frame, args(3)
    contour.Visible = False
    ids.Visible = True
    levels.Visible = True
    ExportSelection frame, args(4)
End Sub

Sub ExportSelection(frame, path)
    Dim options
    frame.Selected = True
    options = "Defaults=1,FileCompatibility=13,FormatASCII=1,AllStylesSame=1,AllTextToAreas=0,FillSolidAreas=1,ScalingSource=1,SaveScalingInfo=0"
    If Not doc.Export(path, True, options) Then Err.Raise 5, , "Surfer DXF export failed."
End Sub
