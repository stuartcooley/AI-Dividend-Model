Attribute VB_Name = "SnapshotMacro"
' AI Dividend Model - Save Snapshot (v4, for AI_Dividend_Model_v2)
' Fills Scenario_Snapshot_Template.docx (same folder as this workbook) with the
' current scenario: today's metrics, projections, the three Dashboard charts and
' the assumptions dialed in. Saves "<Scenario> - Snapshot <date>.docx" next to the
' workbook and logs the run on the "Snapshots Log" sheet.
Option Explicit

' Run once to put a "Save Snapshot" button on the Dashboard.
Public Sub AddSnapshotButton()
    Dim ws As Worksheet, b As Object
    Set ws = ThisWorkbook.Worksheets("Dashboard")
    On Error Resume Next
    ws.Buttons("btnSnapshot").Delete
    On Error GoTo 0
    With ws.Range("btn_anchor")
        Set b = ws.Buttons.Add(.Left, .Top, 170, 30)
    End With
    b.Name = "btnSnapshot"
    b.Caption = "Save Snapshot"
    b.OnAction = "SaveSnapshot"
End Sub

Public Sub SaveSnapshot()
    Dim scen As String, sep As String, folder As String, tpl As String, fname As String
    Dim imgs(1 To 3) As String, letters As Variant
    Dim i As Integer, r As Long
    Dim wd As Object, doc As Object, rng As Object, shp As Object, t As Object
    Dim tags As Range, a As Range, dash As Worksheet
    Dim stepName As String

    On Error GoTo Failed
    stepName = "reading the Dashboard"
    Set dash = ThisWorkbook.Worksheets("Dashboard")
    scen = InputBox("Name this scenario snapshot:", "Save Snapshot", CStr(dash.Range("in_name").Value))
    If Len(Trim$(scen)) = 0 Then Exit Sub
    dash.Range("in_name").Value = scen
    Application.CalculateFull

    sep = Application.PathSeparator
    stepName = "finding the workbook folder"
    folder = LocalFolder(ThisWorkbook.Path)
    If folder = "" Then
        MsgBox "Please save the workbook first.", vbExclamation: Exit Sub
    End If
    tpl = folder & sep & "Scenario_Snapshot_Template.docx"
    If Len(Dir(tpl)) = 0 Then
        MsgBox "Template not found:" & vbCrLf & tpl & vbCrLf & "Put Scenario_Snapshot_Template.docx in the same folder as this workbook.", vbExclamation
        Exit Sub
    End If

    ' 1. Export the three Dashboard charts as pictures
    stepName = "exporting the charts"
    For i = 1 To 3
        imgs(i) = folder & sep & "~snapshot_chart" & i & ".png"
        dash.ChartObjects(i).Chart.Export Filename:=imgs(i), FilterName:="PNG"
    Next i

    ' 2. Open Word and start a document from the template
    stepName = "starting Word"
    On Error Resume Next
    Set wd = GetObject(, "Word.Application")
    If wd Is Nothing Then Set wd = CreateObject("Word.Application")
    On Error GoTo Failed
    If wd Is Nothing Then
        MsgBox "Word could not be started.", vbExclamation: Exit Sub
    End If
    ' Copy the template to the new report file, then open that copy (no Word template machinery needed)
    stepName = "copying the template"
    fname = folder & sep & SafeName(scen) & " - Snapshot " & Format(Now, "yyyy-mm-dd hhmm") & ".docx"
    FileCopy tpl, fname
    stepName = "opening the report in Word"
    Set doc = wd.Documents.Open(Filename:=fname, ReadOnly:=False, AddToRecentFiles:=False)
    If doc Is Nothing Then Err.Raise 5460, , "Word could not open " & fname

    stepName = "filling in the numbers"
    ' 3. Replace every {{TAG}} with its value from the Snapshot sheet
    Set tags = ThisWorkbook.Names("snap_tags").RefersToRange
    For r = 1 To tags.Rows.Count
        FillTag doc, "{{" & CStr(tags.Cells(r, 1).Value) & "}}", CStr(tags.Cells(r, 2).Value)
    Next r

    stepName = "inserting the charts"
    ' 4. Charts
    letters = Array("A", "B", "C")
    For i = 1 To 3
        Set rng = FindTag(doc, "{{CHART_" & letters(i - 1) & "}}")
        If Not rng Is Nothing Then
            rng.Text = ""
            Set shp = doc.InlineShapes.AddPicture(Filename:=imgs(i), LinkToFile:=False, SaveWithDocument:=True, Range:=rng)
            shp.LockAspectRatio = True
            shp.Width = 468   ' 6.5 inches
        End If
        On Error Resume Next
        Kill imgs(i)
        On Error GoTo 0
    Next i

    stepName = "building the assumptions table"
    ' 5. Assumptions table
    Set a = ThisWorkbook.Names("snap_assump").RefersToRange
    Set rng = FindTag(doc, "{{ASSUMPTIONS}}")
    If Not rng Is Nothing Then
        rng.Text = ""
        Set t = doc.Tables.Add(rng, a.Rows.Count + 1, 3)
        t.Borders.Enable = True
        t.Cell(1, 1).Range.Text = "Assumption"
        t.Cell(1, 2).Range.Text = "Value"
        t.Cell(1, 3).Range.Text = "Set by"
        For r = 1 To a.Rows.Count
            t.Cell(r + 1, 1).Range.Text = CStr(a.Cells(r, 1).Value)
            t.Cell(r + 1, 2).Range.Text = CStr(a.Cells(r, 2).Value)
            t.Cell(r + 1, 3).Range.Text = CStr(a.Cells(r, 3).Value)
        Next r
        t.Range.Font.Size = 10
        t.Rows(1).Range.Font.Bold = True
        t.Rows(1).HeadingFormat = True
    End If

    ' 6. Save and log
    stepName = "saving the Word file"
    doc.Save
    wd.Visible = True
    doc.Activate
    LogSnapshot scen, fname
    MsgBox "Snapshot saved:" & vbCrLf & fname, vbInformation
    Exit Sub

Failed:
    MsgBox "Save Snapshot stopped while " & stepName & "." & vbCrLf & vbCrLf & _
           "Error " & Err.Number & ": " & Err.Description & vbCrLf & vbCrLf & _
           "Folder: " & folder & vbCrLf & _
           "Tip: if the folder is in OneDrive or was downloaded, try a plain local folder such as C:\AIModel, " & _
           "and unblock both the workbook and the .dotx (right-click > Properties > Unblock).", vbExclamation, "Save Snapshot"
    If Not wd Is Nothing Then wd.Visible = True
End Sub

' OneDrive/SharePoint workbooks report a web address as their path; map it to the local synced folder.
Private Function LocalFolder(p As String) As String
    Dim roots As Variant, root As Variant, tail As String, k As Long, parts() As String, cand As String
    LocalFolder = p
    If LCase$(Left$(p, 4)) <> "http" Then Exit Function
    roots = Array(Environ("OneDrive"), Environ("OneDriveConsumer"), Environ("OneDriveCommercial"))
    parts = Split(Replace(p, "\", "/"), "/")
    ' try dropping leading URL segments until the remainder exists under a OneDrive root
    For Each root In roots
        If Len(root) > 0 Then
            For k = 3 To UBound(parts)
                tail = Join(SliceFrom(parts, k), Application.PathSeparator)
                cand = root & Application.PathSeparator & tail
                If Len(Dir(cand, vbDirectory)) > 0 Then LocalFolder = cand: Exit Function
            Next k
            If Len(Dir(root & Application.PathSeparator & parts(UBound(parts)), vbDirectory)) > 0 Then
                LocalFolder = root & Application.PathSeparator & parts(UBound(parts)): Exit Function
            End If
        End If
    Next root
    ' last resort: save to Documents
    LocalFolder = Environ("USERPROFILE") & Application.PathSeparator & "Documents"
End Function

Private Function SliceFrom(a() As String, k As Long) As String()
    Dim r() As String, i As Long
    ReDim r(0 To UBound(a) - k)
    For i = k To UBound(a): r(i - k) = a(i): Next i
    SliceFrom = r
End Function

Private Function FindTag(doc As Object, tag As String) As Object
    Dim rng As Object
    Set rng = doc.Content
    With rng.Find
        .ClearFormatting
        .Text = tag
        .MatchCase = True
        .MatchWildcards = False
        .Forward = True
        .Wrap = 0   ' wdFindStop
        If .Execute Then
            Set FindTag = rng
        Else
            Set FindTag = Nothing
        End If
    End With
End Function

Private Sub FillTag(doc As Object, tag As String, value As String)
    Dim rng As Object, n As Integer
    Do
        Set rng = FindTag(doc, tag)
        If rng Is Nothing Then Exit Do
        rng.Text = value
        n = n + 1
        If n > 50 Then Exit Do
    Loop
End Sub

Private Function SafeName(s As String) As String
    Dim bad As Variant, c As Variant
    bad = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    SafeName = s
    For Each c In bad
        SafeName = Replace(SafeName, c, "-")
    Next c
End Function

Private Sub LogSnapshot(scen As String, fname As String)
    Dim lg As Worksheet, dash As Worksheet, r As Long, c As Long, cell As Range
    Set lg = ThisWorkbook.Worksheets("Snapshots Log")
    Set dash = ThisWorkbook.Worksheets("Dashboard")
    r = lg.Cells(lg.Rows.Count, 1).End(xlUp).Row + 1
    lg.Cells(r, 1).Value = Now
    lg.Cells(r, 1).NumberFormat = "yyyy-mm-dd hh:mm"
    lg.Cells(r, 2).Value = scen
    lg.Cells(r, 3).Value = dash.Range("in_preset").Value
    lg.Cells(r, 4).Value = dash.Range("res_medinc").Value
    lg.Cells(r, 5).Value = dash.Range("res_medw").Value
    lg.Cells(r, 6).Value = dash.Range("res_bpi").Value
    lg.Cells(r, 7).Value = dash.Range("res_div").Value
    lg.Cells(r, 8).Value = fname
    c = 9
    For Each cell In ThisWorkbook.Names("in_block").RefersToRange.Cells
        If Len(dash.Cells(cell.Row, 2).Formula) > 0 Then   ' skip group heading rows
            lg.Cells(r, c).Value = cell.Value
            c = c + 1
        End If
    Next cell
    lg.Range(lg.Cells(r, 4), lg.Cells(r, 7)).NumberFormat = "$#,##0"
    lg.Cells(r, 6).NumberFormat = "0"
End Sub
