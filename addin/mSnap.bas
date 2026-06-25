Attribute VB_Name = "mSnap"
Option Explicit
' Snap2Cells - turns a SELECTED screenshot of a financial table into live, editable
' cells in its place. Ribbon button -> export the picture to PNG -> hand to the
' PowerShell vision brain -> lay the result into cells with finance formatting.

Private Const APPFOLDER As String = "\Snap2Cells"

Private Sub Dbg(ByVal m As String)
    On Error Resume Next
    Dim f As Integer: f = FreeFile
    Open Environ$("TEMP") & "\snap_debug.log" For Append As #f
    Print #f, Format(Now, "hh:nn:ss") & "  " & m
    Close #f
End Sub

' ===== ribbon callbacks =====
Public Sub OnExtract(ByVal control As Object)
    ExtractSelectedScreenshot
End Sub

Public Sub OnSetKey(ByVal control As Object)
    SetApiKey
End Sub

' ===== main =====
Public Sub ExtractSelectedScreenshot()
    Dbg "=== ExtractSelectedScreenshot start ==="
    Dim shp As Shape
    On Error Resume Next
    Set shp = Selection.ShapeRange(1)
    On Error GoTo 0
    Dbg "selection shape: " & IIf(shp Is Nothing, "<none>", shp.Name)
    If shp Is Nothing Then
        MsgBox "Select a pasted picture of a financial table first, then click Picture " & ChrW(8594) & " Table.", _
               vbExclamation, "Snap2Cells"
        Exit Sub
    End If

    Dim ws As Worksheet
    Set ws = shp.Parent
    Dim anchor As Range
    Set anchor = shp.TopLeftCell
    Dim r0 As Long, c0 As Long
    r0 = anchor.Row: c0 = anchor.Column

    Dim tmpImg As String, tmpOut As String, t As String
    t = Environ$("TEMP")
    tmpImg = t & "\snap_" & Format(Now, "hhnnss") & ".png"
    tmpOut = t & "\snap_" & Format(Now, "hhnnss") & ".tsv"

    Application.StatusBar = "Snap2Cells: exporting picture..."
    Dim exp As Boolean: exp = ExportShapeToPng(shp, tmpImg)
    Dbg "export ok=" & exp & "  img=" & tmpImg & "  imgExists=" & (Dir(tmpImg) <> "")
    If Not exp Then
        Application.StatusBar = False
        MsgBox "Could not export the selected picture.", vbExclamation, "Snap2Cells"
        Exit Sub
    End If

    Dim ps As String, cmd As String, rc As Long
    ps = Environ$("TEMP") & "\snap_extract.ps1"
    WriteTextFile ps, BrainSource()   ' Excel writes the engine itself - no install dependency
    Dbg "brain written: " & ps & "  exists=" & (Dir(ps) <> "")
    If Dir(ps) = "" Then
        Application.StatusBar = False
        MsgBox "Could not write the Snap2Cells engine to disk.", vbExclamation, "Snap2Cells"
        Exit Sub
    End If

    Application.StatusBar = "Snap2Cells: reading the numbers (vision)..."
    cmd = "powershell.exe -NoProfile -ExecutionPolicy Bypass -File """ & ps & """ -Img """ & tmpImg & """ -Out """ & tmpOut & """"
    Dbg "shell: " & cmd
    rc = RunHidden(cmd)
    Dbg "shell rc=" & rc & "  outExists=" & (Dir(tmpOut) <> "")

    If Dir(tmpOut) = "" Then
        Application.StatusBar = False
        MsgBox "The extractor did not return a result (exit " & rc & ").", vbExclamation, "Snap2Cells"
        Exit Sub
    End If

    Dim content As String
    content = ReadAllText(tmpOut)
    Dbg "content len=" & Len(content) & "  head=" & Left$(content, 60)
    If Left$(content, 6) = "#ERROR" Then
        Application.StatusBar = False
        MsgBox "Extraction failed:" & vbCrLf & Mid$(content, 8), vbExclamation, "Snap2Cells"
        GoTo CleanUp
    End If

    Application.ScreenUpdating = False
    LayoutResult ws, r0, c0, content, shp
    Application.ScreenUpdating = True
    Application.StatusBar = False
    Dbg "=== layout done at " & ws.Cells(r0, c0).Address & " ==="

CleanUp:
    On Error Resume Next
    Kill tmpImg
    Kill tmpOut
    On Error GoTo 0
End Sub

' ===== lay the TSV result into cells =====
Private Sub LayoutResult(ws As Worksheet, ByVal r0 As Long, ByVal c0 As Long, ByVal content As String, shp As Shape)
    Dim lines() As String
    lines = Split(content, vbLf)

    Dim units As String, title As String
    Dim cols() As String, nCol As Long: nCol = 0
    Dim rowLabels As Collection, rowVals As Collection, rowBold As Collection, rowInd As Collection
    Set rowLabels = New Collection: Set rowVals = New Collection
    Set rowBold = New Collection: Set rowInd = New Collection
    Dim lowList As Collection: Set lowList = New Collection

    Dim i As Long, p() As String
    For i = LBound(lines) To UBound(lines)
        If Len(Trim$(lines(i))) > 0 Then
            p = Split(lines(i), vbTab)
            Select Case p(0)
                Case "#UNITS": If UBound(p) >= 1 Then units = p(1)
                Case "#TITLE": If UBound(p) >= 1 Then title = p(1)
                Case "#COLS"
                    If UBound(p) >= 1 Then
                        ReDim cols(0 To UBound(p) - 1)
                        Dim k As Long
                        For k = 1 To UBound(p): cols(k - 1) = p(k): Next k
                        nCol = UBound(p)
                    End If
                Case "#ROW"
                    ' p(1)=bold p(2)=indent p(3)=label p(4..)=values
                    rowBold.Add IIf(UBound(p) >= 1, p(1), "0")
                    rowInd.Add IIf(UBound(p) >= 2, p(2), "0")
                    rowLabels.Add IIf(UBound(p) >= 3, p(3), "")
                    Dim vals As String: vals = ""
                    If UBound(p) >= 4 Then vals = Join(SliceArr(p, 4), vbTab)
                    rowVals.Add vals
                Case "#LOW"
                    If UBound(p) >= 2 Then lowList.Add p(1) & "," & p(2)
            End Select
        End If
    Next i

    Dim curRow As Long: curRow = r0
    ' title
    If Len(title) > 0 Then
        With ws.Cells(curRow, c0)
            .Value = title
            .Font.Bold = True
            .Font.Size = .Font.Size + 1
        End With
        curRow = curRow + 1
    End If
    ' units
    If Len(units) > 0 Then
        With ws.Cells(curRow, c0)
            .Value = units
            .Font.Italic = True
        End With
        curRow = curRow + 1
    End If

    ' header row
    Dim hdrRow As Long: hdrRow = curRow
    Dim j As Long
    For j = 0 To nCol - 1
        With ws.Cells(hdrRow, c0 + 1 + j)
            .Value = cols(j)
            .Font.Bold = True
            .HorizontalAlignment = xlRight
            .Borders(xlEdgeBottom).LineStyle = xlContinuous
            .Borders(xlEdgeBottom).Weight = xlThin
        End With
    Next j
    If nCol > 0 Then curRow = curRow + 1

    ' data rows
    Dim dataStart As Long: dataStart = curRow
    Dim rIdx As Long
    For rIdx = 1 To rowLabels.Count
        Dim rr As Long: rr = dataStart + rIdx - 1
        Dim isBold As Boolean: isBold = (CStr(rowBold(rIdx)) = "1")
        Dim ind As Long: ind = CLng(Val(rowInd(rIdx)))

        With ws.Cells(rr, c0)
            .Value = rowLabels(rIdx)
            On Error Resume Next
            .IndentLevel = ind
            On Error GoTo 0
            If isBold Then .Font.Bold = True
        End With

        Dim vArr() As String
        If Len(CStr(rowVals(rIdx))) > 0 Then
            vArr = Split(CStr(rowVals(rIdx)), vbTab)
            Dim ci As Long
            For ci = 0 To UBound(vArr)
                WriteValueCell ws.Cells(rr, c0 + 1 + ci), vArr(ci), isBold
            Next ci
        End If

        ' top border on totals across label + values
        If isBold And nCol > 0 Then
            With ws.Range(ws.Cells(rr, c0 + 1), ws.Cells(rr, c0 + nCol)).Borders(xlEdgeTop)
                .LineStyle = xlContinuous: .Weight = xlThin
            End With
        End If
    Next rIdx

    Dim lastRow As Long: lastRow = dataStart + rowLabels.Count - 1
    Dim lastCol As Long: lastCol = c0 + IIf(nCol > 0, nCol, 1)

    ' low-confidence highlight
    Dim lc As Variant
    For Each lc In lowList
        Dim rc2() As String: rc2 = Split(CStr(lc), ",")
        Dim lr As Long, lcc As Long
        lr = dataStart + CLng(Val(rc2(0)))
        lcc = c0 + 1 + CLng(Val(rc2(1)))
        If lr >= dataStart And lr <= lastRow Then
            ws.Cells(lr, lcc).Interior.Color = RGB(255, 242, 174)
            On Error Resume Next
            ws.Cells(lr, lcc).AddComment "Low confidence - verify against the screenshot."
            On Error GoTo 0
        End If
    Next lc

    ' autofit the block's columns
    On Error Resume Next
    ws.Range(ws.Cells(r0, c0), ws.Cells(lastRow, lastCol)).Columns.AutoFit
    On Error GoTo 0

    ' slide the original screenshot to the right of the new table (keep it for verification)
    On Error Resume Next
    shp.Top = ws.Cells(r0, c0).Top
    shp.Left = ws.Cells(r0, lastCol + 2).Left
    On Error GoTo 0

    ws.Cells(r0, c0).Select
End Sub

' write one value cell, coercing to number/percent/text + finance number format
Private Sub WriteValueCell(cell As Range, ByVal token As String, ByVal isBold As Boolean)
    token = Trim$(token)
    If isBold Then cell.Font.Bold = True
    cell.HorizontalAlignment = xlRight
    If Len(token) = 0 Then Exit Sub

    If IsNumeric(token) Then
        cell.Value = CDbl(token)
        If InStr(token, ".") > 0 Then
            cell.NumberFormat = "#,##0.00;(#,##0.00)"
        Else
            cell.NumberFormat = "#,##0;(#,##0)"
        End If
    ElseIf Right$(token, 1) = "%" And IsNumeric(Left$(token, Len(token) - 1)) Then
        cell.Value = token   ' Excel parses "11.6%" -> 0.116 with percent format
    Else
        cell.Value = token   ' marker text like "-", "N/A", "NM"
    End If
End Sub

' ===== helpers =====
Private Sub WriteTextFile(ByVal path As String, ByVal txt As String)
    Dim f As Integer: f = FreeFile
    Open path For Output As #f
    Print #f, txt;
    Close #f
End Sub

Private Function ExportShapeToPng(shp As Shape, ByVal path As String) As Boolean
    On Error GoTo Fail
    Dim ws As Worksheet: Set ws = shp.Parent
    shp.CopyPicture Appearance:=xlScreen, Format:=xlBitmap
    Dim co As ChartObject
    Set co = ws.ChartObjects.Add(0, 0, shp.Width, shp.Height)
    co.Chart.ChartArea.Border.LineStyle = xlNone
    On Error Resume Next
    co.Chart.PlotArea.Delete
    co.Chart.Legend.Delete
    On Error GoTo Fail
    co.Activate
    co.Chart.Paste
    co.Chart.Export Filename:=path, FilterName:="PNG"
    co.Delete
    ws.Range("A1").Select
    ExportShapeToPng = (Dir(path) <> "")
    Exit Function
Fail:
    On Error Resume Next
    If Not co Is Nothing Then co.Delete
    ExportShapeToPng = False
End Function

Private Function RunHidden(ByVal cmd As String) As Long
    Dim sh As Object
    Set sh = CreateObject("WScript.Shell")
    RunHidden = sh.Run(cmd, 0, True)   ' 0 = hidden window, True = wait
End Function

Private Function ReadAllText(ByVal path As String) As String
    Dim f As Integer, s As String
    f = FreeFile
    Open path For Input As #f
    s = Input$(LOF(f), f)
    Close #f
    ReadAllText = s
End Function

Private Function SliceArr(arr() As String, ByVal startIdx As Long) As String()
    Dim n As Long: n = UBound(arr) - startIdx
    Dim out() As String
    ReDim out(0 To n)
    Dim i As Long
    For i = 0 To n: out(i) = arr(startIdx + i): Next i
    SliceArr = out
End Function

Public Sub SetApiKey()
    Dim k As String
    k = InputBox("Paste your OpenAI API key (stored locally on this PC only):", "Snap2Cells - API Key")
    If Len(Trim$(k)) = 0 Then Exit Sub
    Dim folder As String: folder = Environ$("APPDATA") & APPFOLDER
    If Dir(folder, vbDirectory) = "" Then MkDir folder
    Dim f As Integer: f = FreeFile
    Open folder & "\key.txt" For Output As #f
    Print #f, Trim$(k)
    Close #f
    MsgBox "API key saved.", vbInformation, "Snap2Cells"
End Sub
