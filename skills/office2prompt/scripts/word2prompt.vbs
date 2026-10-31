' ==============================================================================
' word2prompt.vbs
' Part of the office2prompt toolkit.
' Converts Microsoft Word documents (.docx, .docm, .doc) into clean structured
' YAML representations optimized for LLM prompts and context ingestion.
'
' CLI Invocation:
'   cscript //Nologo word2prompt.vbs <input> [output]
' ==============================================================================

Option Explicit

' ------------------------------------------------------------------------------
' String Builder Helper Class
' ------------------------------------------------------------------------------
Class StringBuilder
    Private m_chunks()
    Private m_count
    Private m_capacity

    Private Sub Class_Initialize()
        m_capacity = 256
        ReDim m_chunks(255)
        m_count = 0
    End Sub

    Public Sub Append(str)
        If m_count >= m_capacity Then
            m_capacity = m_capacity * 2
            ReDim Preserve m_chunks(m_capacity - 1)
        End If
        m_chunks(m_count) = CStr(str)
        m_count = m_count + 1
    End Sub

    Public Sub AppendLine(str)
        Append str & vbLf
    End Sub

    Public Function ToString()
        If m_count = 0 Then
            ToString = ""
        Else
            Dim arr()
            ReDim arr(m_count - 1)
            Dim i
            For i = 0 To m_count - 1
                arr(i) = m_chunks(i)
            Next
            ToString = Join(arr, "")
        End If
    End Function
End Class

' ------------------------------------------------------------------------------
' Utility Functions
' ------------------------------------------------------------------------------

Function NormalizeNewlines(s)
    If IsNull(s) Or IsEmpty(s) Then
        NormalizeNewlines = ""
        Exit Function
    End If
    Dim res
    res = CStr(s)
    res = Replace(res, vbCrLf, vbLf)
    res = Replace(res, vbCr, vbLf)
    NormalizeNewlines = res
End Function

Function StripControlChars(s)
    If IsNull(s) Or IsEmpty(s) Then
        StripControlChars = ""
        Exit Function
    End If
    Dim strIn, i, ch, code, sb
    strIn = CStr(s)
    strIn = Replace(strIn, Chr(14), vbLf) ' Word column break
    strIn = Replace(strIn, Chr(30), "-")  ' Word non-breaking hyphen
    strIn = Replace(strIn, Chr(31), "")   ' Word optional hyphen
    strIn = Replace(strIn, Chr(160), " ") ' Non-breaking space
    strIn = Replace(strIn, Chr(1), "")    ' Word embedded object mark
    Set sb = New StringBuilder
    For i = 1 To Len(strIn)
        ch = Mid(strIn, i, 1)
        code = AscW(ch)
        If code >= 0 And code < 32 Then
            If code = 9 Or code = 10 Or code = 13 Then
                sb.Append ch
            End If
        Else
            sb.Append ch
        End If
    Next
    StripControlChars = sb.ToString()
End Function

Function StripWhitespace(s)
    Dim res, ch
    res = s
    Do While Len(res) > 0
        ch = Right(res, 1)
        If ch = vbLf Or ch = vbCr Or ch = " " Or ch = vbTab Or ch = Chr(160) Then
            res = Left(res, Len(res) - 1)
        Else
            Exit Do
        End If
    Loop
    Do While Len(res) > 0
        ch = Left(res, 1)
        If ch = vbLf Or ch = vbCr Or ch = " " Or ch = vbTab Or ch = Chr(160) Then
            res = Mid(res, 2)
        Else
            Exit Do
        End If
    Loop
    StripWhitespace = res
End Function

Function CleanWordText(txt)
    If IsNull(txt) Or IsEmpty(txt) Then
        CleanWordText = ""
        Exit Function
    End If
    Dim s
    s = CStr(txt)
    s = Replace(s, Chr(12), "")   ' Page break / Form feed
    s = Replace(s, Chr(7), "")    ' Word cell mark
    s = Replace(s, Chr(2), "")    ' Footnote reference mark
    s = Replace(s, Chr(3), "")    ' Endnote reference mark
    s = Replace(s, Chr(5), "")    ' Comment / Annotation mark
    s = Replace(s, Chr(11), vbLf) ' Word soft line break (Shift+Enter)
    s = Replace(s, vbCrLf, vbLf)
    s = Replace(s, vbCr, vbLf)
    s = StripControlChars(s)
    CleanWordText = StripWhitespace(s)
End Function

Function CleanCellText(txt)
    If IsNull(txt) Or IsEmpty(txt) Then
        CleanCellText = ""
        Exit Function
    End If
    Dim s
    s = CStr(txt)
    ' Strip end-of-cell marks (Chr(13) and Chr(7))
    Do While Len(s) > 0
        Dim lastCh
        lastCh = Right(s, 1)
        If lastCh = Chr(7) Or lastCh = Chr(13) Or lastCh = Chr(10) Or lastCh = " " Or lastCh = vbTab Then
            s = Left(s, Len(s) - 1)
        Else
            Exit Do
        End If
    Loop
    s = Replace(s, Chr(11), "<br>")
    s = Replace(s, vbCrLf, "<br>")
    s = Replace(s, vbCr, "<br>")
    s = Replace(s, vbLf, "<br>")
    s = Replace(s, "|", "\|")
    s = Replace(s, Chr(160), " ")
    CleanCellText = Trim(s)
End Function

Function EscapeYamlString(s)
    If IsNull(s) Or IsEmpty(s) Then
        EscapeYamlString = ""
        Exit Function
    End If
    Dim res
    res = CStr(s)
    res = Replace(res, "\", "\\")
    res = Replace(res, """", "\""")
    res = Replace(res, vbCrLf, "\n")
    res = Replace(res, vbCr, "\n")
    res = Replace(res, vbLf, "\n")
    res = Replace(res, vbTab, "\t")
    EscapeYamlString = res
End Function

Function FormatYamlScalar(key, value, indent)
    Dim s
    s = StripWhitespace(NormalizeNewlines(value))
    If s = "" Then
        FormatYamlScalar = indent & key & ": """""
        Exit Function
    End If
    If InStr(s, vbLf) > 0 Then
        Dim lines, res, i
        lines = Split(s, vbLf)
        res = indent & key & ": |-"
        For i = 0 To UBound(lines)
            If Trim(lines(i)) = "" Then
                res = res & vbLf
            Else
                res = res & vbLf & indent & "  " & lines(i)
            End If
        Next
        FormatYamlScalar = res
    Else
        FormatYamlScalar = indent & key & ": """ & EscapeYamlString(s) & """"
    End If
End Function

Function FormatCoord(v)
    Dim d, s
    On Error Resume Next
    d = Round(CDbl(v), 1)
    If Err.Number <> 0 Then
        Err.Clear
        FormatCoord = "0.0"
        Exit Function
    End If
    On Error GoTo 0
    ' Filter out Word shape alignment sentinel constants (e.g. wdShapeCenter = -999995)
    If d < -90000 Then
        d = 0.0
    End If
    s = CStr(d)
    s = Replace(s, ",", ".")
    If InStr(s, ".") = 0 Then
        s = s & ".0"
    End If
    FormatCoord = s
End Function

Function IsMatchingExtension(filePath, fso)
    Dim ext
    ext = LCase(fso.GetExtensionName(filePath))
    IsMatchingExtension = (ext = "docx" Or ext = "docm" Or ext = "doc")
End Function

Function IsTemporaryFile(fileName, fso)
    Dim bName
    bName = fso.GetFileName(fileName)
    If Left(bName, 2) = "~$" Or Left(bName, 2) = ".~" Or LCase(Right(bName, 4)) = ".tmp" Then
        IsTemporaryFile = True
    Else
        IsTemporaryFile = False
    End If
End Function

Function GetShapeTypeName(shp)
    Dim t
    On Error Resume Next
    If shp.HasChart Then
        GetShapeTypeName = "Chart"
        Exit Function
    End If
    t = shp.Type
    If Err.Number <> 0 Then
        Err.Clear
        GetShapeTypeName = "Shape"
        Exit Function
    End If
    On Error GoTo 0

    Select Case t
        Case 3 ' msoChart
            GetShapeTypeName = "Chart"
        Case 17 ' msoTextBox
            GetShapeTypeName = "TextBox"
        Case 13 ' msoPicture
            GetShapeTypeName = "Picture"
        Case 6 ' msoGroup
            GetShapeTypeName = "Group"
        Case 19 ' msoTable
            GetShapeTypeName = "Table"
        Case 20 ' msoCanvas
            GetShapeTypeName = "Canvas"
        Case 24 ' msoSmartArt
            GetShapeTypeName = "SmartArt"
        Case 9 ' msoLine
            GetShapeTypeName = "Line"
        Case 1 ' msoAutoShape
            Dim ast
            ast = 0
            On Error Resume Next
            ast = shp.AutoShapeType
            On Error GoTo 0
            Select Case ast
                Case 1
                    If InStr(LCase(shp.Name), "text") > 0 Then
                        GetShapeTypeName = "TextBox"
                    Else
                        GetShapeTypeName = "Rectangle"
                    End If
                Case 2: GetShapeTypeName = "Parallelogram"
                Case 3: GetShapeTypeName = "Trapezoid"
                Case 4, 63: GetShapeTypeName = "Diamond"
                Case 5, 62: GetShapeTypeName = "RoundedRectangle"
                Case 7: GetShapeTypeName = "IsoscelesTriangle"
                Case 8: GetShapeTypeName = "RightTriangle"
                Case 9: GetShapeTypeName = "Oval"
                Case 10, 16: GetShapeTypeName = "Hexagon"
                Case 13: GetShapeTypeName = "Can"
                Case 14: GetShapeTypeName = "Cube"
                Case 33: GetShapeTypeName = "RightArrow"
                Case 34: GetShapeTypeName = "LeftArrow"
                Case 35: GetShapeTypeName = "UpArrow"
                Case 36: GetShapeTypeName = "DownArrow"
                Case 55: GetShapeTypeName = "UpArrowCallout"
                Case 61: GetShapeTypeName = "Rectangle"
                Case 64: GetShapeTypeName = "Parallelogram"
                Case 69: GetShapeTypeName = "RoundedRectangle"
                Case 105: GetShapeTypeName = "RectangularCallout"
                Case 106: GetShapeTypeName = "RoundedRectangularCallout"
                Case 107: GetShapeTypeName = "OvalCallout"
                Case 108: GetShapeTypeName = "CloudCallout"
                Case 179: GetShapeTypeName = "Cloud"
                Case Else
                    If InStr(LCase(shp.Name), "text") > 0 Then
                        GetShapeTypeName = "TextBox"
                    Else
                        GetShapeTypeName = "AutoShape"
                    End If
            End Select
        Case Else
            If InStr(LCase(shp.Name), "text") > 0 Then
                GetShapeTypeName = "TextBox"
            Else
                GetShapeTypeName = "Shape"
            End If
    End Select
End Function

Function ExtractShapeText(shp)
    Dim txt
    txt = ""
    On Error Resume Next
    If shp.HasChart Then
        If shp.Chart.HasTitle Then
            txt = shp.Chart.ChartTitle.Text
        End If
        ExtractShapeText = StripWhitespace(CleanWordText(txt))
        Exit Function
    End If
    If shp.TextFrame.HasText Then
        txt = shp.TextFrame.TextRange.Text
    End If
    If txt = "" Then
        If shp.TextFrame2.HasText Then
            txt = shp.TextFrame2.TextRange.Text
        End If
    End If
    If txt = "" And shp.Type = 6 Then ' msoGroup
        Dim g, grpTxt, itemTxt
        grpTxt = ""
        For g = 1 To shp.GroupItems.Count
            itemTxt = ExtractShapeText(shp.GroupItems(g))
            If itemTxt <> "" Then
                If grpTxt <> "" Then grpTxt = grpTxt & vbLf
                grpTxt = grpTxt & itemTxt
            End If
        Next
        txt = grpTxt
    End If
    On Error GoTo 0
    ExtractShapeText = StripWhitespace(CleanWordText(txt))
End Function

Function IsConnectorShape(shp)
    Dim res
    res = False
    On Error Resume Next
    If shp.Connector = -1 Then
        res = True
    ElseIf shp.Type = 9 Then ' msoLine
        If shp.ConnectorFormat.BeginConnected Or shp.ConnectorFormat.EndConnected Then
            res = True
        End If
    End If
    On Error GoTo 0
    IsConnectorShape = res
End Function

Function FindClosestShapeName(connObj, ByRef shpArr(), numShps, isBegin)
    FindClosestShapeName = ""
    If numShps = 0 Then Exit Function

    Dim px, py
    If isBegin Then
        px = CDbl(connObj.Left)
        py = CDbl(connObj.Top)
    Else
        px = CDbl(connObj.Left) + CDbl(connObj.Width)
        py = CDbl(connObj.Top) + CDbl(connObj.Height)
    End If

    Dim i, s, sL, sT, sW, sH, sR, sB, dx, dy, dist, minDist, bestName
    minDist = 999999.0
    bestName = ""

    For i = 0 To numShps - 1
        Set s = shpArr(i)
        If s.Name <> connObj.Name Then
            sL = CDbl(s.Left)
            sT = CDbl(s.Top)
            sW = CDbl(s.Width)
            sH = CDbl(s.Height)
            sR = sL + sW
            sB = sT + sH

            dx = 0.0
            If px < sL Then
                dx = sL - px
            ElseIf px > sR Then
                dx = px - sR
            End If

            dy = 0.0
            If py < sT Then
                dy = sT - py
            ElseIf py > sB Then
                dy = py - sB
            End If

            dist = Sqr(dx * dx + dy * dy)
            If dist < minDist Then
                minDist = dist
                bestName = s.Name
            End If
        End If
    Next

    If minDist <= 35.0 Then
        FindClosestShapeName = bestName
    End If
End Function

Sub SortShapes(ByRef arr(), count)
    If count <= 1 Then Exit Sub
    Dim i, j, minIdx, tmp
    For i = 0 To count - 2
        minIdx = i
        For j = i + 1 To count - 1
            If arr(j).Top < arr(minIdx).Top Then
                minIdx = j
            ElseIf arr(j).Top = arr(minIdx).Top Then
                If arr(j).Left < arr(minIdx).Left Then
                    minIdx = j
                End If
            End If
        Next
        If minIdx <> i Then
            Set tmp = arr(i)
            Set arr(i) = arr(minIdx)
            Set arr(minIdx) = tmp
        End If
    Next
End Sub

Sub WriteUtf8File(filePath, content)
    Dim stream
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText content
    stream.SaveToFile filePath, 2 ' adSaveCreateOverWrite
    stream.Close
    Set stream = Nothing
End Sub

Sub CreateFolderRecursive(fso, folderPath)
    If folderPath = "" Then Exit Sub
    If Not fso.FolderExists(folderPath) Then
        Dim parent
        parent = fso.GetParentFolderName(folderPath)
        If parent <> "" And Not fso.FolderExists(parent) Then
            CreateFolderRecursive fso, parent
        End If
        If Not fso.FolderExists(folderPath) Then
            On Error Resume Next
            fso.CreateFolder folderPath
            On Error GoTo 0
        End If
    End If
End Sub

Sub EnsureParentFolderExists(fso, filePath)
    Dim parentFolder
    parentFolder = fso.GetParentFolderName(filePath)
    If parentFolder <> "" Then
        If Not fso.FolderExists(parentFolder) Then
            CreateFolderRecursive fso, parentFolder
        End If
    End If
End Sub

Function GetRelativePath(baseFolder, fullPath, fso)
    Dim baseAbs, fullAbs, baseLen
    baseAbs = fso.GetAbsolutePathName(baseFolder)
    fullAbs = fso.GetAbsolutePathName(fullPath)
    If Right(baseAbs, 1) <> "\" Then baseAbs = baseAbs & "\"
    baseLen = Len(baseAbs)
    If LCase(Left(fullAbs, baseLen)) = LCase(baseAbs) Then
        GetRelativePath = Mid(fullAbs, baseLen + 1)
    Else
        GetRelativePath = fso.GetFileName(fullPath)
    End If
End Function

Sub SafeStdOutWrite(text)
    On Error Resume Next
    WScript.StdOut.Write text
    If Err.Number <> 0 Then
        Err.Clear
        Dim i, ch
        For i = 1 To Len(text)
            ch = Mid(text, i, 1)
            WScript.StdOut.Write ch
            If Err.Number <> 0 Then
                Err.Clear
                WScript.StdOut.Write "?"
            End If
        Next
    End If
    On Error GoTo 0
End Sub

Sub SafeStdOutWriteLine(text)
    SafeStdOutWrite text & vbCrLf
End Sub

' ------------------------------------------------------------------------------
' Word Content & Table Extraction
' ------------------------------------------------------------------------------

Function FormatTableMarkdownCells(tbl, pageNum, pageStart, pageEnd)
    Dim cellCount, ci, cell
    cellCount = 0
    On Error Resume Next
    cellCount = tbl.Range.Cells.Count
    On Error GoTo 0
    If cellCount = 0 Then
        FormatTableMarkdownCells = ""
        Exit Function
    End If

    Dim maxR, maxC, r, c
    maxR = 0
    maxC = 0

    For ci = 1 To cellCount
        Set cell = tbl.Range.Cells(ci)
        r = cell.RowIndex
        c = cell.ColumnIndex
        If r > maxR Then maxR = r
        If c > maxC Then maxC = c
    Next

    If maxR = 0 Or maxC = 0 Then
        FormatTableMarkdownCells = ""
        Exit Function
    End If

    Dim pageRows()
    ReDim pageRows(maxR)
    Dim rowUsed()
    ReDim rowUsed(maxR)
    Dim i
    For i = 0 To maxR
        rowUsed(i) = False
    Next

    Dim pageRowCount
    pageRowCount = 0

    Dim cellStart
    For ci = 1 To cellCount
        Set cell = tbl.Range.Cells(ci)
        r = cell.RowIndex
        cellStart = cell.Range.Start
        If (cellStart >= pageStart And cellStart < pageEnd) Or (tbl.Range.Start >= pageStart And tbl.Range.Start < pageEnd) Then
            If Not rowUsed(r) Then
                rowUsed(r) = True
                pageRows(pageRowCount) = r
                pageRowCount = pageRowCount + 1
            End If
        End If
    Next

    If pageRowCount = 0 Then
        FormatTableMarkdownCells = ""
        Exit Function
    End If

    ' Sort row numbers ascending
    Dim minIdx, tmp, j
    For i = 0 To pageRowCount - 2
        minIdx = i
        For j = i + 1 To pageRowCount - 1
            If pageRows(j) < pageRows(minIdx) Then minIdx = j
        Next
        If minIdx <> i Then
            tmp = pageRows(i)
            pageRows(i) = pageRows(minIdx)
            pageRows(minIdx) = tmp
        End If
    Next

    Dim includeHeaderFromRow1
    includeHeaderFromRow1 = False
    If pageRows(0) > 1 Then
        includeHeaderFromRow1 = True
    End If

    Dim totalRowsToPrint
    totalRowsToPrint = pageRowCount
    If includeHeaderFromRow1 Then totalRowsToPrint = totalRowsToPrint + 1

    Dim rowMap()
    ReDim rowMap(maxR)
    For i = 0 To maxR
        rowMap(i) = -1
    Next

    Dim gridRow
    gridRow = 0
    If includeHeaderFromRow1 Then
        rowMap(1) = 0
        gridRow = 1
    End If
    For i = 0 To pageRowCount - 1
        r = pageRows(i)
        rowMap(r) = gridRow
        gridRow = gridRow + 1
    Next

    Dim grid()
    ReDim grid(totalRowsToPrint - 1, maxC - 1)
    Dim colWidths()
    ReDim colWidths(maxC - 1)
    For c = 0 To maxC - 1
        colWidths(c) = 3
    Next
    For r = 0 To totalRowsToPrint - 1
        For c = 0 To maxC - 1
            grid(r, c) = ""
        Next
    Next

    Dim targetGridRow, txt
    For ci = 1 To cellCount
        Set cell = tbl.Range.Cells(ci)
        r = cell.RowIndex
        c = cell.ColumnIndex
        If r <= maxR Then
            targetGridRow = rowMap(r)
            If targetGridRow >= 0 Then
                txt = CleanCellText(cell.Range.Text)
                grid(targetGridRow, c - 1) = txt
                If Len(txt) > colWidths(c - 1) Then
                    colWidths(c - 1) = Len(txt)
                End If
            End If
        End If
    Next

    Dim result, line, val, padLen
    result = ""

    line = "| "
    For c = 0 To maxC - 1
        val = grid(0, c)
        padLen = colWidths(c) - Len(val)
        If padLen < 0 Then padLen = 0
        line = line & val & Space(padLen) & " | "
    Next
    line = RTrim(line)
    result = result & line & vbLf

    line = "|"
    For c = 0 To maxC - 1
        line = line & "-" & String(colWidths(c), "-") & "-|"
    Next
    result = result & line & vbLf

    For r = 1 To totalRowsToPrint - 1
        line = "| "
        For c = 0 To maxC - 1
            val = grid(r, c)
            padLen = colWidths(c) - Len(val)
            If padLen < 0 Then padLen = 0
            line = line & val & Space(padLen) & " | "
        Next
        line = RTrim(line)
        result = result & line & vbLf
    Next

    If Right(result, 1) = vbLf Then
        result = Left(result, Len(result) - 1)
    End If
    FormatTableMarkdownCells = result
End Function

Function FormatTableMarkdownForPage(tbl, pageNum, pageStart, pageEnd)
    On Error Resume Next
    Dim testCellsCount
    testCellsCount = tbl.Rows(1).Cells.Count
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        FormatTableMarkdownForPage = FormatTableMarkdownCells(tbl, pageNum, pageStart, pageEnd)
        Exit Function
    End If
    On Error GoTo 0
    Dim numRows, r, c, cellTxt, numCols, maxCols
    numRows = 0
    On Error Resume Next
    numRows = tbl.Rows.Count
    On Error GoTo 0
    If numRows = 0 Then
        FormatTableMarkdownForPage = ""
        Exit Function
    End If

    ' Identify rows belonging to this page
    Dim rowIndices(), rowCount, rowStart
    ReDim rowIndices(numRows - 1)
    rowCount = 0
    For r = 1 To numRows
        rowStart = tbl.Rows(r).Range.Start
        If rowStart >= pageStart And rowStart < pageEnd Then
            rowIndices(rowCount) = r
            rowCount = rowCount + 1
        End If
    Next

    If rowCount = 0 Then
        ' Fallback if page boundaries slightly differ
        If tbl.Range.Start >= pageStart And tbl.Range.Start < pageEnd Then
            For r = 1 To numRows
                rowIndices(r - 1) = r
            Next
            rowCount = numRows
        Else
            FormatTableMarkdownForPage = ""
            Exit Function
        End If
    End If

    ' Prepend row 1 as header if table started on a preceding page
    Dim includeHeaderFromRow1
    includeHeaderFromRow1 = False
    If rowIndices(0) > 1 Then
        includeHeaderFromRow1 = True
    End If

    maxCols = 0
    For r = 1 To numRows
        numCols = tbl.Rows(r).Cells.Count
        If numCols > maxCols Then maxCols = numCols
    Next

    If maxCols = 0 Then
        FormatTableMarkdownForPage = ""
        Exit Function
    End If

    Dim totalRowsToPrint
    totalRowsToPrint = rowCount
    If includeHeaderFromRow1 Then totalRowsToPrint = totalRowsToPrint + 1

    Dim grid()
    ReDim grid(totalRowsToPrint - 1, maxCols - 1)

    Dim colWidths()
    ReDim colWidths(maxCols - 1)
    For c = 0 To maxCols - 1
        colWidths(c) = 3
    Next

    Dim outRowIdx, srcRow
    outRowIdx = 0

    If includeHeaderFromRow1 Then
        srcRow = 1
        numCols = tbl.Rows(srcRow).Cells.Count
        For c = 1 To numCols
            cellTxt = CleanCellText(tbl.Rows(srcRow).Cells(c).Range.Text)
            grid(outRowIdx, c - 1) = cellTxt
            If Len(cellTxt) > colWidths(c - 1) Then colWidths(c - 1) = Len(cellTxt)
        Next
        For c = numCols + 1 To maxCols
            grid(outRowIdx, c - 1) = ""
        Next
        outRowIdx = outRowIdx + 1
    End If

    Dim idx
    For idx = 0 To rowCount - 1
        srcRow = rowIndices(idx)
        numCols = tbl.Rows(srcRow).Cells.Count
        For c = 1 To numCols
            cellTxt = CleanCellText(tbl.Rows(srcRow).Cells(c).Range.Text)
            grid(outRowIdx, c - 1) = cellTxt
            If Len(cellTxt) > colWidths(c - 1) Then colWidths(c - 1) = Len(cellTxt)
        Next
        For c = numCols + 1 To maxCols
            grid(outRowIdx, c - 1) = ""
        Next
        outRowIdx = outRowIdx + 1
    Next

    Dim result, line, val, padLen
    result = ""

    ' Header row
    line = "| "
    For c = 0 To maxCols - 1
        val = grid(0, c)
        padLen = colWidths(c) - Len(val)
        If padLen < 0 Then padLen = 0
        line = line & val & Space(padLen) & " | "
    Next
    line = RTrim(line)
    result = result & line & vbLf

    ' Separator row
    line = "|"
    For c = 0 To maxCols - 1
        line = line & "-" & String(colWidths(c), "-") & "-|"
    Next
    result = result & line & vbLf

    ' Data rows
    For r = 1 To totalRowsToPrint - 1
        line = "| "
        For c = 0 To maxCols - 1
            val = grid(r, c)
            padLen = colWidths(c) - Len(val)
            If padLen < 0 Then padLen = 0
            line = line & val & Space(padLen) & " | "
        Next
        line = RTrim(line)
        result = result & line & vbLf
    Next

    If Right(result, 1) = vbLf Then
        result = Left(result, Len(result) - 1)
    End If
    FormatTableMarkdownForPage = result
End Function

Function ExtractPageContent(doc, pageNum, pageStart, pageEnd)
    Dim pageRange
    Set pageRange = doc.Range(pageStart, pageEnd)

    Dim contentResult, prevWasList
    contentResult = ""
    prevWasList = False

    Dim processedTableEnd
    processedTableEnd = -1

    Dim pi, para, inTable, paraText, outlineLevel, listType, listStr, listLevel
    Dim tblMd, blockText, isCurrentList, headingPrefix, sName, indentStr

    For pi = 1 To pageRange.Paragraphs.Count
        Set para = pageRange.Paragraphs(pi)

        inTable = False
        On Error Resume Next
        inTable = para.Range.Information(12) ' wdWithInTable = 12
        On Error GoTo 0

        If inTable Then
            If para.Range.Start >= processedTableEnd Then
                Dim tbl
                Set tbl = para.Range.Tables(1)
                processedTableEnd = tbl.Range.End
                tblMd = FormatTableMarkdownForPage(tbl, pageNum, pageStart, pageEnd)
                If tblMd <> "" Then
                    If contentResult = "" Then
                        contentResult = tblMd
                    Else
                        contentResult = contentResult & vbLf & vbLf & tblMd
                    End If
                    prevWasList = False
                End If
            End If
        Else
            paraText = CleanWordText(para.Range.Text)
            If paraText <> "" Then
                outlineLevel = 10
                On Error Resume Next
                outlineLevel = para.OutlineLevel
                On Error GoTo 0

                Dim isHeading
                isHeading = False
                headingPrefix = ""

                If outlineLevel >= 1 And outlineLevel <= 9 Then
                    isHeading = True
                    If outlineLevel <= 6 Then
                        headingPrefix = String(outlineLevel, "#") & " "
                    Else
                        headingPrefix = "###### "
                    End If
                Else
                    sName = ""
                    On Error Resume Next
                    sName = LCase(para.Style.NameLocal)
                    On Error GoTo 0

                    Dim zhTitle, zhSubtitle
                    zhTitle = ChrW(&H6807) & ChrW(&H9898)
                    zhSubtitle = ChrW(&H526F) & ChrW(&H6807) & ChrW(&H9898)

                    If InStr(sName, "heading 1") > 0 Or InStr(sName, zhTitle & " 1") > 0 Then
                        isHeading = True
                        headingPrefix = "# "
                    ElseIf InStr(sName, "heading 2") > 0 Or InStr(sName, zhTitle & " 2") > 0 Then
                        isHeading = True
                        headingPrefix = "## "
                    ElseIf InStr(sName, "heading 3") > 0 Or InStr(sName, zhTitle & " 3") > 0 Then
                        isHeading = True
                        headingPrefix = "### "
                    ElseIf InStr(sName, "heading 4") > 0 Or InStr(sName, zhTitle & " 4") > 0 Then
                        isHeading = True
                        headingPrefix = "#### "
                    ElseIf InStr(sName, "heading 5") > 0 Or InStr(sName, zhTitle & " 5") > 0 Then
                        isHeading = True
                        headingPrefix = "##### "
                    ElseIf InStr(sName, "heading 6") > 0 Or InStr(sName, zhTitle & " 6") > 0 Then
                        isHeading = True
                        headingPrefix = "###### "
                    ElseIf InStr(sName, "subtitle") > 0 Or InStr(sName, zhSubtitle) > 0 Then
                        isHeading = True
                        headingPrefix = "## "
                    ElseIf InStr(sName, "title") > 0 Or InStr(sName, zhTitle) > 0 Then
                        isHeading = True
                        headingPrefix = "# "
                    End If
                End If

                If isHeading Then
                    blockText = headingPrefix & paraText
                    isCurrentList = False
                Else
                    listType = 0
                    listStr = ""
                    listLevel = 1
                    On Error Resume Next
                    listType = para.Range.ListFormat.ListType
                    listStr = Trim(para.Range.ListFormat.ListString)
                    listLevel = para.Range.ListFormat.ListLevelNumber
                    On Error GoTo 0

                    indentStr = ""
                    If listLevel > 1 Then
                        indentStr = Space((listLevel - 1) * 2)
                    End If

                    If listType = 2 Then ' wdListBullet = 2
                        Dim cleanBullet
                        cleanBullet = paraText
                        If Left(cleanBullet, 2) = "- " Or Left(cleanBullet, 2) = "* " Or Left(cleanBullet, 2) = "+ " Then
                            cleanBullet = Mid(cleanBullet, 3)
                        ElseIf Left(cleanBullet, 2) = ChrW(&H2022) & " " Or Left(cleanBullet, 2) = ChrW(&H00B7) & " " Then
                            cleanBullet = Mid(cleanBullet, 3)
                        ElseIf Left(cleanBullet, 1) = ChrW(&H2022) Or Left(cleanBullet, 1) = ChrW(&H00B7) Then
                            cleanBullet = Trim(Mid(cleanBullet, 2))
                        End If
                        blockText = indentStr & "- " & cleanBullet
                        isCurrentList = True
                    ElseIf listType >= 3 Then ' numbered / outline
                        Dim cleanNum
                        cleanNum = paraText
                        If listStr <> "" Then
                            If Left(cleanNum, Len(listStr)) = listStr Then
                                cleanNum = Trim(Mid(cleanNum, Len(listStr) + 1))
                            End If
                            blockText = indentStr & listStr & " " & cleanNum
                        Else
                            blockText = indentStr & "1. " & cleanNum
                        End If
                        isCurrentList = True
                    Else
                        blockText = paraText
                        isCurrentList = False
                    End If
                End If

                If contentResult = "" Then
                    contentResult = blockText
                Else
                    If isCurrentList And prevWasList Then
                        contentResult = contentResult & vbLf & blockText
                    Else
                        contentResult = contentResult & vbLf & vbLf & blockText
                    End If
                End If
                prevWasList = isCurrentList
            End If
        End If
    Next

    ExtractPageContent = contentResult
End Function

Function GetHeaderFooterText(doc, sec, isHeader, pageNum, totalPages)
    Dim hfCol
    If isHeader Then
        Set hfCol = sec.Headers
    Else
        Set hfCol = sec.Footers
    End If

    Dim targetHf
    Set targetHf = Nothing

    On Error Resume Next
    Dim diffFirst, oddEven
    diffFirst = sec.PageSetup.DifferentFirstPageHeaderFooter
    oddEven = sec.PageSetup.OddAndEvenPagesHeaderFooter

    Dim isFirstPage
    isFirstPage = False
    If diffFirst Then
        Dim secFirstPage
        secFirstPage = doc.Range(sec.Range.Start, sec.Range.Start).Information(3) ' wdActiveEndPageNumber = 3
        If pageNum = secFirstPage Then isFirstPage = True
    End If

    If diffFirst And isFirstPage Then
        Set targetHf = hfCol(2) ' wdHeaderFooterFirstPage = 2
    ElseIf oddEven And (pageNum Mod 2 = 0) Then
        Set targetHf = hfCol(3) ' wdHeaderFooterEvenPages = 3
    Else
        Set targetHf = hfCol(1) ' wdHeaderFooterPrimary = 1
    End If
    On Error GoTo 0

    If targetHf Is Nothing Then
        GetHeaderFooterText = ""
        Exit Function
    End If

    Dim fldCount, txt
    fldCount = 0
    On Error Resume Next
    fldCount = targetHf.Range.Fields.Count
    On Error GoTo 0

    If fldCount = 0 Then
        txt = ""
        On Error Resume Next
        txt = targetHf.Range.Text
        On Error GoTo 0
        txt = CleanWordText(txt)
        GetHeaderFooterText = StripWhitespace(txt)
        Exit Function
    End If

    ' Dynamically resolve header/footer fields (PAGE, NUMPAGES)
    Dim charCount, ci, cObj, cStart, cEnd, chText, fIdx, fObj, fType, matchedField, outSb
    Set outSb = New StringBuilder
    charCount = 0
    On Error Resume Next
    charCount = targetHf.Range.Characters.Count
    On Error GoTo 0

    For ci = 1 To charCount
        Set cObj = Nothing
        On Error Resume Next
        Set cObj = targetHf.Range.Characters(ci)
        cStart = cObj.Start
        cEnd = cObj.End
        chText = cObj.Text
        On Error GoTo 0

        matchedField = 0
        If cEnd - cStart > 1 Then
            For fIdx = 1 To fldCount
                Set fObj = Nothing
                On Error Resume Next
                Set fObj = targetHf.Range.Fields(fIdx)
                fType = fObj.Type
                If cStart <= fObj.Result.Start And cEnd >= fObj.Result.End Then
                    matchedField = fType
                    Exit For
                End If
                On Error GoTo 0
            Next
        End If

        If matchedField = 33 Then ' wdFieldPage
            outSb.Append CStr(pageNum)
        ElseIf matchedField = 26 Then ' wdFieldNumPages
            outSb.Append CStr(totalPages)
        Else
            outSb.Append chText
        End If
    Next

    txt = CleanWordText(outSb.ToString())
    GetHeaderFooterText = StripWhitespace(txt)
End Function

' ------------------------------------------------------------------------------
' Core Extraction & Serialization
' ------------------------------------------------------------------------------

Function ProcessDocument(doc)
    Dim sb
    Set sb = New StringBuilder

    ' 1. Document properties
    Dim title, author
    title = ""
    author = ""
    On Error Resume Next
    title = doc.BuiltinDocumentProperties("Title").Value
    If Err.Number <> 0 Then
        Err.Clear
        title = ""
    End If
    author = doc.BuiltinDocumentProperties("Author").Value
    If Err.Number <> 0 Then
        Err.Clear
        author = ""
    End If
    On Error GoTo 0

    ' Force repaginate layout engine
    On Error Resume Next
    doc.Repaginate
    On Error GoTo 0

    Dim totalPages
    totalPages = 1
    On Error Resume Next
    totalPages = doc.ComputeStatistics(2) ' wdStatisticPages = 2
    If Err.Number <> 0 Or totalPages < 1 Then
        Err.Clear
        totalPages = doc.Range.Information(4) ' wdNumberOfPagesInDocument = 4
    End If
    On Error GoTo 0
    If totalPages < 1 Then totalPages = 1

    sb.AppendLine "document:"
    sb.AppendLine "  title: """ & EscapeYamlString(title) & """"
    sb.AppendLine "  author: """ & EscapeYamlString(author) & """"
    sb.AppendLine "  total_pages: " & totalPages
    sb.AppendLine ""
    sb.AppendLine "pages:"

    ' 2. Pre-collect floating shapes
    Dim totalShapesCount
    totalShapesCount = 0
    On Error Resume Next
    totalShapesCount = doc.Shapes.Count
    On Error GoTo 0

    Dim allShapes(), allShapePages(), allShapesCount
    allShapesCount = 0
    ReDim allShapes(63)
    ReDim allShapePages(63)

    Dim si, sObj, sPage, canvasIdx, cItem
    If totalShapesCount > 0 Then
        For si = 1 To totalShapesCount
            Set sObj = Nothing
            On Error Resume Next
            Set sObj = doc.Shapes(si)
            sPage = sObj.Anchor.Information(3) ' wdActiveEndPageNumber = 3
            If Err.Number <> 0 Then
                sPage = 1
                Err.Clear
            End If
            On Error GoTo 0
            If sPage < 1 Or sPage > totalPages Then sPage = 1

            If sObj.Type = 20 Then ' msoCanvas
                Dim canvasItemCount
                canvasItemCount = 0
                On Error Resume Next
                canvasItemCount = sObj.CanvasItems.Count
                On Error GoTo 0
                For canvasIdx = 1 To canvasItemCount
                    Set cItem = Nothing
                    On Error Resume Next
                    Set cItem = sObj.CanvasItems(canvasIdx)
                    On Error GoTo 0
                    If Not cItem Is Nothing Then
                        If allShapesCount > UBound(allShapes) Then
                            ReDim Preserve allShapes(UBound(allShapes) * 2 + 10)
                            ReDim Preserve allShapePages(UBound(allShapePages) * 2 + 10)
                        End If
                        Set allShapes(allShapesCount) = cItem
                        allShapePages(allShapesCount) = sPage
                        allShapesCount = allShapesCount + 1
                    End If
                Next
            Else
                If allShapesCount > UBound(allShapes) Then
                    ReDim Preserve allShapes(UBound(allShapes) * 2 + 10)
                    ReDim Preserve allShapePages(UBound(allShapePages) * 2 + 10)
                End If
                Set allShapes(allShapesCount) = sObj
                allShapePages(allShapesCount) = sPage
                allShapesCount = allShapesCount + 1
            End If
        Next
    End If

    ' 3. Pre-collect footnotes
    Dim totalFnCount
    totalFnCount = 0
    On Error Resume Next
    totalFnCount = doc.Footnotes.Count
    On Error GoTo 0

    Dim allFootnotes(), allFnPages()
    Dim fi, fnObj, fnPage
    If totalFnCount > 0 Then
        ReDim allFootnotes(totalFnCount - 1)
        ReDim allFnPages(totalFnCount - 1)
        For fi = 1 To totalFnCount
            Set fnObj = Nothing
            On Error Resume Next
            Set fnObj = doc.Footnotes(fi)
            fnPage = fnObj.Reference.Information(3)
            If Err.Number <> 0 Then
                fnPage = 1
                Err.Clear
            End If
            On Error GoTo 0
            If fnPage < 1 Or fnPage > totalPages Then fnPage = 1
            Set allFootnotes(fi - 1) = fnObj
            allFnPages(fi - 1) = fnPage
        Next
    End If

    ' 4. Pre-collect comments
    Dim totalCmtCount
    totalCmtCount = 0
    On Error Resume Next
    totalCmtCount = doc.Comments.Count
    On Error GoTo 0

    Dim allComments(), allCmtPages()
    Dim ci, cmtObj, cmtPage
    If totalCmtCount > 0 Then
        ReDim allComments(totalCmtCount - 1)
        ReDim allCmtPages(totalCmtCount - 1)
        For ci = 1 To totalCmtCount
            Set cmtObj = Nothing
            On Error Resume Next
            Set cmtObj = doc.Comments(ci)
            cmtPage = cmtObj.Scope.Information(3)
            If Err.Number <> 0 Then
                cmtPage = 1
                Err.Clear
            End If
            On Error GoTo 0
            If cmtPage < 1 Or cmtPage > totalPages Then cmtPage = 1
            Set allComments(ci - 1) = cmtObj
            allCmtPages(ci - 1) = cmtPage
        Next
    End If

    ' 5. Iterate through each page
    Dim p, rStart, rNext, pageStartPos, pageEndPos, pageRange
    Dim secNum, sec, headerText, footerText, pageContent
    Dim shapeList(), connList(), numShapes, numConns
    Dim fnList(), numFootnotes
    Dim cmtList(), numComments
    Dim curShp, shpType, shpText, sLines, sResult, sni
    Dim curConn, beginName, endName
    Dim curFn, fnText, fnLines, fnRes, fni
    Dim curCmt, cmtAuthor, cmtText, cmtScope, cmtLines, cmtRes, cmti, scpLines, scpRes, scpi
    Dim docEndPos

    docEndPos = doc.Range.End

    For p = 1 To totalPages
        If p > 1 Then
            sb.AppendLine ""
        End If

        sb.AppendLine "  - page: " & p

        ' Calculate page character boundaries
        Set rStart = Nothing
        On Error Resume Next
        Set rStart = doc.GoTo(1, 1, p) ' wdGoToPage = 1, wdGoToAbsolute = 1
        On Error GoTo 0

        If rStart Is Nothing Then
            pageStartPos = 0
        Else
            pageStartPos = rStart.Start
        End If

        If p < totalPages Then
            Set rNext = Nothing
            On Error Resume Next
            Set rNext = doc.GoTo(1, 1, p + 1)
            On Error GoTo 0
            If rNext Is Nothing Then
                pageEndPos = docEndPos
            Else
                pageEndPos = rNext.Start
            End If
        Else
            pageEndPos = docEndPos
        End If

        If pageEndPos < pageStartPos Then
            pageEndPos = docEndPos
        End If

        Set pageRange = doc.Range(pageStartPos, pageEndPos)

        ' Header & Footer
        secNum = 1
        On Error Resume Next
        secNum = pageRange.Information(2) ' wdActiveEndSectionNumber = 2
        If Err.Number <> 0 Then secNum = 1: Err.Clear
        On Error GoTo 0
        If secNum < 1 Or secNum > doc.Sections.Count Then secNum = 1
        Set sec = doc.Sections(secNum)

        headerText = GetHeaderFooterText(doc, sec, True, p, totalPages)
        footerText = GetHeaderFooterText(doc, sec, False, p, totalPages)

        sb.AppendLine FormatYamlScalar("header", headerText, "    ")
        sb.AppendLine FormatYamlScalar("footer", footerText, "    ")

        ' Page Content
        pageContent = ExtractPageContent(doc, p, pageStartPos, pageEndPos)
        sb.AppendLine FormatYamlScalar("content", pageContent, "    ")

        ' Shapes & Connections for this page
        numShapes = 0
        numConns = 0
        If allShapesCount > 0 Then
            ReDim shapeList(allShapesCount - 1)
            ReDim connList(allShapesCount - 1)
            For si = 0 To allShapesCount - 1
                If allShapePages(si) = p Then
                    Set sObj = allShapes(si)
                    If IsConnectorShape(sObj) Then
                        Set connList(numConns) = sObj
                        numConns = numConns + 1
                    Else
                        Set shapeList(numShapes) = sObj
                        numShapes = numShapes + 1
                    End If
                End If
            Next
            If numShapes > 0 Then
                ReDim Preserve shapeList(numShapes - 1)
                SortShapes shapeList, numShapes
            End If
            If numConns > 0 Then
                ReDim Preserve connList(numConns - 1)
            End If
        End If

        ' Output shapes
        If numShapes = 0 Then
            sb.AppendLine "    shapes: []"
        Else
            sb.AppendLine "    shapes:"
            For si = 0 To numShapes - 1
                Set curShp = shapeList(si)
                shpType = GetShapeTypeName(curShp)
                shpText = ExtractShapeText(curShp)

                sb.AppendLine "      - name: """ & EscapeYamlString(curShp.Name) & """"
                sb.AppendLine "        type: """ & EscapeYamlString(shpType) & """"
                If shpText <> "" Then
                    If InStr(shpText, vbLf) > 0 Then
                        sLines = Split(shpText, vbLf)
                        sResult = "|-"
                        For sni = 0 To UBound(sLines)
                            If Trim(sLines(sni)) = "" Then
                                sResult = sResult & vbLf
                            Else
                                sResult = sResult & vbLf & "          " & sLines(sni)
                            End If
                        Next
                        sb.AppendLine "        text: " & sResult
                    Else
                        sb.AppendLine "        text: """ & EscapeYamlString(shpText) & """"
                    End If
                End If
                sb.AppendLine "        left: " & FormatCoord(curShp.Left)
                sb.AppendLine "        top: " & FormatCoord(curShp.Top)
                sb.AppendLine "        width: " & FormatCoord(curShp.Width)
                sb.AppendLine "        height: " & FormatCoord(curShp.Height)
            Next
        End If

        ' Output connections
        If numConns = 0 Then
            sb.AppendLine "    connections: []"
        Else
            sb.AppendLine "    connections:"
            For si = 0 To numConns - 1
                Set curConn = connList(si)
                beginName = ""
                endName = ""
                On Error Resume Next
                If curConn.ConnectorFormat.BeginConnected Then
                    beginName = curConn.ConnectorFormat.BeginConnectedShape.Name
                End If
                If curConn.ConnectorFormat.EndConnected Then
                    endName = curConn.ConnectorFormat.EndConnectedShape.Name
                End If
                On Error GoTo 0

                If beginName = "" Then
                    beginName = FindClosestShapeName(curConn, shapeList, numShapes, True)
                End If
                If endName = "" Then
                    endName = FindClosestShapeName(curConn, shapeList, numShapes, False)
                End If

                sb.AppendLine "      - name: """ & EscapeYamlString(curConn.Name) & """"
                sb.AppendLine "        begin: """ & EscapeYamlString(beginName) & """"
                sb.AppendLine "        end: """ & EscapeYamlString(endName) & """"
            Next
        End If

        ' Footnotes for this page
        numFootnotes = 0
        If totalFnCount > 0 Then
            ReDim fnList(totalFnCount - 1)
            For fi = 0 To totalFnCount - 1
                If allFnPages(fi) = p Then
                    Set fnList(numFootnotes) = allFootnotes(fi)
                    numFootnotes = numFootnotes + 1
                End If
            Next
            If numFootnotes > 0 Then
                ReDim Preserve fnList(numFootnotes - 1)
            End If
        End If

        ' Output footnotes
        If numFootnotes = 0 Then
            sb.AppendLine "    footnotes: []"
        Else
            sb.AppendLine "    footnotes:"
            For fi = 0 To numFootnotes - 1
                Set curFn = fnList(fi)
                fnText = ""
                On Error Resume Next
                fnText = StripWhitespace(CleanWordText(curFn.Range.Text))
                On Error GoTo 0

                sb.AppendLine "      - id: " & curFn.Index
                If InStr(fnText, vbLf) > 0 Then
                    fnLines = Split(fnText, vbLf)
                    fnRes = "|-"
                    For fni = 0 To UBound(fnLines)
                        If Trim(fnLines(fni)) = "" Then
                            fnRes = fnRes & vbLf
                        Else
                            fnRes = fnRes & vbLf & "          " & fnLines(fni)
                        End If
                    Next
                    sb.AppendLine "        text: " & fnRes
                Else
                    sb.AppendLine "        text: """ & EscapeYamlString(fnText) & """"
                End If
            Next
        End If

        ' Comments for this page
        numComments = 0
        If totalCmtCount > 0 Then
            ReDim cmtList(totalCmtCount - 1)
            For ci = 0 To totalCmtCount - 1
                If allCmtPages(ci) = p Then
                    Set cmtList(numComments) = allComments(ci)
                    numComments = numComments + 1
                End If
            Next
            If numComments > 0 Then
                ReDim Preserve cmtList(numComments - 1)
            End If
        End If

        ' Output comments
        If numComments = 0 Then
            sb.AppendLine "    comments: []"
        Else
            sb.AppendLine "    comments:"
            For ci = 0 To numComments - 1
                Set curCmt = cmtList(ci)
                cmtAuthor = ""
                cmtText = ""
                cmtScope = ""
                On Error Resume Next
                cmtAuthor = curCmt.Author
                cmtText = StripWhitespace(CleanWordText(curCmt.Range.Text))
                cmtScope = StripWhitespace(CleanWordText(curCmt.Scope.Text))
                On Error GoTo 0

                sb.AppendLine "      - author: """ & EscapeYamlString(cmtAuthor) & """"
                If InStr(cmtText, vbLf) > 0 Then
                    cmtLines = Split(cmtText, vbLf)
                    cmtRes = "|-"
                    For cmti = 0 To UBound(cmtLines)
                        If Trim(cmtLines(cmti)) = "" Then
                            cmtRes = cmtRes & vbLf
                        Else
                            cmtRes = cmtRes & vbLf & "          " & cmtLines(cmti)
                        End If
                    Next
                    sb.AppendLine "        text: " & cmtRes
                Else
                    sb.AppendLine "        text: """ & EscapeYamlString(cmtText) & """"
                End If

                If InStr(cmtScope, vbLf) > 0 Then
                    scpLines = Split(cmtScope, vbLf)
                    scpRes = "|-"
                    For scpi = 0 To UBound(scpLines)
                        If Trim(scpLines(scpi)) = "" Then
                            scpRes = scpRes & vbLf
                        Else
                            scpRes = scpRes & vbLf & "          " & scpLines(scpi)
                        End If
                    Next
                    sb.AppendLine "        reference_text: " & scpRes
                Else
                    sb.AppendLine "        reference_text: """ & EscapeYamlString(cmtScope) & """"
                End If
            Next
        End If
    Next

    ProcessDocument = sb.ToString()
End Function

Function FindOpenDocument(app, target, fso)
    Set FindOpenDocument = Nothing
    Dim doc, targetName, targetAbs
    targetName = LCase(fso.GetFileName(target))
    targetAbs = ""
    On Error Resume Next
    targetAbs = LCase(fso.GetAbsolutePathName(target))

    Dim docs, attempt
    Set docs = Nothing
    For attempt = 1 To 5
        Err.Clear
        Set docs = app.Documents
        If Err.Number = 0 And Not docs Is Nothing Then Exit For
        WScript.Sleep 200
    Next
    If Err.Number <> 0 Or docs Is Nothing Then
        Err.Clear
        On Error GoTo 0
        Exit Function
    End If

    For Each doc In docs
        If Err.Number <> 0 Then
            Err.Clear
            Exit For
        End If
        Dim docName, docFull
        docName = LCase(doc.Name)
        docFull = LCase(doc.FullName)
        If targetAbs <> "" And docFull = targetAbs Then
            Set FindOpenDocument = doc
            On Error GoTo 0
            Exit Function
        ElseIf docName = targetName Then
            Set FindOpenDocument = doc
            On Error GoTo 0
            Exit Function
        ElseIf docFull = LCase(target) Then
            Set FindOpenDocument = doc
            On Error GoTo 0
            Exit Function
        End If
    Next
    On Error GoTo 0
End Function

Sub CollectDirectoryFiles(fso, folder, ByRef files(), ByRef count)
    Dim f, subF
    For Each f In folder.Files
        If IsMatchingExtension(f.Path, fso) And Not IsTemporaryFile(f.Name, fso) Then
            If count > UBound(files) Then
                ReDim Preserve files(UBound(files) * 2 + 10)
            End If
            files(count) = f.Path
            count = count + 1
        End If
    Next
    For Each subF In folder.SubFolders
        If Left(subF.Name, 1) <> "." Then
            CollectDirectoryFiles fso, subF, files, count
        End If
    Next
End Sub

' ------------------------------------------------------------------------------
' Main Execution Entry Point
' ------------------------------------------------------------------------------

Sub Main()
    Dim fso
    Set fso = CreateObject("Scripting.FileSystemObject")

    ' 1. Validate positional CLI parameters
    If WScript.Arguments.Count < 1 Or WScript.Arguments.Count > 2 Then
        WScript.StdErr.WriteLine "Usage: cscript //Nologo word2prompt.vbs <input> [output]"
        WScript.Quit 1
    End If

    Dim inputArg, outputArg, isOutputSpecified
    inputArg = WScript.Arguments(0)
    isOutputSpecified = (WScript.Arguments.Count = 2)
    If isOutputSpecified Then
        outputArg = WScript.Arguments(1)
    Else
        outputArg = ""
    End If

    ' 2. Initialize Word COM Application
    Dim wordApp, appWasRunning
    appWasRunning = False
    On Error Resume Next
    Set wordApp = GetObject(, "Word.Application")
    If Err.Number = 0 Then
        If IsObject(wordApp) Then
            If Not wordApp Is Nothing Then
                appWasRunning = True
            End If
        End If
    End If
    If Not appWasRunning Then
        Err.Clear
        Set wordApp = CreateObject("Word.Application")
        If Err.Number <> 0 Or Not IsObject(wordApp) Then
            WScript.StdErr.WriteLine "Error: Failed to initialize Microsoft Word COM application (" & Err.Description & ")."
            WScript.Quit 1
        End If
        appWasRunning = False
        wordApp.Visible = True
    End If
    On Error GoTo 0

    wordApp.DisplayAlerts = 0 ' wdAlertsNone = 0
    On Error Resume Next
    wordApp.AutomationSecurity = 3 ' msoAutomationSecurityForceDisable = 3
    On Error GoTo 0

    Dim exitCode
    exitCode = 0

    ' 3. Process Input
    Dim isDirectory
    isDirectory = fso.FolderExists(inputArg)

    If isDirectory Then
        ' Directory Processing Mode
        Dim files(), fileCount
        ReDim files(63)
        fileCount = 0

        Dim rootFolder
        Set rootFolder = fso.GetFolder(inputArg)
        CollectDirectoryFiles fso, rootFolder, files, fileCount

        Dim i, filePath, relPath, doc, wasOpen, yamlOutput, targetFile
        For i = 0 To fileCount - 1
            filePath = files(i)
            relPath = GetRelativePath(inputArg, filePath, fso)
            wasOpen = False
            Set doc = Nothing

            ' Search running instance first
            Set doc = FindOpenDocument(wordApp, filePath, fso)
            If Not doc Is Nothing Then
                wasOpen = True
            Else
                On Error Resume Next
                Set doc = wordApp.Documents.Open(filePath, False, True, False)
                If Err.Number <> 0 Or doc Is Nothing Then
                    WScript.StdErr.WriteLine "Error: Failed to open document: " & filePath & " (" & Err.Description & ")"
                    Err.Clear
                    exitCode = 1
                End If
                On Error GoTo 0
            End If

            If Not doc Is Nothing Then
                On Error Resume Next
                yamlOutput = ProcessDocument(doc)
                If Err.Number <> 0 Then
                    WScript.StdErr.WriteLine "Error: Failed to process document: " & filePath & " (" & Err.Description & ")"
                    Err.Clear
                    exitCode = 1
                Else
                    If isOutputSpecified Then
                        targetFile = fso.BuildPath(outputArg, relPath & ".txt")
                        EnsureParentFolderExists fso, targetFile
                        WriteUtf8File targetFile, yamlOutput
                    Else
                        SafeStdOutWriteLine relPath
                        SafeStdOutWrite yamlOutput
                    End If
                End If
                On Error GoTo 0

                If Not wasOpen Then
                    On Error Resume Next
                    doc.Close False
                    On Error GoTo 0
                End If
                Set doc = Nothing
            End If
        Next
    Else
        ' Single File Processing Mode
        Dim targetDoc, wasAlreadyOpen, absInputPath
        wasAlreadyOpen = False
        Set targetDoc = Nothing

        ' Step 1: Active Application Instance Lookup
        Set targetDoc = FindOpenDocument(wordApp, inputArg, fso)
        If Not targetDoc Is Nothing Then
            wasAlreadyOpen = True
        Else
            ' Step 2: Filesystem Path Lookup
            absInputPath = fso.GetAbsolutePathName(inputArg)
            If Not fso.FileExists(absInputPath) Then
                WScript.StdErr.WriteLine "Error: Target file not found: " & inputArg
                If Not appWasRunning Then
                    On Error Resume Next
                    If wordApp.Documents.Count = 0 Then wordApp.Quit
                    On Error GoTo 0
                End If
                Set wordApp = Nothing
                WScript.Quit 1
            End If

            If IsTemporaryFile(absInputPath, fso) Then
                WScript.StdErr.WriteLine "Error: Cannot process temporary lock file: " & inputArg
                If Not appWasRunning Then
                    On Error Resume Next
                    If wordApp.Documents.Count = 0 Then wordApp.Quit
                    On Error GoTo 0
                End If
                Set wordApp = Nothing
                WScript.Quit 1
            End If

            If Not IsMatchingExtension(absInputPath, fso) Then
                WScript.StdErr.WriteLine "Error: Unsupported file format for Word extraction: " & inputArg
                If Not appWasRunning Then
                    On Error Resume Next
                    If wordApp.Documents.Count = 0 Then wordApp.Quit
                    On Error GoTo 0
                End If
                Set wordApp = Nothing
                WScript.Quit 1
            End If

            On Error Resume Next
            Set targetDoc = wordApp.Documents.Open(absInputPath, False, True, False)
            If Err.Number <> 0 Or targetDoc Is Nothing Then
                WScript.StdErr.WriteLine "Error: Unable to open document: " & absInputPath & " (" & Err.Description & ")"
                If Not appWasRunning Then
                    On Error Resume Next
                    If wordApp.Documents.Count = 0 Then wordApp.Quit
                    On Error GoTo 0
                End If
                Set wordApp = Nothing
                WScript.Quit 1
            End If
            On Error GoTo 0
        End If

        ' Convert document
        Dim singleYaml
        On Error Resume Next
        singleYaml = ProcessDocument(targetDoc)
        If Err.Number <> 0 Then
            WScript.StdErr.WriteLine "Error: Failed to extract document content (" & Err.Description & ")"
            exitCode = 1
        Else
            If isOutputSpecified Then
                EnsureParentFolderExists fso, outputArg
                WriteUtf8File outputArg, singleYaml
            Else
                SafeStdOutWriteLine targetDoc.Name
                SafeStdOutWrite singleYaml
            End If
        End If
        On Error GoTo 0

        If Not wasAlreadyOpen Then
            On Error Resume Next
            targetDoc.Close False
            On Error GoTo 0
        End If
        Set targetDoc = Nothing
    End If

    ' 4. Clean up Word COM Application
    If Not appWasRunning Then
        On Error Resume Next
        If wordApp.Documents.Count = 0 Then
            wordApp.Quit
        End If
        On Error GoTo 0
    End If
    Set wordApp = Nothing

    WScript.Quit exitCode
End Sub

Main
