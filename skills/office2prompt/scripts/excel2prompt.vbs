' ==============================================================================
' excel2prompt.vbs
' Part of the office2prompt toolkit.
' Converts Microsoft Excel workbooks (.xlsx, .xlsm, .xls) into structured YAML
' representations optimized for LLM prompts and context ingestion.
'
' CLI Invocation:
'   cscript //Nologo excel2prompt.vbs <input> [output]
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

Function ColIndexToLetters(col)
    Dim s, m
    s = ""
    Do While col > 0
        m = (col - 1) Mod 26
        s = Chr(65 + m) & s
        col = (col - 1) \ 26
    Loop
    ColIndexToLetters = s
End Function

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
    strIn = Replace(strIn, Chr(11), vbLf)
    strIn = Replace(strIn, Chr(30), "-")
    strIn = Replace(strIn, ChrW(160), " ")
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
    If IsNull(s) Or IsEmpty(s) Then
        StripWhitespace = ""
        Exit Function
    End If
    Dim res, ch
    res = CStr(s)
    Do While Len(res) > 0
        ch = Left(res, 1)
        If ch = " " Or ch = vbTab Or ch = vbLf Or ch = vbCr Or ch = ChrW(160) Then
            res = Mid(res, 2)
        Else
            Exit Do
        End If
    Loop
    Do While Len(res) > 0
        ch = Right(res, 1)
        If ch = " " Or ch = vbTab Or ch = vbLf Or ch = vbCr Or ch = ChrW(160) Then
            res = Left(res, Len(res) - 1)
        Else
            Exit Do
        End If
    Loop
    StripWhitespace = res
End Function

Function EscapeYamlString(s)
    If IsNull(s) Or IsEmpty(s) Then
        EscapeYamlString = ""
        Exit Function
    End If
    Dim res
    res = StripControlChars(CStr(s))
    res = Replace(res, "\", "\\")
    res = Replace(res, """", "\""")
    res = Replace(res, vbCrLf, "\n")
    res = Replace(res, vbCr, "\n")
    res = Replace(res, vbLf, "\n")
    res = Replace(res, vbTab, "\t")
    EscapeYamlString = res
End Function

Function FormatCoord(v)
    Dim d, s
    On Error Resume Next
    d = Round(CDbl(v), 1)
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        FormatCoord = "0.0"
        Exit Function
    End If
    On Error GoTo 0
    s = CStr(d)
    s = Replace(s, ",", ".")
    If InStr(s, ".") = 0 Then
        s = s & ".0"
    End If
    FormatCoord = s
End Function

Function FormatBlockScalar(txt, indentStr)
    Dim s, lines, i, res
    s = StripWhitespace(StripControlChars(NormalizeNewlines(txt)))
    If s = "" Then
        FormatBlockScalar = """"""
        Exit Function
    End If
    lines = Split(s, vbLf)
    res = "|-"
    For i = 0 To UBound(lines)
        If StripWhitespace(lines(i)) = "" Then
            res = res & vbLf
        Else
            res = res & vbLf & indentStr & RTrim(lines(i))
        End If
    Next
    FormatBlockScalar = res
End Function

Function FormatDateIso(dt)
    Dim y, m, d, h, mn, s
    y = Year(dt)
    m = Right("0" & Month(dt), 2)
    d = Right("0" & Day(dt), 2)
    h = Hour(dt)
    mn = Minute(dt)
    s = Second(dt)
    If y = 1899 And Month(dt) = 12 And Day(dt) = 30 Then
        FormatDateIso = Right("0" & h, 2) & ":" & Right("0" & mn, 2) & ":" & Right("0" & s, 2)
    ElseIf h = 0 And mn = 0 And s = 0 Then
        FormatDateIso = y & "-" & m & "-" & d
    Else
        FormatDateIso = y & "-" & m & "-" & d & " " & Right("0" & h, 2) & ":" & Right("0" & mn, 2) & ":" & Right("0" & s, 2)
    End If
End Function

Function IsCellEmpty(v)
    If IsEmpty(v) Or IsNull(v) Then
        IsCellEmpty = True
    ElseIf VarType(v) = 10 Then ' vbError
        IsCellEmpty = False
    ElseIf VarType(v) = vbString Then
        If StripWhitespace(StripControlChars(v)) = "" Then
            IsCellEmpty = True
        Else
            IsCellEmpty = False
        End If
    Else
        IsCellEmpty = False
    End If
End Function

Function FormatCellValue(v, blockIndent)
    Dim vt
    vt = VarType(v)
    If vt = 10 Then ' vbError
        FormatCellValue = """#ERROR"""
        Exit Function
    End If

    If vt = vbBoolean Then
        If v Then
            FormatCellValue = "true"
        Else
            FormatCellValue = "false"
        End If
        Exit Function
    End If

    If vt = vbInteger Or vt = vbLong Or vt = 17 Or vt = 20 Then ' vbByte = 17, vbLongLong = 20
        FormatCellValue = CStr(v)
        Exit Function
    End If

    If vt = vbSingle Or vt = vbDouble Or vt = vbCurrency Or vt = 14 Then ' vbDecimal = 14
        Dim numStr
        numStr = CStr(v)
        numStr = Replace(numStr, ",", ".")
        If Left(numStr, 1) = "." Then
            numStr = "0" & numStr
        ElseIf Left(numStr, 2) = "-." Then
            numStr = "-0." & Mid(numStr, 3)
        End If
        If (InStr(numStr, "E") > 0 Or InStr(numStr, "e") > 0) And InStr(numStr, ".") = 0 Then
            numStr = Replace(Replace(numStr, "E", ".0E"), "e", ".0e")
        End If
        FormatCellValue = numStr
        Exit Function
    End If

    If vt = vbDate Then
        FormatCellValue = """" & FormatDateIso(v) & """"
        Exit Function
    End If

    ' String / general value
    Dim s
    s = StripWhitespace(StripControlChars(NormalizeNewlines(v)))
    If InStr(s, vbLf) > 0 Then
        FormatCellValue = FormatBlockScalar(s, blockIndent)
    Else
        FormatCellValue = """" & EscapeYamlString(s) & """"
    End If
End Function

Function IsMatchingExtension(filePath, fso)
    Dim ext
    ext = LCase(fso.GetExtensionName(filePath))
    IsMatchingExtension = (ext = "xlsx" Or ext = "xlsm" Or ext = "xls")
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
    Dim t, hasChartVal, shpNameLower
    hasChartVal = 0
    shpNameLower = ""
    On Error Resume Next
    shpNameLower = LCase(shp.Name)
    If Err.Number <> 0 Then Err.Clear
    hasChartVal = shp.HasChart
    If Err.Number <> 0 Then
        Err.Clear
        hasChartVal = 0
    End If
    If hasChartVal = -1 Then
        On Error GoTo 0
        GetShapeTypeName = "Chart"
        Exit Function
    End If
    t = shp.Type
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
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
        Case 11 ' msoLinkedPicture
            GetShapeTypeName = "LinkedPicture"
        Case 6 ' msoGroup
            GetShapeTypeName = "Group"
        Case 19 ' msoTable
            GetShapeTypeName = "Table"
        Case 24 ' msoSmartArt
            GetShapeTypeName = "SmartArt"
        Case 9 ' msoLine
            GetShapeTypeName = "Line"
        Case 4 ' msoComment
            GetShapeTypeName = "Comment"
        Case 5 ' msoFreeform
            GetShapeTypeName = "Freeform"
        Case 21 ' msoDiagram
            GetShapeTypeName = "Diagram"
        Case 8 ' msoFormControl
            Dim fcType
            fcType = 0
            On Error Resume Next
            fcType = shp.FormControlType
            On Error GoTo 0
            Select Case fcType
                Case 0: GetShapeTypeName = "Button"
                Case 1: GetShapeTypeName = "CheckBox"
                Case 2: GetShapeTypeName = "DropDown"
                Case 3: GetShapeTypeName = "ListBox"
                Case 4: GetShapeTypeName = "OptionButton"
                Case 6: GetShapeTypeName = "ScrollBar"
                Case 7: GetShapeTypeName = "Spinner"
                Case Else: GetShapeTypeName = "FormControl"
            End Select
        Case 1 ' msoAutoShape
            Dim ast
            ast = 0
            On Error Resume Next
            ast = shp.AutoShapeType
            If Err.Number <> 0 Then
                Err.Clear
                ast = 0
            End If
            On Error GoTo 0
            Select Case ast
                Case 1
                    If InStr(shpNameLower, "text") > 0 Then
                        GetShapeTypeName = "TextBox"
                    Else
                        GetShapeTypeName = "Rectangle"
                    End If
                Case 2: GetShapeTypeName = "Parallelogram"
                Case 3: GetShapeTypeName = "IsoscelesTriangle"
                Case 4, 13, 63: GetShapeTypeName = "Diamond"
                Case 5, 62: GetShapeTypeName = "RoundedRectangle"
                Case 7: GetShapeTypeName = "IsoscelesTriangle"
                Case 8: GetShapeTypeName = "RightTriangle"
                Case 9: GetShapeTypeName = "Oval"
                Case 10, 16: GetShapeTypeName = "Hexagon"
                Case 19: GetShapeTypeName = "Can"
                Case 20: GetShapeTypeName = "Cube"
                Case 33: GetShapeTypeName = "RightArrow"
                Case 34: GetShapeTypeName = "LeftArrow"
                Case 35: GetShapeTypeName = "UpArrow"
                Case 36: GetShapeTypeName = "DownArrow"
                Case 55, 179: GetShapeTypeName = "Cloud"
                Case 61: GetShapeTypeName = "Rectangle"
                Case 105: GetShapeTypeName = "RectangularCallout"
                Case 106: GetShapeTypeName = "RoundedRectangularCallout"
                Case 107: GetShapeTypeName = "OvalCallout"
                Case 108: GetShapeTypeName = "CloudCallout"
                Case Else
                    If InStr(shpNameLower, "text") > 0 Then
                        GetShapeTypeName = "TextBox"
                    ElseIf InStr(shpNameLower, "rounded rectangular callout") > 0 Then
                        GetShapeTypeName = "RoundedRectangularCallout"
                    ElseIf InStr(shpNameLower, "rectangular callout") > 0 Then
                        GetShapeTypeName = "RectangularCallout"
                    ElseIf InStr(shpNameLower, "oval callout") > 0 Then
                        GetShapeTypeName = "OvalCallout"
                    Else
                        GetShapeTypeName = "AutoShape"
                    End If
            End Select
        Case Else
            If InStr(shpNameLower, "text") > 0 Then
                GetShapeTypeName = "TextBox"
            Else
                GetShapeTypeName = "Shape"
            End If
    End Select
End Function

Function ExtractShapeText(shp)
    Dim txt, hasChartVal, hasTitleVal, hasTf2Val, shpTypeVal, grpCount, g, grpTxt, itemTxt
    txt = ""
    hasChartVal = 0
    hasTitleVal = 0
    hasTf2Val = 0
    shpTypeVal = 0

    On Error Resume Next
    hasChartVal = shp.HasChart
    If Err.Number <> 0 Then Err.Clear: hasChartVal = 0
    If hasChartVal = -1 Then
        hasTitleVal = shp.Chart.HasTitle
        If Err.Number <> 0 Then Err.Clear: hasTitleVal = 0
        If hasTitleVal = -1 Or hasTitleVal = True Then
            txt = shp.Chart.ChartTitle.Text
            If Err.Number <> 0 Then Err.Clear: txt = ""
        End If
        On Error GoTo 0
        ExtractShapeText = StripWhitespace(StripControlChars(NormalizeNewlines(txt)))
        Exit Function
    End If

    hasTf2Val = shp.TextFrame2.HasText
    If Err.Number <> 0 Then Err.Clear: hasTf2Val = 0
    If hasTf2Val = -1 Then
        txt = shp.TextFrame2.TextRange.Text
        If Err.Number <> 0 Then Err.Clear: txt = ""
    End If

    If txt = "" Then
        txt = shp.TextFrame.Characters.Text
        If Err.Number <> 0 Then Err.Clear: txt = ""
    End If

    shpTypeVal = shp.Type
    If Err.Number <> 0 Then Err.Clear: shpTypeVal = 0

    If txt = "" And shpTypeVal = 24 Then ' msoSmartArt
        Dim saCount, sai, saNode, saNodeTxt, saTxt
        saTxt = ""
        saCount = 0
        saCount = shp.SmartArt.AllNodes.Count
        If Err.Number <> 0 Then Err.Clear: saCount = 0
        For sai = 1 To saCount
            Set saNode = Nothing
            Set saNode = shp.SmartArt.AllNodes(sai)
            If Err.Number <> 0 Then Err.Clear: Set saNode = Nothing
            If Not saNode Is Nothing Then
                saNodeTxt = ""
                saNodeTxt = saNode.TextFrame2.TextRange.Text
                If Err.Number <> 0 Then Err.Clear: saNodeTxt = ""
                saNodeTxt = StripWhitespace(StripControlChars(NormalizeNewlines(saNodeTxt)))
                If saNodeTxt <> "" Then
                    If saTxt <> "" Then saTxt = saTxt & vbLf
                    saTxt = saTxt & saNodeTxt
                End If
            End If
        Next
        txt = saTxt
    End If

    If txt = "" And shpTypeVal = 6 Then ' msoGroup
        grpTxt = ""
        grpCount = 0
        grpCount = shp.GroupItems.Count
        If Err.Number <> 0 Then Err.Clear: grpCount = 0
        On Error GoTo 0
        For g = 1 To grpCount
            Dim grpItem
            Set grpItem = Nothing
            On Error Resume Next
            Set grpItem = shp.GroupItems(g)
            If Err.Number <> 0 Then Err.Clear: Set grpItem = Nothing
            On Error GoTo 0
            If Not grpItem Is Nothing Then
                itemTxt = ExtractShapeText(grpItem)
                If itemTxt <> "" Then
                    If grpTxt <> "" Then grpTxt = grpTxt & vbLf
                    grpTxt = grpTxt & itemTxt
                End If
            End If
        Next
        txt = grpTxt
    End If
    If txt = "" And shpTypeVal <> 13 And shpTypeVal <> 11 Then
        On Error Resume Next
        txt = shp.AlternativeText
        If Err.Number <> 0 Then Err.Clear: txt = ""
    End If
    On Error GoTo 0
    ExtractShapeText = StripWhitespace(StripControlChars(NormalizeNewlines(txt)))
End Function

Function IsConnectorShape(shp)
    Dim isConn, shpType, bConn, eConn
    isConn = 0
    shpType = 0
    bConn = 0
    eConn = 0
    On Error Resume Next
    isConn = shp.Connector
    If Err.Number <> 0 Then
        Err.Clear
        isConn = 0
    End If
    If isConn = -1 Then
        On Error GoTo 0
        IsConnectorShape = True
        Exit Function
    End If
    shpType = shp.Type
    If Err.Number <> 0 Then
        Err.Clear
        shpType = 0
    End If
    If shpType = 9 Then ' msoLine
        bConn = shp.ConnectorFormat.BeginConnected
        If Err.Number <> 0 Then Err.Clear: bConn = 0
        eConn = shp.ConnectorFormat.EndConnected
        If Err.Number <> 0 Then Err.Clear: eConn = 0
        If bConn = -1 Or eConn = -1 Then
            On Error GoTo 0
            IsConnectorShape = True
            Exit Function
        End If
    End If
    On Error GoTo 0
    IsConnectorShape = False
End Function

Function CompareShapes(s1, s2)
    Dim top1, top2, left1, left2, topDiff
    top1 = 0: top2 = 0: left1 = 0: left2 = 0
    On Error Resume Next
    top1 = CDbl(s1.Top)
    top2 = CDbl(s2.Top)
    left1 = CDbl(s1.Left)
    left2 = CDbl(s2.Left)
    On Error GoTo 0
    topDiff = top1 - top2
    If Abs(topDiff) > 5 Then
        If topDiff < 0 Then
            CompareShapes = -1
        Else
            CompareShapes = 1
        End If
    Else
        If left1 < left2 Then
            CompareShapes = -1
        ElseIf left1 > left2 Then
            CompareShapes = 1
        Else
            CompareShapes = 0
        End If
    End If
End Function

Sub SortShapeArray(ByRef arr(), count)
    Dim i, j, tmp
    For i = 0 To count - 2
        For j = i + 1 To count - 1
            If CompareShapes(arr(i), arr(j)) > 0 Then
                Set tmp = arr(i)
                Set arr(i) = arr(j)
                Set arr(j) = tmp
            End If
        Next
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
' Image / Chart Export & Shape Serialization
' ------------------------------------------------------------------------------

Dim g_App, g_Fso, g_AssetsDir, g_AssetsName, g_ImgSeq, g_ExportEnabled
Dim g_TempWb, g_PrevActiveWb

Sub InitImageExport(app, yamlPath)
    Set g_App = app
    Set g_Fso = CreateObject("Scripting.FileSystemObject")
    g_ExportEnabled = (yamlPath <> "")
    g_AssetsDir = ""
    g_AssetsName = ""
    Set g_TempWb = Nothing
    Set g_PrevActiveWb = Nothing
    g_ImgSeq = 0
    If Not g_ExportEnabled Then Exit Sub
    Dim yamlAbs
    yamlAbs = g_Fso.GetAbsolutePathName(yamlPath)
    g_AssetsName = g_Fso.GetBaseName(yamlAbs) & ".assets"
    g_AssetsDir = g_Fso.BuildPath(g_Fso.GetParentFolderName(yamlAbs), g_AssetsName)
    ' Delete stale PNG files from a previous run
    On Error Resume Next
    If g_Fso.FolderExists(g_AssetsDir) Then
        Dim f
        For Each f In g_Fso.GetFolder(g_AssetsDir).Files
            If LCase(g_Fso.GetExtensionName(f.Name)) = "png" Then f.Delete True
        Next
    End If
    Err.Clear
    On Error GoTo 0
    RemoveAssetsDirIfEmpty
End Sub

Sub RemoveAssetsDirIfEmpty()
    If g_AssetsDir = "" Then Exit Sub
    On Error Resume Next
    If g_Fso.FolderExists(g_AssetsDir) Then
        Dim fld
        Set fld = g_Fso.GetFolder(g_AssetsDir)
        If fld.Files.Count = 0 And fld.SubFolders.Count = 0 Then g_Fso.DeleteFolder g_AssetsDir, True
    End If
    Err.Clear
    On Error GoTo 0
End Sub

Sub FinishImageExport()
    CleanupTempWorkbook
    RemoveAssetsDirIfEmpty
End Sub

Sub CleanupTempWorkbook()
    On Error Resume Next
    If Not g_TempWb Is Nothing Then
        g_TempWb.Close False
        Err.Clear
    End If
    Set g_TempWb = Nothing
    If Not g_PrevActiveWb Is Nothing Then
        g_PrevActiveWb.Activate
        Err.Clear
    End If
    Set g_PrevActiveWb = Nothing
    On Error GoTo 0
End Sub

Function EnsureTempWorkbook()
    EnsureTempWorkbook = False
    If Not IsEmpty(g_TempWb) Then
        If Not g_TempWb Is Nothing Then
            EnsureTempWorkbook = True
            Exit Function
        End If
    End If
    On Error Resume Next
    Set g_PrevActiveWb = Nothing
    Set g_PrevActiveWb = g_App.ActiveWorkbook
    Err.Clear
    Set g_TempWb = g_App.Workbooks.Add
    If Err.Number <> 0 Or g_TempWb Is Nothing Then
        Err.Clear
        Set g_TempWb = Nothing
        On Error GoTo 0
        Exit Function
    End If
    ' Note: the temporary window must stay visible, otherwise pasted pictures render blank.
    Err.Clear
    On Error GoTo 0
    EnsureTempWorkbook = True
End Function

' Exports a picture via a temporary chart in the temporary workbook.
Function ExportViaTempChart(shp, fullPath, ByRef errDetail)
    ExportViaTempChart = False
    Dim w, h, co, ch, attempt, pasted, pic
    If Not EnsureTempWorkbook() Then
        errDetail = "Unable to create temporary workbook"
        Exit Function
    End If
    On Error Resume Next
    w = CDbl(shp.Width)
    h = CDbl(shp.Height)
    If Err.Number <> 0 Or w <= 0 Or h <= 0 Then
        errDetail = "Invalid shape size"
        Err.Clear
        On Error GoTo 0
        Exit Function
    End If
    Set co = g_TempWb.Worksheets(1).ChartObjects.Add(0, 0, w, h)
    If Err.Number <> 0 Then
        errDetail = "Unable to create temporary chart: " & Err.Description
        Err.Clear
        On Error GoTo 0
        Exit Function
    End If
    Set ch = co.Chart
    ch.ChartArea.Format.Fill.Visible = 0
    ch.ChartArea.Format.Line.Visible = 0
    Err.Clear
    pasted = False
    For attempt = 1 To 3
        Err.Clear
        shp.CopyPicture 1, -4147 ' xlScreen, xlPicture
        If Err.Number = 0 Then
            ch.Paste
            If Err.Number = 0 Then
                pasted = True
                Exit For
            End If
        End If
        errDetail = Err.Description
        Err.Clear
        WScript.Sleep 300
    Next
    If pasted Then
        Set pic = Nothing
        Set pic = ch.Shapes(1)
        If Not pic Is Nothing Then
            pic.Left = 0
            pic.Top = 0
            pic.Width = ch.ChartArea.Width
            pic.Height = ch.ChartArea.Height
        End If
        Err.Clear
        ch.Export fullPath, "PNG"
        If Err.Number <> 0 Then
            errDetail = Err.Description
            Err.Clear
        End If
        If g_Fso.FileExists(fullPath) Then ExportViaTempChart = True
    End If
    co.Delete
    Err.Clear
    On Error GoTo 0
End Function

' Exports a picture/chart shape to the assets directory.
Function ExportShapeImage(shp, kind, sheetIdx, seq, ByRef relFile, ByRef errMsg)
    ExportShapeImage = False
    relFile = ""
    errMsg = ""
    If kind = "LinkedPicture" Then
        Dim linkSrc, linkLower
        linkSrc = GetLinkSource(shp)
        linkLower = LCase(linkSrc)
        If linkSrc <> "" And Left(linkLower, 7) <> "http://" And Left(linkLower, 8) <> "https://" And Left(linkLower, 5) <> "file:" Then
            If Not g_Fso.FileExists(linkSrc) Then
                errMsg = "Linked picture source is not accessible: " & linkSrc
                Exit Function
            End If
        End If
    End If
    Dim fname, fullPath, ok, detail
    fname = "sheet" & Right("0" & sheetIdx, 2) & "_" & Right("0" & seq, 2) & ".png"
    CreateFolderRecursive g_Fso, g_AssetsDir
    fullPath = g_Fso.BuildPath(g_AssetsDir, fname)
    On Error Resume Next
    If g_Fso.FileExists(fullPath) Then g_Fso.DeleteFile fullPath, True
    Err.Clear
    ok = False
    detail = ""
    If kind = "Chart" Then
        shp.Chart.Export fullPath, "PNG"
        If Err.Number <> 0 Then
            detail = Err.Description
            Err.Clear
        End If
        ok = g_Fso.FileExists(fullPath)
    End If
    On Error GoTo 0
    If Not ok Then ok = ExportViaTempChart(shp, fullPath, detail)
    If ok Then
        relFile = g_AssetsName & "/" & fname
        ExportShapeImage = True
    Else
        If detail = "" Then detail = "Export failed"
        errMsg = StripWhitespace(StripControlChars(NormalizeNewlines(detail)))
        errMsg = Replace(errMsg, vbLf, " ")
        On Error Resume Next
        If g_Fso.FileExists(fullPath) Then g_Fso.DeleteFile fullPath, True
        On Error GoTo 0
    End If
End Function

Function GetCellAnchor(shp, which)
    Dim addr
    addr = ""
    On Error Resume Next
    If which = 0 Then
        addr = shp.TopLeftCell.Address(False, False)
    Else
        addr = shp.BottomRightCell.Address(False, False)
    End If
    If Err.Number <> 0 Then
        Err.Clear
        addr = ""
    End If
    On Error GoTo 0
    GetCellAnchor = addr
End Function

Function SafeShapeCoord(shp, propName)
    Dim v
    v = 0
    On Error Resume Next
    Select Case propName
        Case "Left": v = shp.Left
        Case "Top": v = shp.Top
        Case "Width": v = shp.Width
        Case "Height": v = shp.Height
    End Select
    If Err.Number <> 0 Then
        Err.Clear
        v = 0
    End If
    On Error GoTo 0
    SafeShapeCoord = FormatCoord(v)
End Function

Function GetLinkSource(shp)
    Dim src
    src = ""
    On Error Resume Next
    src = shp.LinkFormat.SourceFullName
    If Err.Number <> 0 Then Err.Clear: src = ""
    If src = "" Then
        src = shp.DrawingObject.Formula
        If Err.Number <> 0 Then Err.Clear: src = ""
    End If
    On Error GoTo 0
    GetLinkSource = src
End Function

Sub AppendTextField(sb, indent, key, txt)
    If txt = "" Then Exit Sub
    If InStr(txt, vbLf) > 0 Then
        sb.AppendLine indent & key & ": " & FormatBlockScalar(txt, indent & "  ")
    Else
        sb.AppendLine indent & key & ": """ & EscapeYamlString(txt) & """"
    End If
End Sub

Function IsImageKind(kind)
    IsImageKind = (kind = "Picture" Or kind = "LinkedPicture" Or kind = "Chart")
End Function

' Serializes one shape as a YAML list item. bullet is the indentation of the "- ".
Sub EmitShape(sb, shp, bullet, sheetIdx)
    Dim fi, kind, shpText, altText, v, relFile, errMsg, nm
    fi = bullet & "  "
    kind = GetShapeTypeName(shp)
    shpText = ExtractShapeText(shp)
    nm = ""
    On Error Resume Next
    nm = shp.Name
    If Err.Number <> 0 Then Err.Clear
    On Error GoTo 0

    sb.AppendLine bullet & "- name: """ & EscapeYamlString(nm) & """"
    sb.AppendLine fi & "type: """ & EscapeYamlString(kind) & """"
    AppendTextField sb, fi, "text", shpText
    If IsImageKind(kind) Then
        altText = ""
        On Error Resume Next
        altText = shp.AlternativeText
        If Err.Number <> 0 Then Err.Clear: altText = ""
        On Error GoTo 0
        altText = StripWhitespace(StripControlChars(NormalizeNewlines(altText)))
        AppendTextField sb, fi, "alt_text", altText
    End If
    v = GetCellAnchor(shp, 0)
    If v <> "" Then sb.AppendLine fi & "top_left_cell: """ & v & """"
    v = GetCellAnchor(shp, 1)
    If v <> "" Then sb.AppendLine fi & "bottom_right_cell: """ & v & """"
    sb.AppendLine fi & "left: " & SafeShapeCoord(shp, "Left")
    sb.AppendLine fi & "top: " & SafeShapeCoord(shp, "Top")
    sb.AppendLine fi & "width: " & SafeShapeCoord(shp, "Width")
    sb.AppendLine fi & "height: " & SafeShapeCoord(shp, "Height")

    If IsImageKind(kind) And g_ExportEnabled Then
        g_ImgSeq = g_ImgSeq + 1
        sb.AppendLine fi & "image:"
        If ExportShapeImage(shp, kind, sheetIdx, g_ImgSeq, relFile, errMsg) Then
            sb.AppendLine fi & "  file: """ & EscapeYamlString(relFile) & """"
        Else
            sb.AppendLine fi & "  export_error: """ & EscapeYamlString(errMsg) & """"
            WScript.StdErr.WriteLine "Warning: Failed to export image for shape '" & nm & "' on sheet " & sheetIdx & ": " & errMsg
        End If
        If kind = "LinkedPicture" Then
            v = GetLinkSource(shp)
            If v <> "" Then sb.AppendLine fi & "  link_source: """ & EscapeYamlString(v) & """"
        End If
    End If

    If kind = "Group" Then
        Dim sbImg
        Set sbImg = New StringBuilder
        EmitGroupImages sbImg, shp, fi & "  ", sheetIdx
        If sbImg.ToString() <> "" Then
            sb.AppendLine fi & "images:"
            sb.Append sbImg.ToString()
        End If
    End If
End Sub

Sub EmitGroupImages(sb, grp, bullet, sheetIdx)
    Dim cnt, g, item, kind
    cnt = 0
    On Error Resume Next
    cnt = grp.GroupItems.Count
    If Err.Number <> 0 Then Err.Clear: cnt = 0
    On Error GoTo 0
    For g = 1 To cnt
        Set item = Nothing
        On Error Resume Next
        Set item = grp.GroupItems(g)
        If Err.Number <> 0 Then Err.Clear: Set item = Nothing
        On Error GoTo 0
        If Not item Is Nothing Then
            kind = GetShapeTypeName(item)
            If IsImageKind(kind) Then
                EmitShape sb, item, bullet, sheetIdx
            ElseIf kind = "Group" Then
                EmitGroupImages sb, item, bullet, sheetIdx
            End If
        End If
    Next
End Sub

' ------------------------------------------------------------------------------
' Core Extraction & Serialization
' ------------------------------------------------------------------------------

Function ProcessWorkbook(wb, yamlPath)
    Dim sb
    Set sb = New StringBuilder
    InitImageExport wb.Application, yamlPath

    ' 1. Document properties
    Dim title, author
    title = ""
    author = ""
    On Error Resume Next
    title = wb.BuiltinDocumentProperties("Title").Value
    If Err.Number <> 0 Then
        Err.Clear
        title = ""
    End If
    author = wb.BuiltinDocumentProperties("Author").Value
    If Err.Number <> 0 Then
        Err.Clear
        author = ""
    End If
    On Error GoTo 0

    sb.AppendLine "workbook:"
    sb.AppendLine "  title: """ & EscapeYamlString(title) & """"
    sb.AppendLine "  author: """ & EscapeYamlString(author) & """"
    sb.AppendLine "  total_sheets: " & wb.Worksheets.Count
    sb.AppendLine ""
    sb.AppendLine "sheets:"

    ' 2. Sheets iteration
    Dim sIdx, ws
    Dim ur, urAddr
    Dim valArr, isArr, hasCells
    Dim rLow, rHigh, cLow, cHigh, startRow, startCol, r, c, currRow, currCol, cellVal, cellAddr
    Dim shpCount, shp, i, si
    Dim shapeList(), connList()
    Dim numShapes, numConns
    Dim curShp, shpType, shpText, sLines, sResult
    Dim curConn, beginName, endName, beginArrow, endArrow, dir

    For sIdx = 1 To wb.Worksheets.Count
        Set ws = wb.Worksheets(sIdx)
        If sIdx > 1 Then
            sb.AppendLine ""
        End If

        sb.AppendLine "  - name: """ & EscapeYamlString(ws.Name) & """"
        sb.AppendLine "    index: " & sIdx
        g_ImgSeq = 0

        urAddr = "A1"
        On Error Resume Next
        Set ur = ws.UsedRange
        If Err.Number = 0 And Not ur Is Nothing Then
            urAddr = ur.Address(False, False)
        End If
        On Error GoTo 0
        sb.AppendLine "    used_range: """ & urAddr & """"

        ' 2.1 Cells extraction
        hasCells = False
        valArr = Empty
        On Error Resume Next
        valArr = ur.Value
        If Err.Number <> 0 Then
            Err.Clear
            valArr = ur.Value2
        End If
        On Error GoTo 0

        isArr = IsArray(valArr)
        If Not isArr Then
            ' Single cell UsedRange
            If Not IsCellEmpty(valArr) Then
                sb.AppendLine "    cells:"
                hasCells = True
                Dim singleAddr
                singleAddr = ColIndexToLetters(ur.Column) & CStr(ur.Row)
                sb.AppendLine "      " & singleAddr & ": " & FormatCellValue(valArr, "        ")
            End If
        Else
            rLow = LBound(valArr, 1): rHigh = UBound(valArr, 1)
            cLow = LBound(valArr, 2): cHigh = UBound(valArr, 2)
            startRow = ur.Row: startCol = ur.Column

            For r = rLow To rHigh
                currRow = startRow + (r - rLow)
                For c = cLow To cHigh
                    currCol = startCol + (c - cLow)
                    cellVal = valArr(r, c)
                    If Not IsCellEmpty(cellVal) Then
                        If Not hasCells Then
                            sb.AppendLine "    cells:"
                            hasCells = True
                        End If
                        cellAddr = ColIndexToLetters(currCol) & CStr(currRow)
                        sb.AppendLine "      " & cellAddr & ": " & FormatCellValue(cellVal, "        ")
                    End If
                Next
            Next
        End If

        If Not hasCells Then
            sb.AppendLine "    cells: {}"
        End If

        ' 2.2 Shapes and connections extraction
        shpCount = 0
        On Error Resume Next
        shpCount = ws.Shapes.Count
        On Error GoTo 0

        numShapes = 0
        numConns = 0
        If shpCount > 0 Then
            ReDim shapeList(shpCount - 1)
            ReDim connList(shpCount - 1)
            For i = 1 To shpCount
                Set shp = ws.Shapes(i)
                If IsConnectorShape(shp) Then
                    Set connList(numConns) = shp
                    numConns = numConns + 1
                Else
                    Set shapeList(numShapes) = shp
                    numShapes = numShapes + 1
                End If
            Next
        End If

        ' Output shapes
        If numShapes = 0 Then
            sb.AppendLine "    shapes: []"
        Else
            If numShapes > 1 Then
                SortShapeArray shapeList, numShapes
            End If
            sb.AppendLine "    shapes:"
            For i = 0 To numShapes - 1
                Set curShp = shapeList(i)
                EmitShape sb, curShp, "      ", sIdx
            Next
        End If

        ' Output connections
        If numConns = 0 Then
            sb.AppendLine "    connections: []"
        Else
            sb.AppendLine "    connections:"
            For i = 0 To numConns - 1
                Set curConn = connList(i)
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

                beginArrow = False
                endArrow = False
                On Error Resume Next
                If curConn.Line.BeginArrowheadStyle > 1 Then beginArrow = True
                If curConn.Line.EndArrowheadStyle > 1 Then endArrow = True
                On Error GoTo 0

                If beginArrow And endArrow Then
                    dir = "bidirectional"
                ElseIf beginArrow Then
                    dir = "backward"
                ElseIf endArrow Then
                    dir = "forward"
                Else
                    dir = "none"
                End If

                sb.AppendLine "      - name: """ & EscapeYamlString(curConn.Name) & """"
                sb.AppendLine "        begin: """ & EscapeYamlString(beginName) & """"
                sb.AppendLine "        end: """ & EscapeYamlString(endName) & """"
                sb.AppendLine "        direction: """ & dir & """"
            Next
        End If
    Next

    FinishImageExport
    ProcessWorkbook = sb.ToString()
End Function

Function FindOpenWorkbook(app, target, fso)
    Set FindOpenWorkbook = Nothing
    Dim wb, targetName, targetAbs
    targetName = LCase(fso.GetFileName(target))
    targetAbs = ""
    On Error Resume Next
    targetAbs = LCase(fso.GetAbsolutePathName(target))

    Dim wbCol, attempt
    Set wbCol = Nothing
    For attempt = 1 To 5
        Err.Clear
        Set wbCol = app.Workbooks
        If Err.Number = 0 And Not wbCol Is Nothing Then Exit For
        WScript.Sleep 200
    Next
    If Err.Number <> 0 Or wbCol Is Nothing Then
        Err.Clear
        On Error GoTo 0
        Exit Function
    End If

    For Each wb In wbCol
        If Err.Number <> 0 Then
            Err.Clear
            Exit For
        End If
        Dim wbName, wbFull
        wbName = LCase(wb.Name)
        wbFull = LCase(wb.FullName)
        If targetAbs <> "" And wbFull = targetAbs Then
            Set FindOpenWorkbook = wb
            On Error GoTo 0
            Exit Function
        ElseIf wbName = targetName Then
            Set FindOpenWorkbook = wb
            On Error GoTo 0
            Exit Function
        ElseIf wbFull = LCase(target) Then
            Set FindOpenWorkbook = wb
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
        WScript.StdErr.WriteLine "Usage: cscript //Nologo excel2prompt.vbs <input> [output]"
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

    Dim isDirectory
    isDirectory = fso.FolderExists(inputArg)
    If isOutputSpecified Then
        If isDirectory Then
            If fso.FileExists(outputArg) Then
                WScript.StdErr.WriteLine "Error: Target output must be a directory when input is a directory: " & outputArg
                WScript.Quit 1
            End If
        Else
            If fso.FolderExists(outputArg) Or Right(outputArg, 1) = "\" Or Right(outputArg, 1) = "/" Then
                WScript.StdErr.WriteLine "Error: Target output must be a file path when input is a single file: " & outputArg
                WScript.Quit 1
            End If
        End If
    End If

    ' 2. Initialize Excel COM Application
    Dim xlApp, appWasRunning
    appWasRunning = False
    On Error Resume Next
    Set xlApp = GetObject(, "Excel.Application")
    If Err.Number = 0 Then
        If IsObject(xlApp) Then
            If Not xlApp Is Nothing Then
                appWasRunning = True
            End If
        End If
    End If
    If Not appWasRunning Then
        Err.Clear
        Set xlApp = CreateObject("Excel.Application")
        If Err.Number <> 0 Or Not IsObject(xlApp) Then
            WScript.StdErr.WriteLine "Error: Failed to initialize Microsoft Excel COM application (" & Err.Description & ")."
            WScript.Quit 1
        End If
        appWasRunning = False
        xlApp.Visible = True
    End If
    On Error GoTo 0

    xlApp.DisplayAlerts = False
    On Error Resume Next
    xlApp.AutomationSecurity = 3 ' msoAutomationSecurityForceDisable
    On Error GoTo 0

    Dim exitCode
    exitCode = 0

    ' 3. Process Input
    If isDirectory Then
        ' Directory Processing Mode
        Dim files(), fileCount
        ReDim files(63)
        fileCount = 0

        Dim rootFolder
        Set rootFolder = fso.GetFolder(inputArg)
        CollectDirectoryFiles fso, rootFolder, files, fileCount

        Dim i, filePath, relPath, wb, wasOpen, yamlOutput, targetFile
        For i = 0 To fileCount - 1
            filePath = files(i)
            relPath = GetRelativePath(inputArg, filePath, fso)
            wasOpen = False
            Set wb = Nothing

            ' Search running instance first
            Set wb = FindOpenWorkbook(xlApp, filePath, fso)
            If Not wb Is Nothing Then
                wasOpen = True
            Else
                On Error Resume Next
                Set wb = xlApp.Workbooks.Open(filePath, 0, True, , "", "", True, , , , , , False)
                If Err.Number <> 0 Or wb Is Nothing Then
                    WScript.StdErr.WriteLine "Error: Failed to open workbook: " & filePath & " (" & Err.Description & ")"
                    Err.Clear
                    exitCode = 1
                End If
                On Error GoTo 0
            End If

            If Not wb Is Nothing Then
                On Error Resume Next
                targetFile = ""
                If isOutputSpecified Then
                    targetFile = fso.BuildPath(outputArg, relPath & ".txt")
                    EnsureParentFolderExists fso, targetFile
                End If
                yamlOutput = ProcessWorkbook(wb, targetFile)
                CleanupTempWorkbook
                If Err.Number <> 0 Then
                    WScript.StdErr.WriteLine "Error: Failed to process workbook: " & filePath & " (" & Err.Description & ")"
                    Err.Clear
                    exitCode = 1
                Else
                    If isOutputSpecified Then
                        WriteUtf8File targetFile, yamlOutput
                        If Err.Number <> 0 Then
                            WScript.StdErr.WriteLine "Error: Failed to write output file: " & targetFile & " (" & Err.Description & ")"
                            Err.Clear
                            exitCode = 1
                        End If
                    Else
                        SafeStdOutWriteLine relPath
                        SafeStdOutWrite yamlOutput
                    End If
                End If
                On Error GoTo 0

                If Not wasOpen Then
                    On Error Resume Next
                    wb.Close False
                    On Error GoTo 0
                End If
                Set wb = Nothing
            End If
        Next
    Else
        ' Single File Processing Mode
        Dim targetWb, wasAlreadyOpen, absInputPath
        wasAlreadyOpen = False
        Set targetWb = Nothing

        ' Step 1: Active Application Instance Lookup
        Set targetWb = FindOpenWorkbook(xlApp, inputArg, fso)
        If Not targetWb Is Nothing Then
            wasAlreadyOpen = True
        Else
            ' Step 2: Filesystem Path Lookup
            absInputPath = fso.GetAbsolutePathName(inputArg)
            If Not fso.FileExists(absInputPath) Then
                WScript.StdErr.WriteLine "Error: Target file not found: " & inputArg
                If Not appWasRunning Then
                    On Error Resume Next
                    If xlApp.Workbooks.Count = 0 Then xlApp.Quit
                    On Error GoTo 0
                End If
                Set xlApp = Nothing
                WScript.Quit 1
            End If

            If IsTemporaryFile(absInputPath, fso) Then
                WScript.StdErr.WriteLine "Error: Cannot process temporary lock file: " & inputArg
                If Not appWasRunning Then
                    On Error Resume Next
                    If xlApp.Workbooks.Count = 0 Then xlApp.Quit
                    On Error GoTo 0
                End If
                Set xlApp = Nothing
                WScript.Quit 1
            End If

            If Not IsMatchingExtension(absInputPath, fso) Then
                WScript.StdErr.WriteLine "Error: Unsupported file format for Excel extraction: " & inputArg
                If Not appWasRunning Then
                    On Error Resume Next
                    If xlApp.Workbooks.Count = 0 Then xlApp.Quit
                    On Error GoTo 0
                End If
                Set xlApp = Nothing
                WScript.Quit 1
            End If

            On Error Resume Next
            Set targetWb = xlApp.Workbooks.Open(absInputPath, 0, True, , "", "", True, , , , , , False)
            If Err.Number <> 0 Or targetWb Is Nothing Then
                WScript.StdErr.WriteLine "Error: Unable to open workbook: " & absInputPath & " (" & Err.Description & ")"
                If Not appWasRunning Then
                    On Error Resume Next
                    If xlApp.Workbooks.Count = 0 Then xlApp.Quit
                    On Error GoTo 0
                End If
                Set xlApp = Nothing
                WScript.Quit 1
            End If
            On Error GoTo 0
        End If

        ' Convert workbook
        Dim singleYaml, targetSingleOut
        targetSingleOut = ""
        If isOutputSpecified Then
            targetSingleOut = outputArg
            EnsureParentFolderExists fso, targetSingleOut
        End If
        On Error Resume Next
        singleYaml = ProcessWorkbook(targetWb, targetSingleOut)
        CleanupTempWorkbook
        If Err.Number <> 0 Then
            WScript.StdErr.WriteLine "Error: Failed to extract workbook content (" & Err.Description & ")"
            exitCode = 1
        Else
            If isOutputSpecified Then
                WriteUtf8File targetSingleOut, singleYaml
                If Err.Number <> 0 Then
                    WScript.StdErr.WriteLine "Error: Failed to write output file: " & targetSingleOut & " (" & Err.Description & ")"
                    Err.Clear
                    exitCode = 1
                End If
            Else
                SafeStdOutWriteLine targetWb.Name
                SafeStdOutWrite singleYaml
            End If
        End If
        On Error GoTo 0

        If Not wasAlreadyOpen Then
            On Error Resume Next
            targetWb.Close False
            On Error GoTo 0
        End If
        Set targetWb = Nothing
    End If

    ' 4. Clean up Excel COM Application
    If Not appWasRunning Then
        On Error Resume Next
        If xlApp.Workbooks.Count = 0 Then
            xlApp.Quit
        End If
        On Error GoTo 0
    End If
    Set xlApp = Nothing

    WScript.Quit exitCode
End Sub

Main

