' ==============================================================================
' ppt2prompt.vbs
' Part of the office2prompt toolkit.
' Converts Microsoft PowerPoint presentations (.pptx, .pptm, .ppt) into
' structured YAML representations optimized for LLM prompts and context ingestion.
'
' CLI Invocation:
'   cscript //Nologo ppt2prompt.vbs <input> [output]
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
' Text Sanitization & String Helpers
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

Function StripWhitespace(s)
    If IsNull(s) Or IsEmpty(s) Then
        StripWhitespace = ""
        Exit Function
    End If
    Dim res
    res = CStr(s)
    Do While Left(res, 1) = " " Or Left(res, 1) = vbTab Or Left(res, 1) = vbLf Or Left(res, 1) = vbCr
        res = Mid(res, 2)
    Loop
    Do While Right(res, 1) = " " Or Right(res, 1) = vbTab Or Right(res, 1) = vbLf Or Right(res, 1) = vbCr
        res = Left(res, Len(res) - 1)
    Loop
    StripWhitespace = res
End Function

Function CleanPptText(txt)
    If IsNull(txt) Or IsEmpty(txt) Then
        CleanPptText = ""
        Exit Function
    End If
    Dim s
    s = CStr(txt)
    s = Replace(s, Chr(12), "")   ' Page break / Form feed
    s = Replace(s, Chr(7), "")    ' Cell mark
    s = Replace(s, Chr(11), vbLf) ' Soft line break (Shift+Enter)
    s = Replace(s, vbCrLf, vbLf)
    s = Replace(s, vbCr, vbLf)
    s = Replace(s, Chr(160), " ") ' Non-breaking space
    CleanPptText = StripWhitespace(s)
End Function

Function CleanTableCellText(txt)
    If IsNull(txt) Or IsEmpty(txt) Then
        CleanTableCellText = ""
        Exit Function
    End If
    Dim s
    s = CStr(txt)
    s = Replace(s, Chr(12), "")
    s = Replace(s, Chr(7), "")
    s = Replace(s, Chr(11), "<br>")
    s = Replace(s, vbCrLf, "<br>")
    s = Replace(s, vbCr, "<br>")
    s = Replace(s, vbLf, "<br>")
    s = Replace(s, Chr(160), " ")
    s = Replace(s, "|", "\|")
    CleanTableCellText = StripWhitespace(s)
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
    s = CStr(d)
    s = Replace(s, ",", ".")
    If InStr(s, ".") = 0 Then
        s = s & ".0"
    End If
    FormatCoord = s
End Function

Function FormatBlockScalar(txt, indentStr)
    Dim s, lines, i, res
    s = NormalizeNewlines(txt)
    If s = "" Then
        FormatBlockScalar = ""
        Exit Function
    End If
    lines = Split(s, vbLf)
    res = "|-"
    For i = 0 To UBound(lines)
        If lines(i) = "" Then
            res = res & vbLf
        Else
            res = res & vbLf & indentStr & lines(i)
        End If
    Next
    FormatBlockScalar = res
End Function

Function StartsWithBullet(txt)
    Dim t
    t = Trim(txt)
    If Left(t, 2) = "- " Or Left(t, 2) = "* " Or Left(t, 2) = "+ " Then
        StartsWithBullet = True
    Else
        StartsWithBullet = False
    End If
End Function

Function StartsWithNumber(txt)
    Dim t, i, ch
    t = Trim(txt)
    StartsWithNumber = False
    If Len(t) < 3 Then Exit Function
    For i = 1 To Len(t)
        ch = Mid(t, i, 1)
        If ch >= "0" And ch <= "9" Then
            ' continue scanning digits
        ElseIf (ch = "." Or ch = ")") And i > 1 Then
            If Mid(t, i + 1, 1) = " " Then
                StartsWithNumber = True
                Exit Function
            End If
            Exit Function
        Else
            Exit Function
        End If
    Next
End Function

' ------------------------------------------------------------------------------
' File System & UTF-8 Stream Utilities
' ------------------------------------------------------------------------------

Function IsMatchingExtension(filePath, fso)
    Dim ext
    ext = LCase(fso.GetExtensionName(filePath))
    IsMatchingExtension = (ext = "pptx" Or ext = "pptm" Or ext = "ppt")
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
' PowerPoint Model Inspection Helpers
' ------------------------------------------------------------------------------

Function GetSlideTitle(sld)
    Dim res
    res = ""
    On Error Resume Next
    If sld.Shapes.HasTitle Then
        res = sld.Shapes.Title.TextFrame.TextRange.Text
    End If
    If res = "" Then
        Dim shp
        For Each shp In sld.Shapes
            If shp.Type = 14 Then ' msoPlaceholder
                If shp.PlaceholderFormat.Type = 1 Or shp.PlaceholderFormat.Type = 3 Then
                    res = shp.TextFrame.TextRange.Text
                    Exit For
                End If
            End If
        Next
    End If
    On Error GoTo 0
    GetSlideTitle = CleanPptText(res)
End Function

Function GetSlideLayoutName(sld)
    Dim lEnum, mapped, name
    lEnum = 0
    On Error Resume Next
    lEnum = sld.Layout
    On Error GoTo 0

    Select Case lEnum
        Case 1: mapped = "Title Slide"
        Case 2: mapped = "Title and Content"
        Case 3: mapped = "Section Header"
        Case 4: mapped = "Two Content"
        Case 5: mapped = "Comparison"
        Case 6: mapped = "Title Only"
        Case 7: mapped = "Blank"
        Case 8: mapped = "Content with Caption"
        Case 9: mapped = "Picture with Caption"
        Case 10: mapped = "Vertical Title and Text"
        Case 11: mapped = "Vertical Title and Text"
        Case 12: mapped = "Large Object"
        Case 13: mapped = "Object"
        Case 14: mapped = "Text and Chart"
        Case 15: mapped = "Chart and Text"
        Case 16: mapped = "Text and Clip Art"
        Case 17: mapped = "Clip Art and Text"
        Case 18: mapped = "Text and Media Clip"
        Case 19: mapped = "Media Clip and Text"
        Case 20: mapped = "Text and Table"
        Case 21: mapped = "Table and Text"
        Case 22: mapped = "Text and Media Clip"
        Case 23: mapped = "Media Clip and Text"
        Case 24: mapped = "Text and Diagram"
        Case 25: mapped = "Diagram and Text"
        Case Else: mapped = ""
    End Select

    If mapped <> "" Then
        GetSlideLayoutName = mapped
        Exit Function
    End If

    name = ""
    On Error Resume Next
    name = sld.CustomLayout.Name
    On Error GoTo 0
    If name <> "" Then
        GetSlideLayoutName = name
    Else
        GetSlideLayoutName = "Custom"
    End If
End Function

Function ExtractSlideNotes(sld)
    Dim notesText, shp, idx
    notesText = ""
    On Error Resume Next
    For Each shp In sld.NotesPage.Shapes
        If shp.Type = 14 Then ' msoPlaceholder
            If shp.PlaceholderFormat.Type = 2 Then ' ppPlaceholderBody = 2
                notesText = shp.TextFrame.TextRange.Text
                Exit For
            End If
        End If
    Next

    If notesText = "" Then
        idx = 0
        For Each shp In sld.NotesPage.Shapes
            idx = idx + 1
            If idx = 2 And shp.HasTextFrame Then
                notesText = shp.TextFrame.TextRange.Text
                Exit For
            End If
        Next
    End If
    On Error GoTo 0
    ExtractSlideNotes = CleanPptText(notesText)
End Function

Function GetShapeTypeName(shp)
    Dim t
    On Error Resume Next
    If shp.HasTable Then
        GetShapeTypeName = "Table"
        Exit Function
    End If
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
        Case 14 ' msoPlaceholder
            Dim phType
            phType = 0
            On Error Resume Next
            phType = shp.PlaceholderFormat.Type
            On Error GoTo 0
            Select Case phType
                Case 1, 3 ' ppPlaceholderTitle, ppPlaceholderCenterTitle
                    GetShapeTypeName = "Title"
                Case 2, 4 ' ppPlaceholderBody, ppPlaceholderSubtitle
                    GetShapeTypeName = "TextBox"
                Case 7 ' ppPlaceholderObject
                    If shp.HasTable Then
                        GetShapeTypeName = "Table"
                    ElseIf shp.HasChart Then
                        GetShapeTypeName = "Chart"
                    Else
                        GetShapeTypeName = "TextBox"
                    End If
                Case Else
                    GetShapeTypeName = "TextBox"
            End Select
        Case 17 ' msoTextBox
            GetShapeTypeName = "TextBox"
        Case 19 ' msoTable
            GetShapeTypeName = "Table"
        Case 3 ' msoChart
            GetShapeTypeName = "Chart"
        Case 13 ' msoPicture
            GetShapeTypeName = "Picture"
        Case 6 ' msoGroup
            GetShapeTypeName = "Group"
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
                Case 1: GetShapeTypeName = "Rectangle"
                Case 5: GetShapeTypeName = "RoundedRectangle"
                Case 9: GetShapeTypeName = "Oval"
                Case 3: GetShapeTypeName = "IsoscelesTriangle"
                Case 4: GetShapeTypeName = "RightTriangle"
                Case 13: GetShapeTypeName = "Diamond"
                Case 16: GetShapeTypeName = "Hexagon"
                Case 19: GetShapeTypeName = "Can"
                Case 20: GetShapeTypeName = "Cube"
                Case 33: GetShapeTypeName = "RightArrow"
                Case 34: GetShapeTypeName = "LeftArrow"
                Case 35: GetShapeTypeName = "UpArrow"
                Case 36: GetShapeTypeName = "DownArrow"
                Case 55: GetShapeTypeName = "Cloud"
                Case 61: GetShapeTypeName = "RectangularCallout"
                Case 62: GetShapeTypeName = "RoundedRectangularCallout"
                Case 63: GetShapeTypeName = "OvalCallout"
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

Function ExtractPptShapeText(shp)
    Dim res
    res = ""
    On Error Resume Next
    If shp.HasTable Then
        ExtractPptShapeText = ""
        Exit Function
    End If
    If shp.HasChart Then
        If shp.Chart.HasTitle Then
            res = shp.Chart.ChartTitle.Text
        End If
        ExtractPptShapeText = CleanPptText(res)
        Exit Function
    End If

    If shp.HasTextFrame Then
        If shp.TextFrame.HasText Then
            Dim tr, pCount, pIdx, para, pText, bType, indLvl, prefix
            Set tr = shp.TextFrame.TextRange
            pCount = tr.Paragraphs.Count
            Dim pLines(), pLineCount
            ReDim pLines(pCount)
            pLineCount = 0

            For pIdx = 1 To pCount
                Set para = tr.Paragraphs(pIdx)
                pText = CleanPptText(para.Text)
                If pText <> "" Then
                    bType = 0
                    indLvl = 1
                    On Error Resume Next
                    bType = para.ParagraphFormat.Bullet.Type
                    indLvl = para.IndentLevel
                    On Error GoTo 0

                    If indLvl < 1 Then indLvl = 1

                    prefix = ""
                    If bType = 1 Then ' ppBulletUnnumbered
                        If StartsWithBullet(pText) Then
                            prefix = String((indLvl - 1) * 2, " ")
                        Else
                            prefix = String((indLvl - 1) * 2, " ") & "- "
                        End If
                    ElseIf bType = 2 Then ' ppBulletNumbered
                        If StartsWithNumber(pText) Then
                            prefix = String((indLvl - 1) * 2, " ")
                        Else
                            Dim bNum
                            bNum = 1
                            On Error Resume Next
                            bNum = para.ParagraphFormat.Bullet.Number
                            On Error GoTo 0
                            prefix = String((indLvl - 1) * 2, " ") & CStr(bNum) & ". "
                        End If
                    Else
                        If indLvl > 1 Then
                            prefix = String((indLvl - 1) * 2, " ")
                        End If
                    End If

                    pLines(pLineCount) = prefix & pText
                    pLineCount = pLineCount + 1
                End If
            Next

            If pLineCount > 0 Then
                Dim finalLines()
                ReDim finalLines(pLineCount - 1)
                For pIdx = 0 To pLineCount - 1
                    finalLines(pIdx) = pLines(pIdx)
                Next
                res = Join(finalLines, vbLf)
            End If
        End If
    End If

    If res = "" And shp.Type = 6 Then ' msoGroup
        Dim g, grpTxt, itemTxt
        grpTxt = ""
        For g = 1 To shp.GroupItems.Count
            itemTxt = ExtractPptShapeText(shp.GroupItems(g))
            If itemTxt <> "" Then
                If grpTxt <> "" Then grpTxt = grpTxt & vbLf
                grpTxt = grpTxt & itemTxt
            End If
        Next
        res = grpTxt
    End If
    On Error GoTo 0
    ExtractPptShapeText = StripWhitespace(res)
End Function

Function FormatPptTableMarkdown(tbl)
    Dim rCount, cCount
    rCount = tbl.Rows.Count
    cCount = tbl.Columns.Count
    If rCount = 0 Or cCount = 0 Then
        FormatPptTableMarkdown = ""
        Exit Function
    End If

    Dim grid()
    ReDim grid(rCount, cCount)
    Dim r, c, cellVal
    Dim colWidths()
    ReDim colWidths(cCount)
    For c = 1 To cCount
        colWidths(c) = 3
    Next

    For r = 1 To rCount
        For c = 1 To cCount
            cellVal = ""
            On Error Resume Next
            cellVal = tbl.Cell(r, c).Shape.TextFrame.TextRange.Text
            On Error GoTo 0
            cellVal = CleanTableCellText(cellVal)
            grid(r, c) = cellVal
            If Len(cellVal) > colWidths(c) Then
                colWidths(c) = Len(cellVal)
            End If
        Next
    Next

    Dim sb
    Set sb = New StringBuilder
    Dim rowStr

    ' Header row
    rowStr = "| "
    For c = 1 To cCount
        rowStr = rowStr & grid(1, c) & Space(colWidths(c) - Len(grid(1, c)))
        If c < cCount Then rowStr = rowStr & " | "
    Next
    rowStr = rowStr & " |"
    sb.AppendLine rowStr

    ' Separator row
    rowStr = "|-"
    For c = 1 To cCount
        rowStr = rowStr & String(colWidths(c), "-")
        If c < cCount Then rowStr = rowStr & "-|-"
    Next
    rowStr = rowStr & "-|"
    sb.AppendLine rowStr

    ' Data rows
    For r = 2 To rCount
        rowStr = "| "
        For c = 1 To cCount
            rowStr = rowStr & grid(r, c) & Space(colWidths(c) - Len(grid(r, c)))
            If c < cCount Then rowStr = rowStr & " | "
        Next
        rowStr = rowStr & " |"
        sb.AppendLine rowStr
    Next

    FormatPptTableMarkdown = StripWhitespace(sb.ToString())
End Function

Function CompareShapes(s1, s2)
    Dim topDiff
    topDiff = s1.Top - s2.Top
    If Abs(topDiff) > 5 Then
        If topDiff < 0 Then
            CompareShapes = -1
        Else
            CompareShapes = 1
        End If
    Else
        If s1.Left < s2.Left Then
            CompareShapes = -1
        ElseIf s1.Left > s2.Left Then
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

' ------------------------------------------------------------------------------
' Core Presentation Processing & YAML Serialization
' ------------------------------------------------------------------------------

Function ProcessPresentation(pres)
    Dim sb
    Set sb = New StringBuilder

    ' 1. Presentation metadata
    Dim title, author
    title = ""
    author = ""
    On Error Resume Next
    title = pres.BuiltinDocumentProperties("Title").Value
    If Err.Number <> 0 Then
        Err.Clear
        title = ""
    End If
    author = pres.BuiltinDocumentProperties("Author").Value
    If Err.Number <> 0 Then
        Err.Clear
        author = ""
    End If
    On Error GoTo 0

    Dim totalSlides, slideWidth, slideHeight
    totalSlides = pres.Slides.Count
    slideWidth = 960.0
    slideHeight = 540.0
    On Error Resume Next
    slideWidth = pres.PageSetup.SlideWidth
    slideHeight = pres.PageSetup.SlideHeight
    On Error GoTo 0

    sb.AppendLine "presentation:"
    sb.AppendLine "  title: """ & EscapeYamlString(title) & """"
    sb.AppendLine "  author: """ & EscapeYamlString(author) & """"
    sb.AppendLine "  total_slides: " & totalSlides
    sb.AppendLine "  slide_width: " & FormatCoord(slideWidth)
    sb.AppendLine "  slide_height: " & FormatCoord(slideHeight)
    sb.AppendLine ""
    sb.AppendLine "slides:"

    ' 2. Slides iteration
    Dim sIdx, sld, sldTitle, sldLayout, sldNotes
    Dim shpCount, shp, i
    Dim shapeList(), connList()
    Dim numShapes, numConns
    Dim curShp, shpType, shpText, tblMd
    Dim curConn, beginName, endName, beginArrow, endArrow, dir
    Dim cmtCount, ci, cmt, cmtAuthor, cmtText

    For sIdx = 1 To totalSlides
        Set sld = pres.Slides(sIdx)
        If sIdx > 1 Then
            sb.AppendLine ""
        End If

        sldTitle = GetSlideTitle(sld)
        sldLayout = GetSlideLayoutName(sld)
        sldNotes = ExtractSlideNotes(sld)

        sb.AppendLine "  - slide: " & sIdx
        sb.AppendLine "    title: """ & EscapeYamlString(sldTitle) & """"
        sb.AppendLine "    layout: """ & EscapeYamlString(sldLayout) & """"

        If sldNotes = "" Then
            sb.AppendLine "    notes: """""
        Else
            sb.AppendLine "    notes: " & FormatBlockScalar(sldNotes, "      ")
        End If

        ' Classify shapes on the slide
        shpCount = 0
        On Error Resume Next
        shpCount = sld.Shapes.Count
        On Error GoTo 0

        numShapes = 0
        numConns = 0
        If shpCount > 0 Then
            ReDim shapeList(shpCount - 1)
            ReDim connList(shpCount - 1)
            For i = 1 To shpCount
                Set shp = sld.Shapes(i)
                If IsConnectorShape(shp) Then
                    Set connList(numConns) = shp
                    numConns = numConns + 1
                Else
                    Set shapeList(numShapes) = shp
                    numShapes = numShapes + 1
                End If
            Next
        End If

        ' Sort visual shapes top-to-bottom, left-to-right
        If numShapes > 1 Then
            SortShapeArray shapeList, numShapes
        End If

        ' 2.1 Output shapes
        If numShapes = 0 Then
            sb.AppendLine "    shapes: []"
        Else
            sb.AppendLine "    shapes:"
            For i = 0 To numShapes - 1
                Set curShp = shapeList(i)
                shpType = GetShapeTypeName(curShp)

                sb.AppendLine "      - name: """ & EscapeYamlString(curShp.Name) & """"
                sb.AppendLine "        type: """ & EscapeYamlString(shpType) & """"

                If shpType = "Table" And curShp.HasTable Then
                    tblMd = FormatPptTableMarkdown(curShp.Table)
                    If tblMd <> "" Then
                        sb.AppendLine "        markdown_table: " & FormatBlockScalar(tblMd, "          ")
                    End If
                Else
                    shpText = ExtractPptShapeText(curShp)
                    If shpText <> "" Then
                        If InStr(shpText, vbLf) > 0 Then
                            sb.AppendLine "        text: " & FormatBlockScalar(shpText, "          ")
                        Else
                            sb.AppendLine "        text: """ & EscapeYamlString(shpText) & """"
                        End If
                    End If
                End If

                sb.AppendLine "        left: " & FormatCoord(curShp.Left)
                sb.AppendLine "        top: " & FormatCoord(curShp.Top)
                sb.AppendLine "        width: " & FormatCoord(curShp.Width)
                sb.AppendLine "        height: " & FormatCoord(curShp.Height)
            Next
        End If

        ' 2.2 Output connections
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
                Else
                    dir = "forward"
                End If

                sb.AppendLine "      - name: """ & EscapeYamlString(curConn.Name) & """"
                sb.AppendLine "        begin: """ & EscapeYamlString(beginName) & """"
                sb.AppendLine "        end: """ & EscapeYamlString(endName) & """"
                sb.AppendLine "        direction: """ & dir & """"
            Next
        End If

        ' 2.3 Output comments
        cmtCount = 0
        On Error Resume Next
        cmtCount = sld.Comments.Count
        On Error GoTo 0

        If cmtCount = 0 Then
            sb.AppendLine "    comments: []"
        Else
            sb.AppendLine "    comments:"
            For ci = 1 To cmtCount
                Set cmt = sld.Comments(ci)
                cmtAuthor = ""
                cmtText = ""
                On Error Resume Next
                cmtAuthor = cmt.Author
                cmtText = CleanPptText(cmt.Text)
                On Error GoTo 0

                sb.AppendLine "      - author: """ & EscapeYamlString(cmtAuthor) & """"
                If InStr(cmtText, vbLf) > 0 Then
                    sb.AppendLine "        text: " & FormatBlockScalar(cmtText, "          ")
                Else
                    sb.AppendLine "        text: """ & EscapeYamlString(cmtText) & """"
                End If
            Next
        End If
    Next

    ProcessPresentation = sb.ToString()
End Function

' ------------------------------------------------------------------------------
' COM Instance Lookup & Directory Traversal
' ------------------------------------------------------------------------------

Function FindOpenPresentation(app, target, fso)
    Set FindOpenPresentation = Nothing
    Dim pres, targetName, targetAbs
    targetName = LCase(fso.GetFileName(target))
    targetAbs = ""
    On Error Resume Next
    targetAbs = LCase(fso.GetAbsolutePathName(target))

    Dim presCol, attempt
    Set presCol = Nothing
    For attempt = 1 To 5
        Err.Clear
        Set presCol = app.Presentations
        If Err.Number = 0 And Not presCol Is Nothing Then Exit For
        WScript.Sleep 200
    Next
    If Err.Number <> 0 Or presCol Is Nothing Then
        Err.Clear
        On Error GoTo 0
        Exit Function
    End If

    For Each pres In presCol
        If Err.Number <> 0 Then
            Err.Clear
            Exit For
        End If
        Dim presName, presFull
        presName = LCase(pres.Name)
        presFull = LCase(pres.FullName)
        If targetAbs <> "" And presFull = targetAbs Then
            Set FindOpenPresentation = pres
            On Error GoTo 0
            Exit Function
        ElseIf presName = targetName Then
            Set FindOpenPresentation = pres
            On Error GoTo 0
            Exit Function
        ElseIf presFull = LCase(target) Then
            Set FindOpenPresentation = pres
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
        WScript.StdErr.WriteLine "Usage: cscript //Nologo ppt2prompt.vbs <input> [output]"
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

    ' 2. Initialize PowerPoint COM Application
    Dim pptApp, appWasRunning
    appWasRunning = False
    On Error Resume Next
    Set pptApp = GetObject(, "PowerPoint.Application")
    If Err.Number = 0 Then
        If IsObject(pptApp) Then
            If Not pptApp Is Nothing Then
                appWasRunning = True
            End If
        End If
    End If
    If Not appWasRunning Then
        Err.Clear
        Set pptApp = CreateObject("PowerPoint.Application")
        If Err.Number <> 0 Or Not IsObject(pptApp) Then
            WScript.StdErr.WriteLine "Error: Failed to initialize Microsoft PowerPoint COM application (" & Err.Description & ")."
            WScript.Quit 1
        End If
        appWasRunning = False
        On Error Resume Next
        pptApp.Visible = True
        On Error GoTo 0
    End If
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

        Dim i, filePath, relPath, pres, wasOpen, yamlOutput, targetFile
        For i = 0 To fileCount - 1
            filePath = files(i)
            relPath = GetRelativePath(inputArg, filePath, fso)
            wasOpen = False
            Set pres = Nothing

            ' Search running instance first
            Set pres = FindOpenPresentation(pptApp, filePath, fso)
            If Not pres Is Nothing Then
                wasOpen = True
            Else
                On Error Resume Next
                ' Open(FileName, ReadOnly, Untitled, WithWindow)
                Set pres = pptApp.Presentations.Open(filePath, -1, 0, 0)
                If Err.Number <> 0 Or pres Is Nothing Then
                    WScript.StdErr.WriteLine "Error: Failed to open presentation: " & filePath & " (" & Err.Description & ")"
                    Err.Clear
                    exitCode = 1
                End If
                On Error GoTo 0
            End If

            If Not pres Is Nothing Then
                On Error Resume Next
                yamlOutput = ProcessPresentation(pres)
                If Err.Number <> 0 Then
                    WScript.StdErr.WriteLine "Error: Failed to process presentation: " & filePath & " (" & Err.Description & ")"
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
                    pres.Saved = True
                    pres.Close
                    On Error GoTo 0
                End If
                Set pres = Nothing
            End If
        Next
    Else
        ' Single File Processing Mode
        Dim targetPres, wasAlreadyOpen, absInputPath
        wasAlreadyOpen = False
        Set targetPres = Nothing

        ' Step 1: Active Application Instance Lookup
        Set targetPres = FindOpenPresentation(pptApp, inputArg, fso)
        If Not targetPres Is Nothing Then
            wasAlreadyOpen = True
        Else
            ' Step 2: Filesystem Path Lookup
            absInputPath = fso.GetAbsolutePathName(inputArg)
            If Not fso.FileExists(absInputPath) Then
                WScript.StdErr.WriteLine "Error: Target file not found: " & inputArg
                If Not appWasRunning Then
                    On Error Resume Next
                    If pptApp.Presentations.Count = 0 Then pptApp.Quit
                    On Error GoTo 0
                End If
                Set pptApp = Nothing
                WScript.Quit 1
            End If

            If IsTemporaryFile(absInputPath, fso) Then
                WScript.StdErr.WriteLine "Error: Cannot process temporary lock file: " & inputArg
                If Not appWasRunning Then
                    On Error Resume Next
                    If pptApp.Presentations.Count = 0 Then pptApp.Quit
                    On Error GoTo 0
                End If
                Set pptApp = Nothing
                WScript.Quit 1
            End If

            If Not IsMatchingExtension(absInputPath, fso) Then
                WScript.StdErr.WriteLine "Error: Unsupported file format for PowerPoint extraction: " & inputArg
                If Not appWasRunning Then
                    On Error Resume Next
                    If pptApp.Presentations.Count = 0 Then pptApp.Quit
                    On Error GoTo 0
                End If
                Set pptApp = Nothing
                WScript.Quit 1
            End If

            On Error Resume Next
            Set targetPres = pptApp.Presentations.Open(absInputPath, -1, 0, 0)
            If Err.Number <> 0 Or targetPres Is Nothing Then
                WScript.StdErr.WriteLine "Error: Unable to open presentation: " & absInputPath & " (" & Err.Description & ")"
                If Not appWasRunning Then
                    On Error Resume Next
                    If pptApp.Presentations.Count = 0 Then pptApp.Quit
                    On Error GoTo 0
                End If
                Set pptApp = Nothing
                WScript.Quit 1
            End If
            On Error GoTo 0
        End If

        ' Convert presentation
        Dim singleYaml
        On Error Resume Next
        singleYaml = ProcessPresentation(targetPres)
        If Err.Number <> 0 Then
            WScript.StdErr.WriteLine "Error: Failed to extract presentation content (" & Err.Description & ")"
            exitCode = 1
        Else
            If isOutputSpecified Then
                EnsureParentFolderExists fso, outputArg
                WriteUtf8File outputArg, singleYaml
            Else
                SafeStdOutWriteLine targetPres.Name
                SafeStdOutWrite singleYaml
            End If
        End If
        On Error GoTo 0

        If Not wasAlreadyOpen Then
            On Error Resume Next
            targetPres.Saved = True
            targetPres.Close
            On Error GoTo 0
        End If
        Set targetPres = Nothing
    End If

    ' 4. Clean up PowerPoint COM Application
    If Not appWasRunning Then
        On Error Resume Next
        If pptApp.Presentations.Count = 0 Then
            pptApp.Quit
        End If
        On Error GoTo 0
    End If
    Set pptApp = Nothing

    WScript.Quit exitCode
End Sub

Main
