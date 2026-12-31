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

Function StripControlChars(s)
    If IsNull(s) Or IsEmpty(s) Then
        StripControlChars = ""
        Exit Function
    End If
    Dim strIn, i, ch, code, sb
    strIn = CStr(s)
    strIn = Replace(strIn, Chr(11), vbLf)
    strIn = Replace(strIn, Chr(30), "-")
    strIn = Replace(strIn, Chr(160), " ")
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
        If ch = " " Or ch = vbTab Or ch = vbLf Or ch = vbCr Or ch = Chr(160) Then
            res = Mid(res, 2)
        Else
            Exit Do
        End If
    Loop
    Do While Len(res) > 0
        ch = Right(res, 1)
        If ch = " " Or ch = vbTab Or ch = vbLf Or ch = vbCr Or ch = Chr(160) Then
            res = Left(res, Len(res) - 1)
        Else
            Exit Do
        End If
    Loop
    StripWhitespace = res
End Function

Function CleanPptText(txt)
    If IsNull(txt) Or IsEmpty(txt) Then
        CleanPptText = ""
        Exit Function
    End If
    Dim s
    s = StripControlChars(CStr(txt))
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
    s = StripControlChars(CStr(txt))
    s = Replace(s, Chr(12), "")
    s = Replace(s, Chr(7), "")
    s = Replace(s, Chr(160), " ")
    s = StripWhitespace(s)
    s = Replace(s, Chr(11), "<br>")
    s = Replace(s, vbCrLf, "<br>")
    s = Replace(s, vbCr, "<br>")
    s = Replace(s, vbLf, "<br>")
    s = Replace(s, "|", "\|")
    CleanTableCellText = StripWhitespace(s)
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
    If StripWhitespace(s) = "" Then
        FormatBlockScalar = ""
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
    Dim lEnum, mapped, name, nameLower
    lEnum = 0
    On Error Resume Next
    lEnum = sld.Layout
    On Error GoTo 0

    Select Case lEnum
        Case 1: mapped = "Title Slide"
        Case 2: mapped = "Title and Text"
        Case 3: mapped = "Two Column Text"
        Case 4: mapped = "Table"
        Case 5: mapped = "Text and Chart"
        Case 6: mapped = "Chart and Text"
        Case 7: mapped = "Title and Diagram"
        Case 8: mapped = "Chart"
        Case 9: mapped = "Text and Clip Art"
        Case 10: mapped = "Clip Art and Text"
        Case 11: mapped = "Title Only"
        Case 12: mapped = "Blank"
        Case 15: mapped = "Vertical Title and Text"
        Case 16: mapped = "Title and Content"
        Case 29: mapped = "Two Content"
        Case 32: mapped = "Custom"
        Case 33: mapped = "Section Header"
        Case 34: mapped = "Comparison"
        Case 35: mapped = "Content with Caption"
        Case 36: mapped = "Picture with Caption"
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
        nameLower = LCase(name)
        If InStr(nameLower, "blank") > 0 Then
            GetSlideLayoutName = "Blank"
        ElseIf InStr(nameLower, "title and content") > 0 Then
            GetSlideLayoutName = "Title and Content"
        ElseIf InStr(nameLower, "title slide") > 0 Then
            GetSlideLayoutName = "Title Slide"
        ElseIf InStr(nameLower, "two content") > 0 Then
            GetSlideLayoutName = "Two Content"
        ElseIf InStr(nameLower, "section header") > 0 Then
            GetSlideLayoutName = "Section Header"
        ElseIf InStr(nameLower, "comparison") > 0 Then
            GetSlideLayoutName = "Comparison"
        ElseIf InStr(nameLower, "title only") > 0 Then
            GetSlideLayoutName = "Title Only"
        ElseIf InStr(nameLower, "content with caption") > 0 Then
            GetSlideLayoutName = "Content with Caption"
        ElseIf InStr(nameLower, "picture with caption") > 0 Then
            GetSlideLayoutName = "Picture with Caption"
        Else
            GetSlideLayoutName = name
        End If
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

' ------------------------------------------------------------------------------
' Image & Chart Export Helpers
' ------------------------------------------------------------------------------

Dim g_ExportImages  ' True when [output] is specified (image export enabled)
Dim g_AssetsDir     ' Absolute path of the current assets directory
Dim g_AssetsName    ' Assets directory name (relative to the YAML file directory)
Dim g_SlideNo       ' Current slide index (for file naming)
Dim g_ImgSeq        ' Image sequence within the current slide
g_ExportImages = False
g_AssetsDir = ""
g_AssetsName = ""
g_SlideNo = 0
g_ImgSeq = 0

Function Pad2(n)
    If n < 10 Then
        Pad2 = "0" & CStr(n)
    Else
        Pad2 = CStr(n)
    End If
End Function

' Returns "Picture", "LinkedPicture", "Chart" or "" for a shape.
Function GetImageKind(shp)
    Dim t, ct, hasCh
    GetImageKind = ""
    hasCh = False
    t = 0
    ct = 0
    On Error Resume Next
    If shp.HasChart Then hasCh = True
    Err.Clear
    t = shp.Type
    Err.Clear
    If hasCh Then
        GetImageKind = "Chart"
    ElseIf t = 13 Then
        GetImageKind = "Picture"
    ElseIf t = 11 Then
        GetImageKind = "LinkedPicture"
    ElseIf t = 14 Then
        ct = shp.PlaceholderFormat.ContainedType
        If ct = 13 Then GetImageKind = "Picture"
        If ct = 11 Then GetImageKind = "LinkedPicture"
    End If
    On Error GoTo 0
End Function

' Prepares the assets directory for a YAML output file (stale PNGs removed).
Sub PrepareAssets(yamlPath)
    Dim fso, f, folder
    g_AssetsDir = ""
    g_AssetsName = ""
    If Not g_ExportImages Or yamlPath = "" Then Exit Sub
    Set fso = CreateObject("Scripting.FileSystemObject")
    g_AssetsName = fso.GetBaseName(yamlPath) & ".assets"
    g_AssetsDir = fso.BuildPath(fso.GetParentFolderName(fso.GetAbsolutePathName(yamlPath)), g_AssetsName)
    On Error Resume Next
    If fso.FolderExists(g_AssetsDir) Then
        Set folder = fso.GetFolder(g_AssetsDir)
        For Each f In folder.Files
            If LCase(fso.GetExtensionName(f.Name)) = "png" Then fso.DeleteFile f.Path, True
        Next
    End If
    On Error GoTo 0
End Sub

' Removes the assets directory again if it exists but is empty.
Sub FinishAssets()
    Dim fso, folder
    If g_AssetsDir = "" Then Exit Sub
    Set fso = CreateObject("Scripting.FileSystemObject")
    On Error Resume Next
    If fso.FolderExists(g_AssetsDir) Then
        Set folder = fso.GetFolder(g_AssetsDir)
        If folder.Files.Count = 0 And folder.SubFolders.Count = 0 Then fso.DeleteFolder g_AssetsDir, True
    End If
    On Error GoTo 0
End Sub

' Exports a shape as PNG. Returns True on success; relFile is the YAML-relative path.
Function ExportShapeImage(shp, ByRef relFile, ByRef errMsg)
    Dim fso, fileName, fullPath, desc
    ExportShapeImage = False
    relFile = ""
    errMsg = ""
    g_ImgSeq = g_ImgSeq + 1
    If g_AssetsDir = "" Then
        errMsg = "Assets directory is not available"
        Exit Function
    End If
    Set fso = CreateObject("Scripting.FileSystemObject")
    fileName = "slide" & Pad2(g_SlideNo) & "_" & Pad2(g_ImgSeq) & ".png"
    fullPath = fso.BuildPath(g_AssetsDir, fileName)
    On Error Resume Next
    If Not fso.FolderExists(g_AssetsDir) Then CreateFolderRecursive fso, g_AssetsDir
    If fso.FileExists(fullPath) Then fso.DeleteFile fullPath, True
    Err.Clear
    shp.Export fullPath, 2 ' ppShapeFormatPNG
    If Err.Number <> 0 Then
        desc = Err.Description
        If desc = "" Then desc = "Error " & Err.Number
        errMsg = desc
        Err.Clear
    ElseIf Not fso.FileExists(fullPath) Then
        errMsg = "Export produced no file"
    Else
        relFile = g_AssetsName & "/" & fileName
        ExportShapeImage = True
    End If
    On Error GoTo 0
End Function

' Emits the body of a picture/chart item: chart title text, alt_text,
' coordinates and the image block. ind is the key indentation.
Sub EmitImageItemBody(sb, ind, shp, kind)
    Dim txt, alt, shpL, shpT, shpW, shpH, relFile, errMsg, src
    txt = ""
    alt = ""
    shpL = 0: shpT = 0: shpW = 0: shpH = 0
    If kind = "Chart" Then txt = ExtractPptShapeText(shp)
    On Error Resume Next
    alt = CleanPptText(shp.AlternativeText)
    shpL = shp.Left
    shpT = shp.Top
    shpW = shp.Width
    shpH = shp.Height
    On Error GoTo 0

    If txt <> "" Then
        If InStr(txt, vbLf) > 0 Then
            sb.AppendLine ind & "text: " & FormatBlockScalar(txt, ind & "  ")
        Else
            sb.AppendLine ind & "text: """ & EscapeYamlString(txt) & """"
        End If
    End If
    If alt <> "" Then sb.AppendLine ind & "alt_text: """ & EscapeYamlString(alt) & """"
    sb.AppendLine ind & "left: " & FormatCoord(shpL)
    sb.AppendLine ind & "top: " & FormatCoord(shpT)
    sb.AppendLine ind & "width: " & FormatCoord(shpW)
    sb.AppendLine ind & "height: " & FormatCoord(shpH)

    If g_ExportImages Then
        Dim linkFso, srcLower, linkMissing
        src = ""
        linkMissing = False
        If kind = "LinkedPicture" Then
            On Error Resume Next
            src = shp.LinkFormat.SourceFullName
            On Error GoTo 0
            If src <> "" Then
                srcLower = LCase(src)
                If Left(srcLower, 7) <> "http://" And Left(srcLower, 8) <> "https://" And Left(srcLower, 5) <> "file:" Then
                    Set linkFso = CreateObject("Scripting.FileSystemObject")
                    If Not linkFso.FileExists(src) Then linkMissing = True
                    Set linkFso = Nothing
                End If
            End If
        End If
        sb.AppendLine ind & "image:"
        If linkMissing Then
            g_ImgSeq = g_ImgSeq + 1
            errMsg = "Linked picture source is not accessible: " & src
            sb.AppendLine ind & "  export_error: """ & EscapeYamlString(errMsg) & """"
            WScript.StdErr.WriteLine "Warning: Failed to export image for slide " & g_SlideNo & " shape '" & GetSafeShapeName(shp) & "': " & errMsg
        ElseIf ExportShapeImage(shp, relFile, errMsg) Then
            sb.AppendLine ind & "  file: """ & EscapeYamlString(relFile) & """"
        Else
            sb.AppendLine ind & "  export_error: """ & EscapeYamlString(errMsg) & """"
            WScript.StdErr.WriteLine "Warning: Failed to export image for slide " & g_SlideNo & " shape '" & GetSafeShapeName(shp) & "': " & errMsg
        End If
        If kind = "LinkedPicture" And src <> "" Then
            sb.AppendLine ind & "  link_source: """ & EscapeYamlString(src) & """"
        End If
    End If
End Sub

Function GetSafeShapeName(shp)
    GetSafeShapeName = "Shape"
    On Error Resume Next
    GetSafeShapeName = shp.Name
    On Error GoTo 0
End Function

' Recursively emits pictures/charts nested in a group into sb (list items).
Sub CollectGroupImages(sb, grp, ind)
    Dim n, g, item, kind, itype
    n = 0
    On Error Resume Next
    n = grp.GroupItems.Count
    On Error GoTo 0
    For g = 1 To n
        Set item = Nothing
        On Error Resume Next
        Set item = grp.GroupItems(g)
        On Error GoTo 0
        If Not item Is Nothing Then
            kind = GetImageKind(item)
            If kind <> "" Then
                sb.AppendLine ind & "- name: """ & EscapeYamlString(GetSafeShapeName(item)) & """"
                sb.AppendLine ind & "  type: """ & kind & """"
                EmitImageItemBody sb, ind & "  ", item, kind
            Else
                itype = 0
                On Error Resume Next
                itype = item.Type
                On Error GoTo 0
                If itype = 6 Then CollectGroupImages sb, item, ind
            End If
        End If
    Next
End Sub

Function GetShapeTypeName(shp)
    Dim t, hasSa, hasTbl, hasCh, imgKind
    hasSa = False
    hasTbl = False
    hasCh = False

    On Error Resume Next
    If shp.HasTable Then hasTbl = True
    If shp.HasChart Then hasCh = True
    If shp.HasSmartArt Then hasSa = True
    If shp.Type = 24 Then hasSa = True
    On Error GoTo 0

    If hasTbl Then
        GetShapeTypeName = "Table"
        Exit Function
    End If
    If hasCh Then
        GetShapeTypeName = "Chart"
        Exit Function
    End If
    If hasSa Then
        GetShapeTypeName = "SmartArt"
        Exit Function
    End If

    imgKind = GetImageKind(shp)
    If imgKind = "Picture" Or imgKind = "LinkedPicture" Then
        GetShapeTypeName = imgKind
        Exit Function
    End If

    t = 0
    On Error Resume Next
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
                Case 11 ' ppPlaceholderSmartArt
                    GetShapeTypeName = "SmartArt"
                Case 18 ' ppPlaceholderPicture
                    GetShapeTypeName = "Picture"
                Case 7 ' ppPlaceholderObject
                    If hasTbl Then
                        GetShapeTypeName = "Table"
                    ElseIf hasCh Then
                        GetShapeTypeName = "Chart"
                    ElseIf hasSa Then
                        GetShapeTypeName = "SmartArt"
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
                Case 1, 61: GetShapeTypeName = "Rectangle"
                Case 2, 64: GetShapeTypeName = "Parallelogram"
                Case 3: GetShapeTypeName = "Trapezoid"
                Case 4, 63: GetShapeTypeName = "Diamond"
                Case 5, 62, 69: GetShapeTypeName = "RoundedRectangle"
                Case 7: GetShapeTypeName = "IsoscelesTriangle"
                Case 8: GetShapeTypeName = "RightTriangle"
                Case 9: GetShapeTypeName = "Oval"
                Case 10, 16: GetShapeTypeName = "Hexagon"
                Case 13: GetShapeTypeName = "Can"
                Case 14, 20: GetShapeTypeName = "Cube"
                Case 33: GetShapeTypeName = "RightArrow"
                Case 34: GetShapeTypeName = "LeftArrow"
                Case 35: GetShapeTypeName = "UpArrow"
                Case 36: GetShapeTypeName = "DownArrow"
                Case 55, 179: GetShapeTypeName = "Cloud"
                Case 105: GetShapeTypeName = "RectangularCallout"
                Case 106: GetShapeTypeName = "RoundedRectangularCallout"
                Case 107: GetShapeTypeName = "OvalCallout"
                Case 108: GetShapeTypeName = "CloudCallout"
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
    Dim isConn, shpType
    isConn = 0
    shpType = 0
    On Error Resume Next
    isConn = shp.Connector
    shpType = shp.Type
    On Error GoTo 0

    If isConn <> -1 And shpType <> 9 Then
        IsConnectorShape = False
        Exit Function
    End If

    Dim bConn, eConn
    bConn = 0
    eConn = 0
    On Error Resume Next
    bConn = shp.ConnectorFormat.BeginConnected
    eConn = shp.ConnectorFormat.EndConnected
    On Error GoTo 0

    If bConn = -1 Or eConn = -1 Then
        IsConnectorShape = True
    ElseIf isConn = -1 And shpType <> 9 Then
        IsConnectorShape = True
    Else
        IsConnectorShape = False
    End If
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

    Dim hasSa
    hasSa = False
    If shp.HasSmartArt Then hasSa = True
    If shp.Type = 24 Then hasSa = True
    On Error GoTo 0

    If hasSa Then
        Dim saCount, sai, saNode, saNodeTxt, saTxt, saLevel, saPrefix
        saTxt = ""
        saCount = 0
        On Error Resume Next
        saCount = shp.SmartArt.AllNodes.Count
        If Err.Number <> 0 Then Err.Clear: saCount = 0
        For sai = 1 To saCount
            Set saNode = Nothing
            Set saNode = shp.SmartArt.AllNodes(sai)
            If Not saNode Is Nothing Then
                saNodeTxt = CleanPptText(saNode.TextFrame2.TextRange.Text)
                If saNodeTxt <> "" Then
                    saLevel = 1
                    On Error Resume Next
                    saLevel = saNode.Level
                    On Error GoTo 0
                    If saLevel < 1 Then saLevel = 1
                    saPrefix = String((saLevel - 1) * 2, " ")
                    If saTxt <> "" Then saTxt = saTxt & vbLf
                    saTxt = saTxt & saPrefix & saNodeTxt
                End If
            End If
        Next
        On Error GoTo 0
        ExtractPptShapeText = StripWhitespace(saTxt)
        Exit Function
    End If

    On Error Resume Next
    If shp.HasTextFrame Then
        If shp.TextFrame.HasText Then
            Dim tr, pCount, pIdx, para, pText, bType, indLvl, prefix, minLvl, effLvl
            Set tr = shp.TextFrame.TextRange
            pCount = tr.Paragraphs.Count
            Dim pLines(), pLineCount
            ReDim pLines(pCount * 2)
            pLineCount = 0

            minLvl = 999
            For pIdx = 1 To pCount
                Set para = tr.Paragraphs(pIdx)
                pText = CleanPptText(para.Text)
                If pText <> "" Then
                    indLvl = 1
                    On Error Resume Next
                    indLvl = para.IndentLevel
                    On Error GoTo 0
                    If indLvl < 1 Then indLvl = 1
                    If indLvl < minLvl Then minLvl = indLvl
                End If
            Next
            If minLvl = 999 Or minLvl < 1 Then minLvl = 1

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
                    effLvl = indLvl - minLvl + 1
                    If effLvl < 1 Then effLvl = 1

                    prefix = ""
                    If bType = 1 Then ' ppBulletUnnumbered
                        If StartsWithBullet(pText) Then
                            prefix = String((effLvl - 1) * 2, " ")
                        Else
                            prefix = String((effLvl - 1) * 2, " ") & "- "
                        End If
                    ElseIf bType = 2 Then ' ppBulletNumbered
                        If StartsWithNumber(pText) Then
                            prefix = String((effLvl - 1) * 2, " ")
                        Else
                            Dim bNum
                            bNum = 1
                            On Error Resume Next
                            bNum = para.ParagraphFormat.Bullet.Number
                            On Error GoTo 0
                            prefix = String((effLvl - 1) * 2, " ") & CStr(bNum) & ". "
                        End If
                    Else
                        If effLvl > 1 Then
                            prefix = String((effLvl - 1) * 2, " ")
                        End If
                    End If

                    If InStr(pText, vbLf) > 0 Then
                        Dim subLines, sli, contPrefix
                        subLines = Split(pText, vbLf)
                        contPrefix = String(Len(prefix), " ")
                        For sli = 0 To UBound(subLines)
                            If pLineCount > UBound(pLines) Then
                                ReDim Preserve pLines(UBound(pLines) * 2 + 10)
                            End If
                            If sli = 0 Then
                                pLines(pLineCount) = prefix & subLines(sli)
                            Else
                                pLines(pLineCount) = contPrefix & subLines(sli)
                            End If
                            pLineCount = pLineCount + 1
                        Next
                    Else
                        If pLineCount > UBound(pLines) Then
                            ReDim Preserve pLines(UBound(pLines) * 2 + 10)
                        End If
                        pLines(pLineCount) = prefix & pText
                        pLineCount = pLineCount + 1
                    End If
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

    If res = "" Then
        On Error Resume Next
        If shp.TextFrame2.HasText Then
            res = CleanPptText(shp.TextFrame2.TextRange.Text)
        End If
        On Error GoTo 0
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
    Dim t1, t2, l1, l2, topDiff
    t1 = 0: t2 = 0: l1 = 0: l2 = 0
    On Error Resume Next
    t1 = s1.Top
    t2 = s2.Top
    l1 = s1.Left
    l2 = s2.Left
    On Error GoTo 0
    topDiff = t1 - t2
    If Abs(topDiff) > 5 Then
        If topDiff < 0 Then
            CompareShapes = -1
        Else
            CompareShapes = 1
        End If
    Else
        If l1 < l2 Then
            CompareShapes = -1
        ElseIf l1 > l2 Then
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

Function ProcessPresentation(pres, yamlPath)
    Dim sb
    Set sb = New StringBuilder
    PrepareAssets yamlPath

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

    If title = "" And totalSlides > 0 Then
        title = GetSlideTitle(pres.Slides(1))
    End If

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

    If totalSlides = 0 Then
        sb.AppendLine "slides: []"
        FinishAssets
        ProcessPresentation = sb.ToString()
        Exit Function
    End If

    sb.AppendLine "slides:"

    ' 2. Slides iteration
    Dim sIdx, sld, sldTitle, sldLayout, sldNotes
    Dim shpCount, shp, i
    Dim shapeList(), connList()
    Dim numShapes, numConns
    Dim curShp, shpType, shpText, tblMd
    Dim curConn, beginName, endName, beginArrow, endArrow, dir
    Dim cmtCount, ci, cmt, cmtAuthor, cmtText
    Dim repCount, ri, rep, repAuthor, repText
    Dim shpName, shpL, shpT, shpW, shpH
    Dim imgKind, grpSb, grpImgs

    For sIdx = 1 To totalSlides
        Set sld = pres.Slides(sIdx)
        g_SlideNo = sIdx
        g_ImgSeq = 0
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
                shpName = "Shape"
                shpL = 0: shpT = 0: shpW = 0: shpH = 0
                On Error Resume Next
                shpName = curShp.Name
                shpL = curShp.Left
                shpT = curShp.Top
                shpW = curShp.Width
                shpH = curShp.Height
                On Error GoTo 0

                sb.AppendLine "      - name: """ & EscapeYamlString(shpName) & """"
                sb.AppendLine "        type: """ & EscapeYamlString(shpType) & """"

                imgKind = GetImageKind(curShp)
                If imgKind <> "" Then
                    EmitImageItemBody sb, "        ", curShp, imgKind
                Else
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

                sb.AppendLine "        left: " & FormatCoord(shpL)
                sb.AppendLine "        top: " & FormatCoord(shpT)
                sb.AppendLine "        width: " & FormatCoord(shpW)
                sb.AppendLine "        height: " & FormatCoord(shpH)

                If shpType = "Group" Then
                    Set grpSb = New StringBuilder
                    CollectGroupImages grpSb, curShp, "          "
                    grpImgs = grpSb.ToString()
                    If grpImgs <> "" Then
                        sb.AppendLine "        images:"
                        sb.Append grpImgs
                    End If
                End If
                End If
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

                ' Check threaded replies
                repCount = 0
                On Error Resume Next
                repCount = cmt.Replies.Count
                On Error GoTo 0
                If repCount > 0 Then
                    For ri = 1 To repCount
                        Set rep = cmt.Replies(ri)
                        repAuthor = ""
                        repText = ""
                        On Error Resume Next
                        repAuthor = rep.Author
                        repText = CleanPptText(rep.Text)
                        On Error GoTo 0
                        sb.AppendLine "      - author: """ & EscapeYamlString(repAuthor) & """"
                        If InStr(repText, vbLf) > 0 Then
                            sb.AppendLine "        text: " & FormatBlockScalar(repText, "          ")
                        Else
                            sb.AppendLine "        text: """ & EscapeYamlString(repText) & """"
                        End If
                    Next
                End If
            Next
        End If
    Next

    FinishAssets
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
        If Left(subF.Name, 1) <> "." And Left(subF.Name, 2) <> "~$" And Left(subF.Name, 2) <> ".~" Then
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
    g_ExportImages = isOutputSpecified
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

    On Error Resume Next
    pptApp.DisplayAlerts = 1 ' ppAlertsNone
    pptApp.AutomationSecurity = 3 ' msoAutomationSecurityForceDisable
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
                targetFile = ""
                If isOutputSpecified Then targetFile = fso.BuildPath(outputArg, relPath & ".txt")
                On Error Resume Next
                yamlOutput = ProcessPresentation(pres, targetFile)
                If Err.Number <> 0 Then
                    WScript.StdErr.WriteLine "Error: Failed to process presentation: " & filePath & " (" & Err.Description & ")"
                    Err.Clear
                    exitCode = 1
                Else
                    If isOutputSpecified Then
                        EnsureParentFolderExists fso, targetFile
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
        singleYaml = ProcessPresentation(targetPres, outputArg)
        If Err.Number <> 0 Then
            WScript.StdErr.WriteLine "Error: Failed to extract presentation content (" & Err.Description & ")"
            exitCode = 1
        Else
            If isOutputSpecified Then
                EnsureParentFolderExists fso, outputArg
                WriteUtf8File outputArg, singleYaml
                If Err.Number <> 0 Then
                    WScript.StdErr.WriteLine "Error: Failed to write output file: " & outputArg & " (" & Err.Description & ")"
                    Err.Clear
                    exitCode = 1
                End If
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
