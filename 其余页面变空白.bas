Attribute VB_Name = "其余页面变空白"
Option Explicit

Private Const DIALOG_TITLE As String = "其余页面变空白"
Private Const COPY_ERROR As Long = vbObjectError + 520

Public Sub 其余页面变空白()
    Dim source As Document, outputPath As String, pageSpec As String
    On Error GoTo Failed
    If Application.Documents.Count = 0 Then Reject "请先打开一个 Word 文档。"
    Set source = ActiveDocument
    If source.Path = "" Or InStr(1, source.FullName, "://", vbTextCompare) > 0 Then
        Reject "请先打开一个已保存在本机的 Word 文档。"
    End If

    pageSpec = ReadPageSpec()
    If Len(pageSpec) = 0 Then Exit Sub
    outputPath = NextNumberedPath(source)
    If BuildPageCopy(source, pageSpec, outputPath, True) Then
        MsgBox "Word 副本已保存到：" & vbCrLf & outputPath, vbInformation, DIALOG_TITLE
    End If
    Exit Sub
Failed:
    If Err.Number = COPY_ERROR Then
        MsgBox "未生成副本。" & vbCrLf & Err.Description, vbExclamation, DIALOG_TITLE
    Else
        MsgBox "未生成副本。Word 运行宏时出错（错误代码：" & CStr(Err.Number) & "）。", _
               vbExclamation, DIALOG_TITLE
    End If
End Sub

Private Function NextNumberedPath(ByVal source As Document) As String
    Dim extensionAt As Long, serial As Long, prefix As String, candidate As String
    extensionAt = InStrRev(source.Name, ".")
    If extensionAt = 0 Then extensionAt = Len(source.Name) + 1
    prefix = source.Path & Application.PathSeparator & _
             Left$(source.Name, extensionAt - 1) & "_其余页面留白_"
    serial = 1
    Do
        candidate = prefix & Format$(serial, "00") & ".docx"
        If Not OutputPathExists(candidate) Then
            NextNumberedPath = candidate
            Exit Function
        End If
        serial = serial + 1
    Loop
End Function

Private Function OutputPathExists(ByVal path As String) As Boolean
    OutputPathExists = (Len(Dir$(path, vbReadOnly Or vbHidden Or vbSystem Or vbDirectory Or vbArchive)) > 0)
End Function

Private Function ReadPageSpec() As String
    Dim entry As String, entries As String, more As Boolean, prompt As String
    prompt = "从第一页数起，封面也计入。" & vbCrLf & _
             "输入要保留的单页或区间，如 3 或 3,5-8,12。" & vbCrLf & _
             "支持逗号、顿号、分号。要分批输入，在末尾加 +。"
    Do
        entry = InputBox(prompt, DIALOG_TITLE)
        If Len(entry) = 0 Then Exit Function
        If Len(entry) >= 254 Then Reject "本批输入过长，请用较短的列表分批输入。"
        entry = Trim$(entry)
        more = (Right$(entry, 1) = "+" Or Right$(entry, 1) = "＋")
        If more Then entry = Trim$(Left$(entry, Len(entry) - 1))
        If Len(entry) = 0 Then Reject "请输入页号或页范围，例如 3 或 3,5-8,12。"
        If Len(entries) > 0 Then entries = entries & ","
        entries = entries & entry
        prompt = "继续输入要保留的页号或区间。" & vbCrLf & _
                 "还要继续时，在本批末尾加 +。"
    Loop While more
    ReadPageSpec = entries
End Function

Private Sub ParsePageSpec(ByVal pageSpec As String, ByVal total As Long, _
                          ByRef keepPage() As Boolean, ByRef keptCount As Long)
    Dim delimiter As Variant, item As Variant, parts As Object, pattern As Object
    Dim first As Long, last As Long, page As Long, label As String
    For Each delimiter In Array("，", "、", ";", "；")
        pageSpec = Replace(pageSpec, CStr(delimiter), ",")
    Next delimiter
    For Each delimiter In Array("－", "–", "—", "~", "～", ChrW(&H2212))
        pageSpec = Replace(pageSpec, CStr(delimiter), "-")
    Next delimiter
    pageSpec = Replace(pageSpec, ChrW(&H3000), " ")

    ReDim keepPage(1 To total)
    Set pattern = CreateObject("VBScript.RegExp")
    pattern.Pattern = "^\s*([0-9]+)(\s*-\s*([0-9]+))?\s*$"
    For Each item In Split(pageSpec, ",")
        label = Trim$(CStr(item))
        If Not pattern.Test(label) Then
            If Len(label) = 0 Then Reject "页列表中有空项，请检查分隔符前后是否缺少页号。"
            Reject "无法识别页号或区间「" & Left$(label, 60) & "」。请输入类似 3 或 5-8 的项目。"
        End If
        Set parts = pattern.Execute(label)(0).SubMatches
        first = ParsePageNumber(CStr(parts(0)), total)
        last = first
        If Len(CStr(parts(2))) > 0 Then last = ParsePageNumber(CStr(parts(2)), total)
        If last < first Then Reject "区间「" & label & "」的起始页大于结束页。"
        For page = first To last
            If Not keepPage(page) Then
                keepPage(page) = True
                keptCount = keptCount + 1
            End If
        Next page
    Next item
    If keptCount = 0 Then Reject "请至少输入一个要保留的页号。"
End Sub

Private Function ParsePageNumber(ByVal digits As String, ByVal total As Long) As Long
    Dim number As Double
    If Len(digits) <= 10 Then number = Val(digits)
    If number < 1 Or number > total Then
        Reject "页号「" & Left$(digits, 60) & "」超出范围。本文件共有 " & CStr(total) & " 页。"
    End If
    ParsePageNumber = CLng(number)
End Function

Public Function BuildPageCopy(ByVal source As Document, ByVal pageSpec As String, _
                              ByVal outputPath As String, _
                              Optional ByVal confirm As Boolean = False) As Boolean
    BuildPageCopy = BuildPageCopyAttempt(source, pageSpec, outputPath, confirm, 0, 0)
End Function

Private Function BuildPageCopyAttempt(ByVal source As Document, ByVal pageSpec As String, _
                                      ByVal outputPath As String, ByVal confirm As Boolean, _
                                      ByVal splitFirst As Long, ByVal splitLast As Long, _
                                      Optional ByVal xmlOnlyPage As Long = 0) As Boolean
    Dim result As Document, sourceWindow As Window, oldView As Long
    Dim sourceStarts() As Long, sourceNumbers() As Long
    Dim resultStarts() As Long, resultNumbers() As Long
    Dim count As Long, resultCount As Long, page As Long, nextPage As Long
    Dim keepPage() As Boolean, copyBody() As Boolean, keptCount As Long, message As String
    Dim sectionIndex As Long, lastInBlock As Long, keep As Boolean, nextKeep As Boolean
    Dim outputSources() As Long, outputPageRanges() As String, blockStart As Boolean
    Dim outputPageStarts() As Long, detail As String
    Dim affectedFirst As Long, affectedLast As Long, affectedPageCount As Long
    Dim sourceSection As Section, outputSection As Section, payload As Range
    Dim sourcePage As Range, checkPage As Range
    Dim sourceText As String, resultText As String
    Dim oldUpdating As Boolean, restoreView As Boolean, repairedTail As Boolean
    Dim errNumber As Long, reason As String, phase As String, suffixError As String
    Dim suffixErrorNumber As Long, xmlRetryStarted As Boolean
    oldUpdating = Application.ScreenUpdating
    On Error GoTo Failed
    If LCase$(Right$(outputPath, 5)) <> ".docx" Or InStr(1, outputPath, "://") > 0 Then
        Reject "请选择本机的 .docx 输出路径。"
    End If
    If StrComp(source.FullName, outputPath, vbTextCompare) = 0 Or OutputPathExists(outputPath) Then
        Reject "同名副本已存在。请先重命名已有副本，或使用尚未占用的文件名。"
    End If
    Set sourceWindow = source.ActiveWindow
    oldView = sourceWindow.View.Type
    restoreView = True
    sourceWindow.View.Type = wdPrintView
    Application.ScreenUpdating = False
    ReadPages source, sourceStarts, sourceNumbers, count
    CheckSectionBoundaries source, sourceStarts, count
    ParsePageSpec pageSpec, count, keepPage, keptCount
    If confirm Then
        message = "保留 " & CStr(keptCount) & " 页正文，其余 " & CStr(count - keptCount) & " 页正文留白。"
        If Len(pageSpec) <= 160 Then message = message & vbCrLf & "输入的页号和区间：" & pageSpec
        If MsgBox(message & vbCrLf & "是否生成 Word 副本？", _
                  vbOKCancel + vbQuestion, DIALOG_TITLE) <> vbOK Then
            sourceWindow.View.Type = oldView
            Application.ScreenUpdating = oldUpdating
            Exit Function
        End If
    End If

    Set result = Application.Documents.Add(NewTemplate:=False, Visible:=True)
    result.ActiveWindow.View.Type = wdPrintView
    If result.Content.End <> 1 Or result.Sections.Count <> 1 Or result.Shapes.Count <> 0 Then
        Reject "Word 的默认模板未能创建空白文档。"
    End If
    result.SetCompatibilityMode source.CompatibilityMode
    CopyDocumentStyles source, result
    result.TrackRevisions = False
    ReDim outputSources(1 To count)
    ReDim outputPageRanges(1 To count)
    ReDim outputPageStarts(1 To count)
    ReDim copyBody(1 To count)
    For page = 1 To count
        If keepPage(page) Then
            copyBody(page) = Not IsExplicitBlankPage(source, sourceStarts(page), sourceStarts(page + 1))
        End If
    Next page
    page = 1
    Do While page <= count
        keep = copyBody(page)
        Set sourceSection = source.Range(sourceStarts(page), sourceStarts(page) + 1).Sections(1)
        lastInBlock = page
        Do While lastInBlock < count
            nextPage = lastInBlock + 1
            nextKeep = copyBody(nextPage)
            If keep <> nextKeep Then Exit Do
            If sourceNumbers(nextPage) <> sourceNumbers(lastInBlock) + 1 Then Exit Do
            sectionIndex = source.Range(sourceStarts(nextPage), sourceStarts(nextPage) + 1).Sections(1).Index
            If sectionIndex <> sourceSection.Index Then Exit Do
            If nextPage > splitFirst And nextPage <= splitLast Then
                If IsSafePageSplit(source, sourceStarts(nextPage)) Then Exit Do
            End If
            lastInBlock = nextPage
        Loop

        If page > 1 Then
            result.Range(result.Content.End - 1, result.Content.End - 1).InsertBreak wdSectionBreakNextPage
        End If
        Set outputSection = result.Sections(result.Sections.Count)
        blockStart = (sourceStarts(page) = sourceSection.Range.Start)
        outputSources(outputSection.Index) = sourceSection.Index
        outputPageStarts(outputSection.Index) = page
        outputPageRanges(outputSection.Index) = CStr(page)
        If lastInBlock <> page Then outputPageRanges(outputSection.Index) = CStr(page) & "-" & CStr(lastInBlock)
        CopyPageSetup sourceSection, outputSection, blockStart
        SetPageNumbering sourceSection, outputSection, blockStart, sourceNumbers(page)

        If keep Then
            Set payload = source.Range(sourceStarts(page), sourceStarts(lastInBlock + 1))
            If payload.Sections.Count > 1 Then
                If payload.End < payload.Start + 1 Then Reject "所选保留范围为空。"
                If source.Range(payload.End - 1, payload.End).Text <> Chr$(12) Then
                    Reject "保留页面的正文中有分节符。"
                End If
            End If
            TrimTrailingBreaks payload
            If payload.End = payload.Start Then
                AddBlankPages result, lastInBlock - page + 1
            Else
                CheckRetainedContent source, payload, page, lastInBlock
                phase = "复制物理页 " & outputPageRanges(outputSection.Index) & " 的正文"
                CopyRetainedBlock result, payload, page = xmlOnlyPage And lastInBlock = page
                If result.Sections.Count <> outputSection.Index Then
                    Reject "复制保留正文时带入了分节符。"
                End If
            End If
        Else
            AddBlankPages result, lastInBlock - page + 1
        End If
        page = lastInBlock + 1
    Loop

    phase = "将副本正文中的域和超链接转为显示内容"
    RemoveBodyCarryover result
    phase = "复制或核对页眉页脚"
    CopyHeadersAndFooters source, result, outputSources, outputPageRanges
RecheckOutput:
    phase = "重新分页并核对页数"
    ReadPages result, resultStarts, resultNumbers, resultCount
    If count <> resultCount Then
        detail = FirstBlockPageCountDifference(result, outputPageStarts, outputPageRanges, count, resultCount, _
                                               affectedFirst, affectedLast, affectedPageCount)
        If splitFirst = 0 And resultCount < count And affectedFirst > 0 And affectedLast > affectedFirst Then
            If copyBody(affectedFirst) And affectedPageCount < affectedLast - affectedFirst + 1 Then
                If HasSafePageSplit(source, sourceStarts, affectedFirst, affectedLast) Then
                    result.Close wdDoNotSaveChanges
                    Set result = Nothing
                    sourceWindow.View.Type = oldView
                    Application.ScreenUpdating = oldUpdating
                    BuildPageCopyAttempt = BuildPageCopyAttempt(source, pageSpec, outputPath, False, _
                                                               affectedFirst, affectedLast)
                    Exit Function
                End If
            End If
        End If
        Reject "Word 重新排版后，总页数由 " & CStr(count) & " 页变成了 " & CStr(resultCount) & " 页。" & detail
    End If
    If repairedTail Or xmlOnlyPage > 0 Then
        detail = FirstBlockPageCountDifference(result, outputPageStarts, outputPageRanges, count, resultCount, _
                                               affectedFirst, affectedLast, affectedPageCount)
        If Len(detail) > 0 Then Reject "重新核对时发现副本的分段页数发生了变化。" & detail
    End If
    For page = 1 To count
        phase = "核对物理第 " & CStr(page) & " 页"
        If sourceNumbers(page) <> resultNumbers(page) Then
            Reject "第 " & CStr(page) & " 张纸显示的页码发生了变化。"
        End If
        Set checkPage = result.Range(resultStarts(page), resultStarts(page + 1))
        If keepPage(page) Then
            Set sourcePage = source.Range(sourceStarts(page), sourceStarts(page + 1))
            sourceText = ComparableText(sourcePage)
            resultText = ComparableText(checkPage)
            If Len(sourceText) = 0 Then resultText = Replace(resultText, ChrW(&H200B), "")
            If sourceText <> resultText Then
                suffixError = ""
                If xmlOnlyPage = 0 And Not repairedTail And splitFirst > 0 And _
                   page >= splitFirst And page <= splitLast Then
                    If TryRemoveBodySuffix(checkPage, sourceText, resultText, suffixError, suffixErrorNumber) Then
                        repairedTail = True
                        GoTo RecheckOutput
                    End If
                    If suffixErrorNumber = 5904 And _
                       IsPlannedSinglePage(outputPageStarts, result.Sections.Count, count, page) Then
                        result.Close wdDoNotSaveChanges
                        Set result = Nothing
                        sourceWindow.View.Type = oldView
                        Application.ScreenUpdating = oldUpdating
                        xmlRetryStarted = True
                        BuildPageCopyAttempt = BuildPageCopyAttempt(source, pageSpec, outputPath, False, _
                                                                    splitFirst, splitLast, page)
                        Exit Function
                    End If
                End If
                detail = BodyMismatchDetails(source, result, sourceStarts, resultStarts, keepPage, count, _
                                             page, sourcePage, sourceText, resultText)
                Reject "原文物理第 " & CStr(page) & " 页的保留文字校验不一致。" & detail & suffixError
            End If
            If sourcePage.InlineShapes.Count <> checkPage.InlineShapes.Count Or _
               sourcePage.Tables.Count <> checkPage.Tables.Count Then
                Reject "原文第 " & CStr(page) & " 张纸上的表格或嵌入型图片换了页。"
            End If
        Else
            If Len(Replace(ComparableText(checkPage), ChrW(&H200B), "")) <> 0 Or _
               checkPage.InlineShapes.Count <> 0 Then
                Reject "应留白的页面中仍有正文内容。"
            End If
        End If
    Next page
    Dim shape As Shape
    For Each shape In result.Shapes
        page = shape.Anchor.Information(wdActiveEndPageNumber)
        If Not keepPage(page) Then
            Reject "有绘图对象的锚点移到了应留白的页面。"
        End If
    Next shape
    If OutputPathExists(outputPath) Then Reject "输出路径已被占用。"
    phase = "保存已校验的副本"
    result.SaveAs2 FileName:=outputPath, FileFormat:=wdFormatXMLDocument, AddToRecentFiles:=False
    BuildPageCopyAttempt = True
    sourceWindow.View.Type = oldView
    Application.ScreenUpdating = oldUpdating
    Exit Function
Failed:
    errNumber = Err.Number
    reason = Err.Description
    If errNumber <> COPY_ERROR Then
        reason = "Word 无法完成本地操作（错误代码：" & CStr(errNumber) & "）。"
        If Len(phase) > 0 Then reason = reason & vbCrLf & "失败环节为" & phase & "。"
    End If
    On Error Resume Next
    If Not result Is Nothing Then result.Close wdDoNotSaveChanges
    If restoreView Then sourceWindow.View.Type = oldView
    Application.ScreenUpdating = oldUpdating
    On Error GoTo 0
    If xmlRetryStarted Then reason = reason & suffixError
    If splitFirst > 0 And Not xmlRetryStarted Then
        reason = "原文档物理页 " & CStr(splitFirst) & "-" & CStr(splitLast) & _
                 " 按原页边界重建后仍未通过校验。" & vbCrLf & reason
    End If
    If xmlOnlyPage > 0 Then
        reason = "物理第 " & CStr(xmlOnlyPage) & " 页改用 Word 的 XML 格式重建后，仍未通过校验。" & vbCrLf & reason
    End If
    Err.Raise COPY_ERROR, DIALOG_TITLE, reason
End Function

Private Sub CopyDocumentStyles(ByVal source As Document, ByVal result As Document)
    Dim files As Object, scratch As String, fontsPath As String, colorsPath As String
    Dim errorNumber As Long
    On Error GoTo Failed
    If Len(source.Path) > 0 Then result.CopyStylesFromTemplate source.FullName

    ' Style definitions may refer to a document's theme fonts and colors.
    Set files = CreateObject("Scripting.FileSystemObject")
    scratch = files.BuildPath(files.GetSpecialFolder(2), files.GetTempName)
    fontsPath = scratch & "-fonts.xml"
    colorsPath = scratch & "-colors.xml"
    source.DocumentTheme.ThemeFontScheme.Save fontsPath
    result.DocumentTheme.ThemeFontScheme.Load fontsPath
    source.DocumentTheme.ThemeColorScheme.Save colorsPath
    result.DocumentTheme.ThemeColorScheme.Load colorsPath
    files.DeleteFile fontsPath
    files.DeleteFile colorsPath
    Exit Sub
Failed:
    errorNumber = Err.Number
    On Error Resume Next
    If Not files Is Nothing Then
        If Len(fontsPath) > 0 Then
            If files.FileExists(fontsPath) Then files.DeleteFile fontsPath
        End If
        If Len(colorsPath) > 0 Then
            If files.FileExists(colorsPath) Then files.DeleteFile colorsPath
        End If
    End If
    On Error GoTo 0
    Reject "无法沿用原文档的样式或主题（错误代码：" & CStr(errorNumber) & "）。"
End Sub

Private Sub CopyRetainedBlock(ByVal result As Document, ByVal payload As Range, ByVal useXml As Boolean)
    Dim body As Range, sourceMark As Range, resultMark As Range, lastParagraph As Paragraph
    Set body = payload.Duplicate
    ' Word already has a final paragraph mark. Reuse it for the source's final paragraph.
    If body.End = body.Document.Content.End Then
        Set lastParagraph = body.Document.Paragraphs.Last
        If lastParagraph.Range.Start >= body.Start Then
            Set sourceMark = body.Document.Range(body.End - 1, body.End)
            body.End = body.End - 1
        End If
    End If
    If body.End > body.Start Then
        If useXml Then
            result.Range(result.Content.End - 1, result.Content.End - 1).InsertXML body.WordOpenXML
        Else
            result.Range(result.Content.End - 1, result.Content.End - 1).FormattedText = body.FormattedText
        End If
    End If
    If Not sourceMark Is Nothing Then
        result.Paragraphs.Last.Style = lastParagraph.Style
        result.Paragraphs.Last.Format = lastParagraph.Format
        Set resultMark = result.Range(result.Content.End - 1, result.Content.End)
        resultMark.Font = sourceMark.Font
    End If
End Sub

Private Sub ReadPages(ByVal doc As Document, ByRef starts() As Long, _
                      ByRef numbers() As Long, ByRef count As Long)
    Dim p As Long, atPage As Range
    doc.Repaginate
    count = doc.ComputeStatistics(wdStatisticPages)
    ReDim starts(1 To count + 1)
    ReDim numbers(1 To count)
    For p = 1 To count
        Set atPage = doc.GoTo(wdGoToPage, wdGoToAbsolute, p)
        atPage.Collapse wdCollapseStart
        If atPage.Information(wdActiveEndPageNumber) <> p Then
            Reject "Word 无法准确定位文档的第 " & CStr(p) & " 张纸。"
        End If
        starts(p) = atPage.Start
        numbers(p) = atPage.Information(wdActiveEndAdjustedPageNumber)
        If numbers(p) < 0 Then Reject "无法读取页码。"
        If p > 1 Then
            If starts(p) <= starts(p - 1) Then Reject "Word 自动插入的空白页没有可编辑的页面边界。"
        End If
    Next p
    starts(count + 1) = doc.Content.End
End Sub

Private Function ComparableText(ByVal selection As Range) As String
    Dim value As String
    selection.TextRetrievalMode.IncludeFieldCodes = False
    selection.TextRetrievalMode.IncludeHiddenText = True
    value = selection.Text
    value = Replace(value, vbCr, "")
    value = Replace(value, Chr$(12), "")
    value = Replace(value, Chr$(7), "")
    value = Replace(value, Chr$(11), "")
    ComparableText = value
End Function

' Preserve a page made blank by a manual break when copying adjacent page blocks.
Private Function IsExplicitBlankPage(ByVal doc As Document, ByVal first As Long, ByVal limit As Long) As Boolean
    Dim marker As Range
    If limit - first <> 1 Then Exit Function
    Set marker = doc.Range(first, limit)
    If marker.Text <> Chr$(12) Then Exit Function
    If marker.Sections.Count <> 1 Or marker.Information(wdWithInTable) Then Exit Function
    IsExplicitBlankPage = (marker.ShapeRange.Count = 0 And marker.InlineShapes.Count = 0 And _
                           marker.Fields.Count = 0 And marker.Revisions.Count = 0 And marker.Comments.Count = 0)
End Function

Private Function FirstBlockPageCountDifference(ByVal doc As Document, ByRef plannedStarts() As Long, _
                                              ByRef labels() As String, ByVal plannedCount As Long, _
                                              ByVal actualCount As Long, ByRef firstAffected As Long, _
                                              ByRef lastAffected As Long, ByRef actualAffected As Long) As String
    Dim block As Long, firstPage As Long, nextPage As Long, plannedNext As Long, totalBlocks As Long
    Dim boundary As Long
    totalBlocks = doc.Sections.Count
    firstPage = 1
    For block = 1 To totalBlocks
        If block < totalBlocks Then
            boundary = doc.Sections(block + 1).Range.Start
            nextPage = doc.Range(boundary, boundary).Information(wdActiveEndPageNumber)
            plannedNext = plannedStarts(block + 1)
        Else
            nextPage = actualCount + 1
            plannedNext = plannedCount + 1
        End If
        If firstPage > 0 And nextPage >= firstPage Then
            If nextPage - firstPage <> plannedNext - plannedStarts(block) Then
                firstAffected = plannedStarts(block)
                lastAffected = plannedNext - 1
                actualAffected = nextPage - firstPage
                FirstBlockPageCountDifference = vbCrLf & "首个页数不一致的页段是原文档物理页 " & labels(block) & _
                    "（原 " & CStr(plannedNext - plannedStarts(block)) & " 页，副本 " & CStr(nextPage - firstPage) & " 页）。"
                Exit Function
            End If
        End If
        firstPage = nextPage
    Next block
End Function

Private Function HasSafePageSplit(ByVal source As Document, ByRef starts() As Long, _
                                   ByVal first As Long, ByVal last As Long) As Boolean
    Dim page As Long
    For page = first + 1 To last
        If IsSafePageSplit(source, starts(page)) Then
            HasSafePageSplit = True
            Exit Function
        End If
    Next page
End Function

Private Function IsSafePageSplit(ByVal source As Document, ByVal position As Long) As Boolean
    Dim atPage As Range
    Set atPage = source.Range(position, position + 1)
    If atPage.Information(wdWithInTable) Then
        ' Do not split an original table midway through its rows.
        If atPage.Tables.Count = 0 Then Exit Function
        If atPage.Tables(1).Range.Start <> position Then Exit Function
    End If
    IsSafePageSplit = True
End Function

Private Function IsPlannedSinglePage(ByRef starts() As Long, ByVal blocks As Long, _
                                     ByVal total As Long, ByVal page As Long) As Boolean
    Dim i As Long, nextStart As Long
    For i = 1 To blocks
        If starts(i) = page Then
            nextStart = total + 1
            If i < blocks Then nextStart = starts(i + 1)
            IsPlannedSinglePage = (nextStart = page + 1)
            Exit Function
        End If
    Next i
End Function

Private Function TryRemoveBodySuffix(ByVal page As Range, ByVal originalText As String, _
                                     ByVal resultText As String, ByRef failure As String, _
                                     ByRef failureNumber As Long) As Boolean
    Dim originalLength As Long, endAt As Long, suffix As String
    Dim lastCharacter As Range, extra As Range, phase As String
    On Error GoTo Blocked
    failureNumber = 0
    originalLength = Len(originalText)
    If originalLength = 0 Or Len(resultText) <= originalLength Then Exit Function
    If StrComp(Left$(resultText, originalLength), originalText, vbBinaryCompare) <> 0 Then Exit Function
    suffix = Mid$(resultText, originalLength + 1)

    ' Match a contiguous literal tail, leaving page and paragraph markers in place.
    phase = "定位多出的页末文字"
    Set lastCharacter = page.Duplicate
    endAt = page.End
    Do While endAt > page.Start
        lastCharacter.SetRange endAt - 1, endAt
        If Len(ComparableText(lastCharacter)) <> 0 Then Exit Do
        endAt = endAt - 1
    Loop
    If endAt - Len(suffix) < page.Start Then Exit Function
    Set extra = page.Duplicate
    extra.SetRange endAt - Len(suffix), endAt
    If StrComp(extra.Text, suffix, vbBinaryCompare) <> 0 Then Exit Function
    phase = "检查页末文字可否单独编辑"
    If extra.Paragraphs.Count <> 1 Or extra.Information(wdWithInTable) Or _
       extra.Tables.Count <> 0 Or extra.Fields.Count <> 0 Or extra.InlineShapes.Count <> 0 Or _
       extra.ShapeRange.Count <> 0 Or extra.ContentControls.Count <> 0 Or extra.Revisions.Count <> 0 Or _
       extra.Comments.Count <> 0 Or extra.Hyperlinks.Count <> 0 Then Exit Function
    If InStr(extra.Text, Chr$(1)) > 0 Then Exit Function
    phase = "删除已核实的页末文字"
    extra.Delete
    TryRemoveBodySuffix = True
    Exit Function
Blocked:
    failureNumber = Err.Number
    failure = vbCrLf & "Word 在" & phase & "时返回错误 " & CStr(Err.Number) & "。"
End Function

Private Function BodyMismatchDetails(ByVal source As Document, ByVal result As Document, _
                                     ByRef sourceStarts() As Long, ByRef resultStarts() As Long, _
                                     ByRef keptPages() As Boolean, ByVal total As Long, ByVal page As Long, _
                                     ByVal sourcePage As Range, ByVal sourceText As String, _
                                     ByVal resultText As String) As String
    Dim firstDiff As Long, lastNeighbor As Long, combinedSource As String, combinedResult As String
    Dim detail As String, limit As Long
    firstDiff = 1
    Do While firstDiff <= Len(sourceText) And firstDiff <= Len(resultText)
        If StrComp(Mid$(sourceText, firstDiff, 1), Mid$(resultText, firstDiff, 1), vbBinaryCompare) <> 0 Then Exit Do
        firstDiff = firstDiff + 1
    Loop
    detail = vbCrLf & "正文字符数（原件 → 副本）" & CStr(Len(sourceText)) & " → " & CStr(Len(resultText)) & _
             "，从第 " & CStr(firstDiff) & " 个字符开始不一致。原页含 " & CStr(sourcePage.Fields.Count) & " 个域。"

    limit = page + 2
    If limit > total Then limit = total
    For lastNeighbor = page + 1 To limit
        If Not keptPages(lastNeighbor) Then Exit For
        combinedSource = ComparableText(source.Range(sourceStarts(page), sourceStarts(lastNeighbor + 1)))
        combinedResult = ComparableText(result.Range(resultStarts(page), resultStarts(lastNeighbor + 1)))
        If StrComp(combinedSource, combinedResult, vbBinaryCompare) = 0 Then
            detail = detail & vbCrLf & "物理页 " & CStr(page) & "-" & CStr(lastNeighbor) & _
                     " 合并比对时正文一致，差异出现在分页位置。"
            Exit For
        End If
    Next lastNeighbor
    If page > 1 Then
        If Not IsSafePageSplit(source, sourceStarts(page)) Then
            detail = detail & vbCrLf & "本页起点位于原文档的跨页表格内。"
        End If
    End If
    If page < total Then
        If Not IsSafePageSplit(source, sourceStarts(page + 1)) Then
            detail = detail & vbCrLf & "本页与下一页的分页位于原文档的跨页表格内。"
        End If
    End If
    BodyMismatchDetails = detail
End Function

Private Sub TrimTrailingBreaks(ByVal payload As Range)
    Dim finalCharacter As String
    Do While payload.End > payload.Start
        finalCharacter = payload.Document.Range(payload.End - 1, payload.End).Text
        If finalCharacter <> Chr$(12) Then Exit Do
        payload.End = payload.End - 1
    Loop
End Sub

' Ignore Word field codes when testing whether the body contains hidden text.
Private Function HasHiddenText(ByVal payload As Range) As Boolean
    Dim probe As Range, allText As String
    Set probe = payload.Duplicate
    With probe.TextRetrievalMode
        .IncludeFieldCodes = False
        .IncludeHiddenText = True
    End With
    allText = probe.Text
    probe.TextRetrievalMode.IncludeHiddenText = False
    HasHiddenText = (StrComp(allText, probe.Text, vbBinaryCompare) <> 0)
End Function

Private Sub CheckRetainedContent(ByVal source As Document, ByVal payload As Range, _
                                 ByVal firstPage As Long, ByVal lastPage As Long)
    Dim f As Field, picture As InlineShape, floating As Shape, pageLabel As String
    pageLabel = "所选页段 " & CStr(firstPage)
    If lastPage <> firstPage Then pageLabel = pageLabel & "-" & CStr(lastPage)
    If payload.Revisions.Count > 0 Then Reject pageLabel & " 含有未处理的修订。"
    If payload.Comments.Count > 0 Then Reject pageLabel & " 含有批注。"
    If HasHiddenText(payload) Then Reject pageLabel & " 含有隐藏文字。"
    If payload.ContentControls.Count > 0 Or payload.Footnotes.Count > 0 Or payload.Endnotes.Count > 0 Then
        Reject "所选页面含有需要单独检查的内容控件、脚注或尾注。"
    End If
    For Each f In payload.Fields
        CheckBodyField f, pageLabel
    Next f
    For Each picture In payload.InlineShapes
        If picture.Type <> wdInlineShapePicture Then Reject "所选页面含有链接图片或嵌入对象。"
    Next picture
    For Each floating In source.Shapes
        If floating.Anchor.Start >= payload.Start And floating.Anchor.Start < payload.End Then
            If floating.Type <> msoPicture Then Reject "所选页面含有图片以外的浮动对象。"
        End If
    Next floating
End Sub

Private Sub CheckBodyField(ByVal item As Field, ByVal pageLabel As String)
    Dim child As Field
    Select Case item.Type
        Case wdFieldRef, wdFieldPageRef, wdFieldSequence, wdFieldPage, wdFieldHyperlink, _
             wdFieldDate, wdFieldTime, wdFieldCreateDate, wdFieldSaveDate, wdFieldPrintDate, _
             wdFieldDocProperty, wdFieldDocVariable, wdFieldTitle, wdFieldSubject, _
             wdFieldNumPages, wdFieldSection, wdFieldSectionPages, wdFieldStyleRef, _
             wdFieldQuote, wdFieldTOC
        Case Else
            Reject pageLabel & " 含有无法安全转换的正文域。" & vbCrLf & BodyFieldLocation(item)
    End Select
    For Each child In item.Code.Fields
        CheckBodyField child, pageLabel
    Next child
    For Each child In item.Result.Fields
        CheckBodyField child, pageLabel
    Next child
End Sub

Private Function BodyFieldLocation(ByVal item As Field) As String
    Dim code As Range, keyword As String, ch As String, i As Long, page As Long
    Set code = item.Code.Duplicate
    If item.Type > 0 Then
        keyword = LTrim$(code.Text)
        For i = 1 To Len(keyword)
            ch = UCase$(Mid$(keyword, i, 1))
            If ch < "A" Or ch > "Z" Or i > 24 Then Exit For
        Next i
        keyword = UCase$(Left$(keyword, i - 1))
    End If
    code.Collapse wdCollapseStart
    page = code.Information(wdActiveEndPageNumber)
    BodyFieldLocation = "域类型 " & CStr(item.Type)
    If Len(keyword) > 0 Then BodyFieldLocation = keyword & "（" & BodyFieldLocation & "）"
    If page > 0 Then BodyFieldLocation = "物理第 " & CStr(page) & " 页，" & BodyFieldLocation
    BodyFieldLocation = BodyFieldLocation & "。"
End Function

Private Sub CopyPageSetup(ByVal source As Section, ByVal target As Section, ByVal startsOriginalSection As Boolean)
    Dim sourceSetup As PageSetup
    Set sourceSetup = source.PageSetup
    With target.PageSetup
        .SectionStart = wdSectionNewPage
        .DifferentFirstPageHeaderFooter = startsOriginalSection And sourceSetup.DifferentFirstPageHeaderFooter
        .OddAndEvenPagesHeaderFooter = sourceSetup.OddAndEvenPagesHeaderFooter
        If sourceSetup.TextColumns.Count <> 1 Or sourceSetup.MirrorMargins Then
            Reject "所选页面所在的节使用了多栏排版或对称页边距。"
        End If
        .Orientation = sourceSetup.Orientation
        .PageWidth = sourceSetup.PageWidth
        .PageHeight = sourceSetup.PageHeight
        .TopMargin = sourceSetup.TopMargin
        .BottomMargin = sourceSetup.BottomMargin
        .LeftMargin = sourceSetup.LeftMargin
        .RightMargin = sourceSetup.RightMargin
        .Gutter = sourceSetup.Gutter
        .GutterPos = sourceSetup.GutterPos
        .HeaderDistance = sourceSetup.HeaderDistance
        .FooterDistance = sourceSetup.FooterDistance
        .VerticalAlignment = sourceSetup.VerticalAlignment
        ' A fresh Word document may have a line grid even when the source has none.
        If .LayoutMode <> sourceSetup.LayoutMode Then .LayoutMode = sourceSetup.LayoutMode
        If .LayoutMode <> wdLayoutModeDefault Then
            If .LinesPage <> sourceSetup.LinesPage Then .LinesPage = sourceSetup.LinesPage
        End If
        If .LayoutMode = wdLayoutModeGrid Or .LayoutMode = wdLayoutModeGenko Then
            If .CharsLine <> sourceSetup.CharsLine Then .CharsLine = sourceSetup.CharsLine
        End If
    End With
End Sub

Private Sub CheckSectionBoundaries(ByVal source As Document, ByRef pageStarts() As Long, ByVal count As Long)
    Dim section As Section, page As Long
    page = 1
    For Each section In source.Sections
        Do While page <= count
            If pageStarts(page) >= section.Range.Start Then Exit Do
            page = page + 1
        Loop
        If page > count Then Reject "无法定位原文档的节边界。"
        If pageStarts(page) <> section.Range.Start Then Reject "原文档在一页中间分节，无法原样保留该页的页眉或页脚。"
    Next section
End Sub

Private Sub SetPageNumbering(ByVal source As Section, ByVal target As Section, _
                            ByVal startsOriginalSection As Boolean, ByVal firstNumber As Long)
    Dim original As PageNumbers, numbers As PageNumbers
    Set original = source.Footers(wdHeaderFooterPrimary).PageNumbers
    If original.IncludeChapterNumber Then Reject "原文档使用依赖章节标题的页码，正文留白后无法可靠保留原页码。"
    Set numbers = target.Footers(wdHeaderFooterPrimary).PageNumbers
    numbers.NumberStyle = original.NumberStyle
    numbers.IncludeChapterNumber = False
    numbers.RestartNumberingAtSection = startsOriginalSection And original.RestartNumberingAtSection
    If numbers.RestartNumberingAtSection Then numbers.StartingNumber = firstNumber
End Sub

Private Sub CopyHeadersAndFooters(ByVal source As Document, ByVal result As Document, _
                                 ByRef outputSources() As Long, ByRef outputPageRanges() As String)
    Dim index As Long, lastSource As Long, sourceSection As Section, targetSection As Section
    Dim kind As Variant, sameSource As Boolean
    result.Repaginate
    For index = 1 To result.Sections.Count
        Set sourceSection = source.Sections(outputSources(index))
        Set targetSection = result.Sections(index)
        sameSource = (sourceSection.Index = lastSource)
        For Each kind In Array(wdHeaderFooterPrimary, wdHeaderFooterFirstPage, wdHeaderFooterEvenPages)
            If HeaderFooterIsActive(targetSection, CLng(kind)) Then
                If Not sameSource Then
                    CopyHeaderFooter sourceSection.Headers(kind), targetSection.Headers(kind), index
                    CopyHeaderFooter sourceSection.Footers(kind), targetSection.Footers(kind), index
                End If
                CheckHeaderFooter sourceSection.Headers(kind), targetSection.Headers(kind), outputPageRanges(index), index
                CheckHeaderFooter sourceSection.Footers(kind), targetSection.Footers(kind), outputPageRanges(index), index
            End If
        Next kind
        lastSource = sourceSection.Index
    Next index
End Sub

Private Function HeaderFooterIsActive(ByVal section As Section, ByVal kind As Long) As Boolean
    Select Case kind
        Case wdHeaderFooterPrimary: HeaderFooterIsActive = True
        Case wdHeaderFooterFirstPage: HeaderFooterIsActive = section.PageSetup.DifferentFirstPageHeaderFooter
        Case wdHeaderFooterEvenPages: HeaderFooterIsActive = section.PageSetup.OddAndEvenPagesHeaderFooter
    End Select
End Function

Private Sub CopyHeaderFooter(ByVal source As HeaderFooter, ByVal target As HeaderFooter, ByVal index As Long)
    Dim field As Field, i As Long
    If index > 1 Then
        If target.LinkToPrevious Then target.LinkToPrevious = False
    End If
    For i = target.Range.ShapeRange.Count To 1 Step -1
        target.Range.ShapeRange(i).Delete
    Next i
    If Not source.Exists Then
        target.Range.Text = ""
        Exit Sub
    End If
    For Each field In source.Range.Fields
        Select Case field.Type
            Case wdFieldPage, wdFieldNumPages
            Case Else: Reject "原第 " & CStr(source.Parent.Index) & " 节的页眉或页脚含有无法可靠保留的域（类型 " & CStr(field.Type) & "）。"
        End Select
    Next field
    target.Range.InsertXML source.Range.WordOpenXML
End Sub

Private Sub CheckHeaderFooter(ByVal original As HeaderFooter, ByVal result As HeaderFooter, _
                              ByVal pageRange As String, ByVal index As Long)
    Dim a As Range, b As Range, originalText As String, resultText As String
    Dim differences As String, label As String, side As String
    If Not original.Exists Then Exit Sub
    Set a = HeaderFooterTextRange(original)
    Set b = HeaderFooterTextRange(result)
    originalText = a.Text
    resultText = b.Text
    If b.Paragraphs.Count = a.Paragraphs.Count + 1 Then
        If StrComp(originalText & vbCr, resultText, vbBinaryCompare) = 0 Then
            If RemoveExtraFinalParagraph(a, result, b) Then
                Set b = HeaderFooterTextRange(result)
                resultText = b.Text
            End If
        End If
    End If
    If StrComp(originalText, resultText, vbBinaryCompare) <> 0 Then
        differences = vbCrLf & "文字或域代码不一致（字符数 " & CStr(Len(originalText)) & " → " & CStr(Len(resultText)) & "）"
    End If
    differences = differences & CountDifference("段落", a.Paragraphs.Count, b.Paragraphs.Count) & _
                  CountDifference("浮动图形", a.ShapeRange.Count, b.ShapeRange.Count) & _
                  CountDifference("行内图片", a.InlineShapes.Count, b.InlineShapes.Count) & _
                  CountDifference("表格", a.Tables.Count, b.Tables.Count) & _
                  CountDifference("域", a.Fields.Count, b.Fields.Count)
    If Len(differences) = 0 Then Exit Sub

    side = IIf(original.IsHeader, "页眉", "页脚")
    Select Case original.Index
        Case wdHeaderFooterPrimary: label = "常规"
        Case wdHeaderFooterFirstPage: label = "首页"
        Case wdHeaderFooterEvenPages: label = "偶数页"
    End Select
    Reject "第 " & CStr(index) & " 个输出页段（物理页 " & pageRange & "）的" & label & side & _
           "未能完整复制。以下为原文档 → 副本的校验结果：" & differences
End Sub

Private Function HeaderFooterTextRange(ByVal item As HeaderFooter) As Range
    Set HeaderFooterTextRange = item.Range
    With HeaderFooterTextRange.TextRetrievalMode
        .IncludeFieldCodes = True
        .IncludeHiddenText = True
    End With
End Function

Private Function RemoveExtraFinalParagraph(ByVal original As Range, ByVal result As HeaderFooter, _
                                           ByVal copied As Range) As Boolean
    Dim extra As Range, markToRemove As Range, sourceMark As Range, resultMark As Range
    Dim sourceParagraph As Paragraph, resultParagraph As Paragraph
    If original.ShapeRange.Count <> copied.ShapeRange.Count Or _
       original.InlineShapes.Count <> copied.InlineShapes.Count Or _
       original.Tables.Count <> copied.Tables.Count Or _
       original.Fields.Count <> copied.Fields.Count Then Exit Function

    Set extra = copied.Paragraphs.Last.Range
    If extra.Text <> vbCr Or extra.ShapeRange.Count <> 0 Or _
       extra.InlineShapes.Count <> 0 Or extra.Fields.Count <> 0 Then Exit Function
    Set markToRemove = extra.Duplicate
    markToRemove.SetRange extra.Start - 1, extra.Start
    If markToRemove.Text <> vbCr Or markToRemove.Information(wdWithInTable) Then Exit Function

    ' Reuse Word's mandatory story terminator for the original final paragraph.
    Set sourceParagraph = original.Paragraphs.Last
    Set sourceMark = sourceParagraph.Range.Duplicate
    sourceMark.Start = sourceMark.End - 1
    markToRemove.Delete
    Set resultParagraph = result.Range.Paragraphs.Last
    If CStr(resultParagraph.Style) <> CStr(sourceParagraph.Style) Then resultParagraph.Style = sourceParagraph.Style
    resultParagraph.Format = sourceParagraph.Format
    Set resultMark = resultParagraph.Range.Duplicate
    resultMark.Start = resultMark.End - 1
    resultMark.Font = sourceMark.Font
    RemoveExtraFinalParagraph = True
End Function

Private Function CountDifference(ByVal label As String, ByVal original As Long, ByVal result As Long) As String
    If original <> result Then
        CountDifference = vbCrLf & label & "数量 " & CStr(original) & " → " & CStr(result)
    End If
End Function

Private Sub AddBlankPages(ByVal doc As Document, ByVal count As Long)
    Dim i As Long, para As Range, start As Long
    For i = 1 To count
        start = doc.Content.End - 1
        ' A zero-width space keeps Word from collapsing the final empty page
        ' of a group into the following next-page section break.
        doc.Range(start, start).InsertAfter ChrW(&H200B) & vbCr
        Set para = doc.Range(start, start + 2)
        para.Style = wdStyleNormal
        With para.ParagraphFormat
            .KeepTogether = False
            .KeepWithNext = False
            .PageBreakBefore = (i > 1)
        End With
    Next i
    doc.Paragraphs.Last.Format.PageBreakBefore = False
End Sub

Private Sub RemoveBodyCarryover(ByVal doc As Document)
    Dim i As Long, floatingCount As Long, inlineCount As Long
    ' Preserve current visible labels and remove links into the original file.
    For i = doc.Fields.Count To 1 Step -1
        FreezeBodyField doc, doc.Fields(i)
    Next i
    If doc.Fields.Count > 0 Then Reject "副本正文仍有未转换的域。" & vbCrLf & BodyFieldLocation(doc.Fields(1))
    floatingCount = doc.Shapes.Count
    inlineCount = doc.InlineShapes.Count
    For i = doc.Hyperlinks.Count To 1 Step -1
        Select Case doc.Hyperlinks(i).Type
            Case msoHyperlinkShape, msoHyperlinkInlineShape
                doc.Hyperlinks(i).Delete
            Case Else
                Reject "副本正文仍含有无法安全转换的超链接。"
        End Select
    Next i
    If floatingCount <> doc.Shapes.Count Or inlineCount <> doc.InlineShapes.Count Or _
       doc.Hyperlinks.Count > 0 Then Reject "副本未能在保留图片的情况下移除超链接。"
    For i = doc.Bookmarks.Count To 1 Step -1
        doc.Bookmarks(i).Delete
    Next i
    doc.RemovePersonalInformation = True
    doc.RemoveDocumentInformation wdRDIDocumentProperties
End Sub

Private Sub FreezeBodyField(ByVal doc As Document, ByVal item As Field)
    Dim i As Long
    For i = item.Result.Fields.Count To 1 Step -1
        FreezeBodyField doc, item.Result.Fields(i)
    Next i
    If item.Type = wdFieldHyperlink Then
        FreezeBodyHyperlink doc, item
    Else
        item.Unlink
    End If
End Sub

Private Sub FreezeBodyHyperlink(ByVal doc As Document, ByVal linkField As Field)
    Dim displayed As Range, piece As Range, linkText As String
    Dim fonts() As Font, styles() As Style
    Dim sourceStart As Long, targetStart As Long, width As Long, offset As Long
    Set displayed = linkField.Result
    sourceStart = displayed.Start
    width = displayed.End - sourceStart
    linkText = displayed.Text
    targetStart = linkField.Code.Start - 1

    ' Word removes hyperlink styling during Unlink, including custom color and underline.
    If width > 0 Then
        ReDim fonts(0 To width - 1)
        ReDim styles(0 To width - 1)
        Set piece = displayed.Duplicate
        For offset = 0 To width - 1
            piece.SetRange sourceStart + offset, sourceStart + offset + 1
            Set fonts(offset) = piece.Font.Duplicate
            Set styles(offset) = piece.Style
        Next offset
    End If

    linkField.Unlink
    If width = 0 Then Exit Sub
    Set piece = doc.Range(targetStart, targetStart + width)
    If StrComp(piece.Text, linkText, vbBinaryCompare) <> 0 Then
        Reject "副本无法完整保留超链接的显示内容。"
    End If

    For offset = 0 To width - 1
        piece.SetRange targetStart + offset, targetStart + offset + 1
        If styles(offset).Type = wdStyleTypeCharacter Then piece.Style = styles(offset)
        piece.Font = fonts(offset)
    Next offset
End Sub

Private Sub Reject(ByVal reason As String)
    Err.Raise COPY_ERROR, DIALOG_TITLE, reason
End Sub
