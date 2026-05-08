'Attribute VB_Name = "模块_辅助工具_税费V1_1"
Option Explicit

Public Function SFJT_获取业务工作簿() As Workbook
    Dim wb As Workbook

    If Not ActiveWorkbook Is Nothing Then
        If UCase$(ActiveWorkbook.Name) <> SFJT_PERSONAL_WB Then
            Set SFJT_获取业务工作簿 = ActiveWorkbook
            Exit Function
        End If
    End If

    For Each wb In Application.Workbooks
        If UCase$(wb.Name) <> SFJT_PERSONAL_WB Then
            Set SFJT_获取业务工作簿 = wb
            Exit Function
        End If
    Next wb

    Err.Raise 1001, , "未找到业务工作簿，请先激活目标Excel文件。"
End Function

Public Function SFJT_工作表存在(ByVal wb As Workbook, ByVal sheetName As String) As Boolean
    On Error Resume Next
    SFJT_工作表存在 = Not wb.Worksheets(sheetName) Is Nothing
    On Error GoTo 0
End Function

Public Function SFJT_获取工作表(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = wb.Worksheets(sheetName)
    On Error GoTo 0
    If Not ws Is Nothing Then
        Set SFJT_获取工作表 = ws
        Exit Function
    End If

    For Each ws In wb.Worksheets
        If StrComp(Trim$(ws.Name), Trim$(sheetName), vbTextCompare) = 0 Then
            Set SFJT_获取工作表 = ws
            Exit Function
        End If
    Next ws
End Function

Public Function SFJT_获取指定或首个工作表(ByVal wb As Workbook, Optional ByVal sheetName As String = "", Optional ByVal allowFirstSheet As Boolean = False, Optional ByVal fileTitle As String = "") As Worksheet
    Dim ws As Worksheet
    Dim allNames As String

    If Trim$(sheetName) <> "" Then
        Set ws = SFJT_获取工作表(wb, sheetName)
        If Not ws Is Nothing Then
            Set SFJT_获取指定或首个工作表 = ws
            Exit Function
        End If
    End If

    If allowFirstSheet Or wb.Worksheets.Count = 1 Then
        Set SFJT_获取指定或首个工作表 = wb.Worksheets(1)
        Exit Function
    End If

    For Each ws In wb.Worksheets
        allNames = allNames & IIf(allNames = "", "", "、") & ws.Name
    Next ws

    If fileTitle = "" Then fileTitle = wb.Name
    If Trim$(sheetName) = "" Then
        Err.Raise 1003, , "工作簿“" & fileTitle & "”未找到可用工作表。现有工作表：" & allNames
    Else
        Err.Raise 1003, , "工作簿“" & fileTitle & "”未找到工作表“" & sheetName & "”。现有工作表：" & allNames
    End If
End Function

Public Sub SFJT_重建工作表(ByVal wb As Workbook, ByVal sheetName As String)

    Application.DisplayAlerts = False
    If SFJT_工作表存在(wb, sheetName) Then wb.Worksheets(sheetName).Delete
    wb.Worksheets.Add After:=wb.Worksheets(wb.Worksheets.Count)
    ActiveSheet.Name = sheetName
    Application.DisplayAlerts = True
End Sub

Public Sub SFJT_复制源表到业务簿(ByVal wbTarget As Workbook, ByVal filePath As String, ByVal targetSheetName As String, Optional ByVal sourceSheetName As String = "", Optional ByVal useFirstSheet As Boolean = False)
    Dim wbSrc As Workbook
    Dim wsSrc As Worksheet
    Dim wsNew As Worksheet
    Dim tmpName As String
    Dim errNum As Long
    Dim errMsg As String

    On Error GoTo EH

    If Dir(filePath) = "" Then Err.Raise 53, , "文件不存在：" & filePath

    Set wbSrc = Workbooks.Open(Filename:=filePath, ReadOnly:=True, UpdateLinks:=0, IgnoreReadOnlyRecommended:=True, AddToMru:=False)
    Set wsSrc = SFJT_获取指定或首个工作表(wbSrc, sourceSheetName, useFirstSheet, filePath)

    tmpName = "TMP_" & Replace(Replace(targetSheetName, " ", ""), "-", "")

    Application.DisplayAlerts = False
    wsSrc.Copy After:=wbTarget.Worksheets(wbTarget.Worksheets.Count)
    Set wsNew = ActiveSheet
    wsNew.Name = tmpName
    If SFJT_工作表存在(wbTarget, targetSheetName) Then wbTarget.Worksheets(targetSheetName).Delete
    wsNew.Name = targetSheetName

CLEANUP:
    On Error Resume Next
    Application.DisplayAlerts = True
    If Not wbSrc Is Nothing Then wbSrc.Close SaveChanges:=False
    On Error GoTo 0
    If errNum <> 0 Then Err.Raise errNum, , errMsg
    Exit Sub

EH:
    errNum = Err.Number
    errMsg = Err.Description
    Resume CLEANUP
End Sub




Public Sub SFJT_校验文件存在(ByVal filePath As String, ByVal title As String, ByRef missing As String)
    If Dir(filePath) = "" Then missing = missing & vbCrLf & "- " & title & ": " & filePath
End Sub

Public Function SFJT_最后有效行(ByVal ws As Worksheet, Optional ByVal firstCol As Long = 1, Optional ByVal lastCol As Long = 25) As Long
    Dim c As Long
    Dim maxRow As Long

    For c = firstCol To lastCol
        maxRow = Application.Max(maxRow, ws.Cells(ws.Rows.Count, c).End(xlUp).Row)
    Next c

    If maxRow = 0 Then maxRow = 1
    SFJT_最后有效行 = maxRow
End Function

Public Function SFJT_最后有效列_多行(ByVal ws As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long) As Long
    Dim r As Long
    Dim maxCol As Long

    For r = firstRow To lastRow
        maxCol = Application.Max(maxCol, ws.Cells(r, ws.Columns.Count).End(xlToLeft).Column)
    Next r

    If maxCol = 0 Then maxCol = 1
    SFJT_最后有效列_多行 = maxCol
End Function

Public Function SFJT_转金额(ByVal v As Variant) As Double
    If IsError(v) Then Exit Function
    If IsNumeric(v) Then
        SFJT_转金额 = CDbl(v)
    Else
        SFJT_转金额 = Val(Replace(Replace(CStr(v), ",", ""), " ", ""))
    End If
End Function

Public Function SFJT_上月月末(Optional ByVal baseDate As Date = 0) As Date
    If baseDate = 0 Then baseDate = Date
    SFJT_上月月末 = DateSerial(Year(baseDate), Month(baseDate), 0)
End Function

Public Function SFJT_上月20日(Optional ByVal baseDate As Date = 0) As Date
    Dim d As Date
    If baseDate = 0 Then baseDate = Date
    d = DateAdd("m", -1, baseDate)
    SFJT_上月20日 = DateSerial(Year(d), Month(d), 20)
End Function

Public Function SFJT_上月文本(Optional ByVal baseDate As Date = 0) As String
    Dim d As Date
    If baseDate = 0 Then baseDate = Date
    d = DateAdd("m", -1, baseDate)
    SFJT_上月文本 = Year(d) & "年" & Month(d) & "月"
End Function

Public Function SFJT_上两月文本(Optional ByVal baseDate As Date = 0) As String
    Dim d As Date
    If baseDate = 0 Then baseDate = Date
    d = DateAdd("m", -2, baseDate)
    SFJT_上两月文本 = Year(d) & "年" & Month(d) & "月"
End Function

Public Function SFJT_上季度文本(Optional ByVal baseDate As Date = 0) As String
    Dim d As Date
    Dim q As Long
    If baseDate = 0 Then baseDate = Date
    d = DateAdd("q", -1, baseDate)
    q = ((Month(d) - 1) \ 3) + 1
    SFJT_上季度文本 = Year(d) & "年" & "第" & q & "季度"
End Function

Public Function SFJT_取模板下一行(ByVal ws As Worksheet) As Long
    Dim lastRow As Long
    lastRow = SFJT_最后有效行(ws, 1, 25)
    If lastRow < SFJT_TEMPLATE_FIRST_DATA_ROW Then
        SFJT_取模板下一行 = SFJT_TEMPLATE_FIRST_DATA_ROW
    Else
        SFJT_取模板下一行 = lastRow + 1
    End If
End Function

Public Sub SFJT_清空模板第4行及以后(ByVal ws As Worksheet)
    Dim lastRow As Long
    lastRow = SFJT_最后有效行(ws, 1, 25)
    If lastRow >= SFJT_TEMPLATE_FIRST_DATA_ROW Then
        ws.Range("A" & SFJT_TEMPLATE_FIRST_DATA_ROW & ":Y" & lastRow).ClearContents
    End If
End Sub

Public Sub SFJT_写模板行(ByVal ws As Worksheet, ByVal targetRow As Long, ByVal writeVoucherHead As Boolean, ByVal voucherDate As Date, ByVal summary As String, ByVal subjectCode As String, ByVal subjectName As String, ByVal amt As Double, ByVal isDebit As Boolean, Optional ByVal custCode As String = "", Optional ByVal custName As String = "", Optional ByVal deptCode As String = "", Optional ByVal deptName As String = "")
    If writeVoucherHead Then
        ws.Cells(targetRow, "A").Value = Format$(voucherDate, "yyyy-mm-dd")
        ws.Cells(targetRow, "B").Value = "记"
    End If

    ws.Cells(targetRow, "F").Value = summary
    ws.Cells(targetRow, "G").Value = subjectCode
    ws.Cells(targetRow, "H").Value = subjectName
    ws.Cells(targetRow, "L").Value = "RMB"
    ws.Cells(targetRow, "M").Value = "人民币"
    ws.Cells(targetRow, "N").Value = 1
    ws.Cells(targetRow, "O").Value = amt

    If isDebit Then
        ws.Cells(targetRow, "P").Value = amt
        ws.Cells(targetRow, "Q").Value = 0
    Else
        ws.Cells(targetRow, "P").Value = 0
        ws.Cells(targetRow, "Q").Value = amt
    End If

    ws.Cells(targetRow, "R").Value = custCode
    ws.Cells(targetRow, "S").Value = custName
    ws.Cells(targetRow, "V").Value = deptCode
    ws.Cells(targetRow, "W").Value = deptName
End Sub

Public Function SFJT_规范文本(ByVal textValue As String) As String
    Dim s As String

    s = CStr(textValue)
    s = Replace(s, vbCr, "")
    s = Replace(s, vbLf, "")
    s = Replace(s, vbTab, "")
    s = Replace(s, Chr$(160), "")
    s = Replace(s, ChrW$(12288), "")
    s = Replace(s, " ", "")
    SFJT_规范文本 = Trim$(s)
End Function

Public Function SFJT_查找数据行(ByVal ws As Worksheet, ByVal labelText As String, Optional ByVal startRow As Long = 1, Optional ByVal labelCol As String = "A") As Long
    Dim lastRow As Long
    Dim r As Long
    Dim targetText As String
    Dim cellText As String
    Dim fallbackRow As Long
    Dim firstSearchRow As Long
    Dim secondSearchLastRow As Long

    targetText = SFJT_规范文本(labelText)
    If targetText = "" Then Exit Function

    lastRow = SFJT_最后有效行(ws, ws.Columns(labelCol).Column, ws.Columns(labelCol).Column)

    For r = startRow To lastRow
        cellText = SFJT_规范文本(CStr(ws.Cells(r, labelCol).Value))
        If cellText = targetText Then
            SFJT_查找数据行 = r
            Exit Function
        End If
        If fallbackRow = 0 Then
            If cellText <> "" Then
                If InStr(1, cellText, targetText, vbTextCompare) > 0 Or InStr(1, targetText, cellText, vbTextCompare) > 0 Then
                    fallbackRow = r
                End If
            End If
        End If
    Next r

    If fallbackRow > 0 Then
        SFJT_查找数据行 = fallbackRow
        Exit Function
    End If

    If startRow > 1 Then
        firstSearchRow = 1
        secondSearchLastRow = startRow - 1
        For r = firstSearchRow To secondSearchLastRow
            cellText = SFJT_规范文本(CStr(ws.Cells(r, labelCol).Value))
            If cellText = targetText Then
                SFJT_查找数据行 = r
                Exit Function
            End If
            If fallbackRow = 0 Then
                If cellText <> "" Then
                    If InStr(1, cellText, targetText, vbTextCompare) > 0 Or InStr(1, targetText, cellText, vbTextCompare) > 0 Then
                        fallbackRow = r
                    End If
                End If
            End If
        Next r
    End If

    If fallbackRow > 0 Then SFJT_查找数据行 = fallbackRow
End Function

Public Sub SFJT_取税费源起止列(ByVal ws As Worksheet, ByVal headerRow As Long, ByRef firstCol As Long, ByRef lastCol As Long)
    Dim c As Long
    Dim stopCol As Long
    Dim lastHeaderCol As Long

    lastHeaderCol = ws.Cells(headerRow, ws.Columns.Count).End(xlToLeft).Column

    For c = 1 To lastHeaderCol
        If Trim$(CStr(ws.Cells(headerRow, c).Value)) = "公司" Then
            firstCol = c
            Exit For
        End If
    Next c

    For c = firstCol To lastHeaderCol
        If Trim$(CStr(ws.Cells(headerRow, c).Value)) = "合计" Then
            stopCol = c
            Exit For
        End If
    Next c

    If firstCol = 0 Or stopCol = 0 Or stopCol <= firstCol Then
        Err.Raise 1002, , "税费计算表未找到“公司”到“合计”列范围。"
    End If

    lastCol = stopCol - 1
End Sub

Public Function SFJT_按分隔文本转数组(ByVal textValue As String) As Variant
    If Len(Trim$(textValue)) = 0 Then
        SFJT_按分隔文本转数组 = Array()
    Else
        SFJT_按分隔文本转数组 = Split(textValue, "|")
    End If
End Function

Public Sub SFJT_复制行到模板(ByVal wsSrc As Worksheet, ByVal srcRow As Long, ByVal wsTpl As Worksheet, ByVal targetRow As Long)
    wsSrc.Range("A" & srcRow & ":Y" & srcRow).Copy Destination:=wsTpl.Range("A" & targetRow)
End Sub

Public Function SFJT_字符串包含任一(ByVal textValue As String, ByVal pipeValues As String) As Boolean
    Dim arr As Variant
    Dim i As Long

    arr = Split(pipeValues, "|")
    For i = LBound(arr) To UBound(arr)
        If InStr(1, textValue, CStr(arr(i)), vbTextCompare) > 0 Then
            SFJT_字符串包含任一 = True
            Exit Function
        End If
    Next i
End Function

Public Function SFJT_字符串等于任一(ByVal textValue As String, ByVal pipeValues As String) As Boolean
    Dim arr As Variant
    Dim i As Long

    arr = Split(pipeValues, "|")
    For i = LBound(arr) To UBound(arr)
        If Trim$(textValue) = Trim$(CStr(arr(i))) Then
            SFJT_字符串等于任一 = True
            Exit Function
        End If
    Next i
End Function

Public Sub SFJT_整理标准凭证模板(ByVal ws As Worksheet)
    Dim r As Long
    Dim rNext As Long
    Dim lastRow As Long
    Dim oVal As Variant
    Dim rVal As String
    Dim fVal As String
    Dim vVal As String
    Dim wVal As String

    ' ── 第一遍：处理2/3/4，以及删除非凭证头的O=0/空行 ──
    lastRow = SFJT_最后有效行(ws, 1, 25)
    For r = lastRow To SFJT_TEMPLATE_FIRST_DATA_ROW Step -1
        ' 1、O列为空或为0且非凭证头行，直接删除
        oVal = ws.Cells(r, "O").Value
        If Trim$(CStr(oVal)) = "" Or SFJT_转金额(oVal) = 0 Then
            If Trim$(CStr(ws.Cells(r, "B").Value)) <> "记" Then
                ws.Rows(r).Delete
            End If
            GoTo PASS1_NEXT
        End If

        ' 2、R列不为空且W列包含"合顺"，V改"BM002"，W改"合顺"
        rVal = Trim$(CStr(ws.Cells(r, "R").Value))
        wVal = Trim$(CStr(ws.Cells(r, "W").Value))
        If rVal <> "" And InStr(1, wVal, "合顺", vbTextCompare) > 0 Then
            ws.Cells(r, "V").Value = "BM002"
            ws.Cells(r, "W").Value = "合顺"
            GoTo PASS1_NEXT
        End If

        ' 3、R列为空且W列等于"合顺左德亮"，V改"BM004"，W改"合顺左德亮2"
        rVal = Trim$(CStr(ws.Cells(r, "R").Value))
        wVal = Trim$(CStr(ws.Cells(r, "W").Value))
        If rVal = "" And wVal = "合顺左德亮" Then
            ws.Cells(r, "V").Value = "BM004"
            ws.Cells(r, "W").Value = "合顺左德亮2"
            GoTo PASS1_NEXT
        End If

        ' 4、W列等于"左德亮总和"的行删除
        wVal = Trim$(CStr(ws.Cells(r, "W").Value))
        If wVal = "左德亮总和" Then
            ws.Rows(r).Delete
            GoTo PASS1_NEXT
        End If

        ' 5、F列含"内部往来抵销"且R列等于"KH0887"或等于""且V列等于"BM025"的行删除
        fVal = Trim$(CStr(ws.Cells(r, "F").Value))
        vVal = Trim$(CStr(ws.Cells(r, "V").Value))
        Dim rVal2 As String
        rVal2 = Trim$(CStr(ws.Cells(r, "R").Value))
        If InStr(1, fVal, "内部往来抵销", vbTextCompare) > 0 And (rVal2 = "KH0887" Or rVal2 = "") And vVal = "BM025" Then
            ws.Rows(r).Delete
        End If

PASS1_NEXT:
    Next r

    ' ── 第二遍（从上往下）：凭证头O=0时，将日期和"记"下移到该凭证第一个O非0的行 ──
    lastRow = SFJT_最后有效行(ws, 1, 25)
    For r = SFJT_TEMPLATE_FIRST_DATA_ROW To lastRow
        If Trim$(CStr(ws.Cells(r, "B").Value)) = "记" Then
            oVal = ws.Cells(r, "O").Value
            If Trim$(CStr(oVal)) = "" Or SFJT_转金额(oVal) = 0 Then
                ' 向下找同一凭证内第一个O非0的行（遇到下一个"记"行停止）
                rNext = 0
                Dim rr As Long
                For rr = r + 1 To lastRow
                    If Trim$(CStr(ws.Cells(rr, "B").Value)) = "记" Then Exit For
                    If SFJT_转金额(ws.Cells(rr, "O").Value) <> 0 Then
                        rNext = rr
                        Exit For
                    End If
                Next rr
                If rNext > 0 Then
                    ' 找到O非0的目标行：将日期和"记"移入目标行
                    ws.Cells(rNext, "A").Value = ws.Cells(r, "A").Value
                    ws.Cells(rNext, "B").Value = "记"
                    ws.Cells(r, "A").ClearContents
                    ws.Cells(r, "B").ClearContents
                End If
                ' 无论是否找到目标行，头行都删除
                ' rNext>0：日期/"记"已移走，头行无用
                ' rNext=0：整个凭证全O=0，头行也无用，直接删除
                ws.Rows(r).Delete
                lastRow = lastRow - 1
                r = r - 1  ' 删行后行号上移，补偿循环步进
            End If
        End If
    Next r

    ' ── 第三遍（从下往上）：清除残余的O=0/空 且 非凭证头行 的行 ──
    lastRow = SFJT_最后有效行(ws, 1, 25)
    For r = lastRow To SFJT_TEMPLATE_FIRST_DATA_ROW Step -1
        oVal = ws.Cells(r, "O").Value
        If Trim$(CStr(oVal)) = "" Or SFJT_转金额(oVal) = 0 Then
            If Trim$(CStr(ws.Cells(r, "B").Value)) <> "记" Then
                ws.Rows(r).Delete
            End If
        End If
    Next r

    ' ── 格式化：第4行起设置列对齐与数字格式 ──
    lastRow = SFJT_最后有效行(ws, 1, 25)
    If lastRow >= SFJT_TEMPLATE_FIRST_DATA_ROW Then
        Dim dataRange As Range
        Dim colIdx As Long
        Dim allCols As String
        Dim opqCols As String

        ' A列：日期格式"YYYY-MM-DD"靠左
        With ws.Range("A" & SFJT_TEMPLATE_FIRST_DATA_ROW & ":A" & lastRow)
            .HorizontalAlignment = xlLeft
            .NumberFormat = "YYYY-MM-DD"
        End With

        ' C列：整数靠右
        With ws.Range("C" & SFJT_TEMPLATE_FIRST_DATA_ROW & ":C" & lastRow)
            .HorizontalAlignment = xlRight
            .NumberFormat = "0"
        End With

        ' O、P、Q列：小数靠右（保留两位小数）
        With ws.Range("O" & SFJT_TEMPLATE_FIRST_DATA_ROW & ":Q" & lastRow)
            .HorizontalAlignment = xlRight
            .NumberFormat = "#,##0.00"
        End With

        ' 其余列（B、D-N、R-Y）：文本靠左
        Dim textCols As Variant
        Dim ci As Integer
        textCols = Array(2, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 18, 19, 20, 21, 22, 23, 25)
        For ci = LBound(textCols) To UBound(textCols)
            With ws.Range(ws.Cells(SFJT_TEMPLATE_FIRST_DATA_ROW, textCols(ci)), ws.Cells(lastRow, textCols(ci)))
                .HorizontalAlignment = xlLeft
                .NumberFormat = "@"
            End With
        Next ci
    End If
End Sub
