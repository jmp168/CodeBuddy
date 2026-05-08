Option Explicit

'=======================
' 模块：清除模板数据
'=======================

Public Sub 清除标准凭证模板_第4行及以后()
    On Error GoTo EH

    Dim wb As Workbook
    Dim ws As Worksheet

    Set wb = 获取业务工作簿()

    If Not 工作表存在(wb, WBS_SHT_TEMPLATE) Then
        MsgBox "未找到工作表：" & WBS_SHT_TEMPLATE, vbExclamation
        Exit Sub
    End If

    Set ws = wb.Worksheets(WBS_SHT_TEMPLATE)

    Dim lastRow As Long
    lastRow = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    If lastRow < 4 Then lastRow = 4

    With ws.Range("A4:Y" & lastRow)
        .ClearContents
        .Interior.Pattern = xlNone
        .Font.ColorIndex = xlAutomatic
    End With

    MsgBox "已清除“标准凭证模板”第4行及以后行的数据，并还原填充色与字体颜色。", vbInformation
    Exit Sub

EH:
    MsgBox "清除失败: " & Err.Number & " - " & Err.Description, vbCritical
End Sub
