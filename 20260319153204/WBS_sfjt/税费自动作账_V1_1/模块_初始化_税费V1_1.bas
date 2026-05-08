'Attribute VB_Name = "模块_初始化_税费V1_1"
Option Explicit

Public Sub SFJT_初始化税费系统_V1_1()
    On Error GoTo EH

    Dim wb As Workbook
    Dim oldDisplayAlerts As Boolean
    Dim oldScreenUpdating As Boolean

    Set wb = SFJT_获取业务工作簿()
    SFJT_校验初始化源文件

    oldDisplayAlerts = Application.DisplayAlerts
    oldScreenUpdating = Application.ScreenUpdating
    Application.DisplayAlerts = False
    Application.ScreenUpdating = False

    SFJT_复制源表到业务簿 wb, SFJT_PATH_TEMPLATE, SFJT_SHT_TEMPLATE, SFJT_SRC_SHT_TEMPLATE
    SFJT_复制源表到业务簿 wb, SFJT_PATH_TAX_HEADER, SFJT_SHT_TAX_HEADER, SFJT_SRC_SHT_TAX_HEADER
    SFJT_复制源表到业务簿 wb, SFJT_PATH_SOCIAL, SFJT_SHT_SOCIAL, SFJT_SRC_SHT_SOCIAL
    SFJT_复制源表到业务簿 wb, SFJT_PATH_SAFETY, SFJT_SHT_SAFETY, SFJT_SRC_SHT_SAFETY
    SFJT_复制源表到业务簿 wb, SFJT_PATH_HOUSING, SFJT_SHT_HOUSING, , True

    SFJT_填充税费表头 wb

SAFE_EXIT:
    Application.DisplayAlerts = oldDisplayAlerts
    Application.ScreenUpdating = oldScreenUpdating
    Exit Sub

EH:
    MsgBox "税费系统初始化失败: " & Err.Number & " - " & Err.Description, vbCritical
    Resume SAFE_EXIT
End Sub

Private Sub SFJT_校验初始化源文件()
    Dim missing As String

    SFJT_校验文件存在 SFJT_PATH_TEMPLATE, "标准凭证模板", missing
    SFJT_校验文件存在 SFJT_PATH_TAX_HEADER, "税费表头", missing
    SFJT_校验文件存在 SFJT_PATH_SOCIAL, "社保", missing
    SFJT_校验文件存在 SFJT_PATH_SAFETY, "安全生产经费", missing
    SFJT_校验文件存在 SFJT_PATH_HOUSING, "公积金", missing
    SFJT_校验文件存在 SFJT_PATH_TAX_CURR, "税费当月", missing
    SFJT_校验文件存在 SFJT_PATH_TAX_PREV, "税费上月", missing

    If missing <> "" Then
        Err.Raise 53, , "初始化依赖文件不存在，请先确认路径：" & missing
    End If
End Sub

Private Sub SFJT_填充税费表头(ByVal wb As Workbook)
    Dim wsHeader As Worksheet
    Dim wbCurr As Workbook, wbPrev As Workbook
    Dim wsCurr As Worksheet, wsPrev As Worksheet
    Dim currFirstCol As Long, currLastCol As Long
    Dim prevFirstCol As Long, prevLastCol As Long
    Dim currNames As Variant, prevNames As Variant
    Dim currRows As Variant, prevRows As Variant
    Dim r As Long, c As Long
    Dim targetRow As Long
    Dim sumAmt As Double
    Dim errNum As Long
    Dim errMsg As String

    On Error GoTo EH

    Set wsHeader = wb.Worksheets(SFJT_SHT_TAX_HEADER)
    wsHeader.Range("A7:ZZ200").ClearContents

    currRows = Array(25, 47, 51, 56, 60, 61, 62, 63, 64, 69, 73, 76, 77, 78, 79, 80)
    prevRows = Array(59, 60, 61, 62, 63, 64, 69, 73, 78, 79, 80)
    currNames = SFJT_按分隔文本转数组(SFJT_CURR_TAX_NAMES)
    prevNames = SFJT_按分隔文本转数组(SFJT_PREV_TAX_NAMES)

    Set wbCurr = Workbooks.Open(Filename:=SFJT_PATH_TAX_CURR, ReadOnly:=True, UpdateLinks:=0, IgnoreReadOnlyRecommended:=True, AddToMru:=False)
    Set wbPrev = Workbooks.Open(Filename:=SFJT_PATH_TAX_PREV, ReadOnly:=True, UpdateLinks:=0, IgnoreReadOnlyRecommended:=True, AddToMru:=False)
    Set wsCurr = SFJT_获取指定或首个工作表(wbCurr, SFJT_SRC_SHT_TAX, False, SFJT_PATH_TAX_CURR)
    Set wsPrev = SFJT_获取指定或首个工作表(wbPrev, SFJT_SRC_SHT_TAX, False, SFJT_PATH_TAX_PREV)

    SFJT_取税费源起止列 wsCurr, SFJT_TAX_SOURCE_HEADER_ROW, currFirstCol, currLastCol
    SFJT_取税费源起止列 wsPrev, SFJT_TAX_SOURCE_HEADER_ROW, prevFirstCol, prevLastCol

    targetRow = SFJT_TAX_HEADER_FIRST_NAME_ROW
    For r = LBound(currRows) To UBound(currRows)
        wsHeader.Cells(targetRow, "A").Value = currNames(r)
        For c = currFirstCol To currLastCol
            wsHeader.Cells(targetRow, SFJT_TAX_HEADER_FIRST_DATA_COL + c - currFirstCol).Value = wsCurr.Cells(currRows(r), c).Value
        Next c
        targetRow = targetRow + 1
    Next r

    wsHeader.Cells(targetRow, "A").Value = "上月代缴税费合计"
    For c = prevFirstCol To prevLastCol
        sumAmt = 0
        For r = LBound(prevRows) To UBound(prevRows)
            sumAmt = sumAmt + SFJT_转金额(wsPrev.Cells(prevRows(r), c).Value)
        Next r
        wsHeader.Cells(targetRow, SFJT_TAX_HEADER_FIRST_DATA_COL + c - prevFirstCol).Value = sumAmt
    Next c
    targetRow = targetRow + 1

    ' 4、在A列最后追加"收到洗车费发票"和"采矿权收益推销"
    wsHeader.Cells(targetRow, "A").Value = "收到洗车费发票"
    targetRow = targetRow + 1
    wsHeader.Cells(targetRow, "A").Value = "采矿权收益推销"

CLEANUP:
    On Error Resume Next
    If Not wbCurr Is Nothing Then wbCurr.Close SaveChanges:=False
    If Not wbPrev Is Nothing Then wbPrev.Close SaveChanges:=False
    On Error GoTo 0
    If errNum <> 0 Then Err.Raise errNum, , errMsg
    Exit Sub

EH:
    errNum = Err.Number
    errMsg = Err.Description
    Resume CLEANUP
End Sub


