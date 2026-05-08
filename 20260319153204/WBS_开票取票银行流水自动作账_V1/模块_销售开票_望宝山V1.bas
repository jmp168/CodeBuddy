Option Explicit

'=======================
' 模块：销售开票（开票）
'=======================

Public Sub 仅处理销售发票凭证_V1()
    On Error GoTo EH

    Dim wb As Workbook
    Set wb = 获取业务工作簿()

    If Not 工作表存在(wb, WBS_SHT_TEMPLATE) Then 初始化工作簿_V1

    Application.ScreenUpdating = False

    处理销售凭证 wb
    填充币种列 wb
    匹配客户辅助核算 wb
    匹配部门辅助核算 wb
    应用销售会计科目规则 wb
    销售开票_执行41修正 wb
    标准凭证模板_标记浅黄色行 wb

    Application.ScreenUpdating = True
    MsgBox "销售发票凭证处理完成", vbInformation
    Exit Sub

EH:
    Application.ScreenUpdating = True
    MsgBox "销售发票处理失败: " & Err.Number & " - " & Err.Description, vbCritical
End Sub

Private Sub 处理销售凭证(wb As Workbook)
    Dim cn As Object
    Set cn = 打开Access连接(WBS_PATH_ACCDB)

    清空工作表 wb, WBS_SHT_REG
    清空工作表 wb, WBS_SHT_BASE
    清空工作表 wb, WBS_SHT_SUM

    Dim maxYM As Variant
    Dim maxYMText As String

    maxYM = 取SQL单值(cn, "SELECT Max([开票年月]) FROM [采点发票统计-开]")
    If IsNull(maxYM) Or Len(Trim(CStr(maxYM))) = 0 Then GoTo CLEANUP
    maxYMText = Replace(Trim(CStr(maxYM)), "'", "''")

    SQL加载到表 cn, "SELECT * FROM [采点发票统计-开] WHERE CStr([开票年月])='" & maxYMText & "' ORDER BY [开票采点], [发票唯一识别码]", wb.Worksheets(WBS_SHT_REG), False

    SQL加载到表 cn, _
        "SELECT d.*, r.[开票采点] " & _
        "FROM [开具发票-信息汇总] AS d " & _
        "INNER JOIN [采点发票统计-开] AS r ON CStr(d.[发票唯一识别码])=CStr(r.[发票唯一识别码]) " & _
        "WHERE CStr(r.[开票年月])='" & maxYMText & "' " & _
        "ORDER BY r.[开票采点], d.[开票日期], d.[发票唯一识别码]", wb.Worksheets(WBS_SHT_SUM), False

    SQL加载到表 cn, _
        "SELECT d.[发票唯一识别码], d.[购买方名称], d.[开票日期], " & _
        "Sum(Val(Replace(Replace(Replace(CStr(IIf(IsNull(d.[金额]),0,d.[金额])),',',''),'(', '-'),')',''))) AS [金额], " & _
        "Sum(Val(Replace(Replace(Replace(CStr(IIf(IsNull(d.[税额]),0,d.[税额])),',',''),'(', '-'),')',''))) AS [税额], " & _
        "Sum(Val(Replace(Replace(Replace(CStr(IIf(IsNull(d.[价税合计]),0,d.[价税合计])),',',''),'(', '-'),')',''))) AS [价税合计], " & _
        "Max(r.[开票采点]) AS [开票采点] " & _
        "FROM [开具发票-信息汇总] AS d " & _
        "INNER JOIN [采点发票统计-开] AS r ON CStr(d.[发票唯一识别码])=CStr(r.[发票唯一识别码]) " & _
        "WHERE CStr(r.[开票年月])='" & maxYMText & "' " & _
        "GROUP BY d.[发票唯一识别码], d.[购买方名称], d.[开票日期] " & _
        "ORDER BY Max(r.[开票采点]), d.[开票日期], d.[发票唯一识别码]", wb.Worksheets(WBS_SHT_BASE), False

    生成销售_按发票循环 wb

CLEANUP:
    On Error Resume Next
    cn.Close
    Set cn = Nothing
End Sub

Private Sub 生成销售_按发票循环(wb As Workbook)
    Dim wsBase As Worksheet, wsSum As Worksheet
    Dim mapBase As Object, mapSum As Object
    Dim lastBase As Long, lastSum As Long
    Dim rBase As Long, rSum As Long, nr As Long

    Set wsBase = wb.Worksheets(WBS_SHT_BASE)
    Set wsSum = wb.Worksheets(WBS_SHT_SUM)
    Set mapBase = 表头映射(wsBase, 1)
    Set mapSum = 表头映射(wsSum, 1)

    lastBase = wsBase.Cells(wsBase.Rows.Count, 1).End(xlUp).Row
    lastSum = wsSum.Cells(wsSum.Rows.Count, 1).End(xlUp).Row
    If lastBase < 2 Then Exit Sub

    For rBase = 2 To lastBase
        Dim invCode As String, buyer As String, dept As String
        Dim invDate As Date, amtTotal As Double, taxAmt As Double
        Dim descText As String, hasDetail As Boolean

        invCode = CStr(按表头取值(wsBase, rBase, mapBase, "发票唯一识别码"))
        buyer = CStr(按表头取值(wsBase, rBase, mapBase, "购买方名称"))
        dept = CStr(按表头取值(wsBase, rBase, mapBase, "开票采点"))
        invDate = 标准化日期(按表头取值(wsBase, rBase, mapBase, "开票日期"))

        amtTotal = 0#
        taxAmt = 0#
        hasDetail = False

        If lastSum >= 2 Then
            For rSum = 2 To lastSum
                If CStr(按表头取值(wsSum, rSum, mapSum, "发票唯一识别码")) = invCode Then
                    Dim amtStat As Double, lineTaxStat As Double, lineTaxIncStat As Double
                    amtStat = 转金额(按表头取值(wsSum, rSum, mapSum, "金额"))
                    lineTaxStat = 转金额(按表头取值(wsSum, rSum, mapSum, "税额"))
                    lineTaxIncStat = 转金额(按表头取值(wsSum, rSum, mapSum, "价税合计"))
                    If lineTaxIncStat = 0 And (amtStat <> 0 Or lineTaxStat <> 0) Then lineTaxIncStat = amtStat + lineTaxStat

                    amtTotal = amtTotal + lineTaxIncStat
                    taxAmt = taxAmt + lineTaxStat
                    hasDetail = True
                End If
            Next rSum
        End If

        If Not hasDetail Then
            amtTotal = 转金额(按表头取值(wsBase, rBase, mapBase, "价税合计"))
            taxAmt = 转金额(按表头取值(wsBase, rBase, mapBase, "税额"))
        End If

        nr = 取凭证下一行(wb)
        descText = dept & "-" & invCode & "-" & Format(invDate, "yyyy-mm-dd") & "-应收" & buyer & "货款"
        写凭证行 wb, nr, 月末日期(invDate), "记", descText, "112201", "单位", amtTotal, 0, True, dept, dept, buyer

        If hasDetail Then
            For rSum = 2 To lastSum
                If CStr(按表头取值(wsSum, rSum, mapSum, "发票唯一识别码")) = invCode Then
                    Dim goods As String, qty As String, amt As Double
                    goods = CStr(按表头取值(wsSum, rSum, mapSum, "货物或应税劳务名称"))
                    qty = CStr(按表头取值(wsSum, rSum, mapSum, "数量"))
                    amt = 转金额(按表头取值(wsSum, rSum, mapSum, "金额"))

                    nr = 取凭证下一行(wb)
                    descText = dept & "-" & invCode & "-" & Format(invDate, "yyyy-mm-dd") & "-向" & buyer & "销售" & qty & "单位" & goods & "收入"
                    写凭证行 wb, nr, 月末日期(invDate), "记", descText, "", "", 0, amt, False, dept, dept, "", False
                End If
            Next rSum
        Else
            nr = 取凭证下一行(wb)
            descText = dept & "-" & invCode & "-" & Format(invDate, "yyyy-mm-dd") & "-向" & buyer & "销售收入"
            写凭证行 wb, nr, 月末日期(invDate), "记", descText, "", "", 0, amtTotal - taxAmt, False, dept, dept, "", False
        End If

        If taxAmt <> 0 Then
            nr = 取凭证下一行(wb)
            descText = dept & "-" & invCode & "-" & Format(invDate, "yyyy-mm-dd") & "-向" & buyer & "销项税额"
            写凭证行 wb, nr, 月末日期(invDate), "记", descText, "22210101", "销项税额", 0, taxAmt, False, dept, dept, "", False
        End If
    Next rBase
End Sub



Private Sub 生成销售_收入(wb As Workbook)
    Dim ws As Worksheet, map As Object
    Dim lastRow As Long, r As Long

    Set ws = wb.Worksheets(WBS_SHT_SUM)
    Set map = 表头映射(ws, 1)

    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow < 2 Then Exit Sub

    For r = 2 To lastRow
        Dim invCode As String, buyer As String, dept As String, goods As String
        Dim qty As String, invDate As Date, amt As Double, descText As String, nr As Long

        invCode = CStr(按表头取值(ws, r, map, "发票唯一识别码"))
        buyer = CStr(按表头取值(ws, r, map, "购买方名称"))
        dept = CStr(按表头取值(ws, r, map, "开票采点"))
        goods = CStr(按表头取值(ws, r, map, "货物或应税劳务名称"))
        qty = CStr(按表头取值(ws, r, map, "数量"))
        invDate = 标准化日期(按表头取值(ws, r, map, "开票日期"))
        amt = 转金额(按表头取值(ws, r, map, "金额"))

        descText = dept & "-" & invCode & "-" & Format(invDate, "yyyy-mm-dd") & "-向" & buyer & "销售" & qty & "单位" & goods & "收入"

        nr = 取凭证下一行(wb)
        写凭证行 wb, nr, 月末日期(invDate), "记", descText, "", "", 0, amt, False, dept, dept, "", False
    Next r
End Sub

Private Sub 生成销售_销项税额(wb As Workbook)
    Dim ws As Worksheet, map As Object
    Dim lastRow As Long, r As Long

    Set ws = wb.Worksheets(WBS_SHT_BASE)
    Set map = 表头映射(ws, 1)

    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow < 2 Then Exit Sub

    For r = 2 To lastRow
        Dim invCode As String, buyer As String, dept As String
        Dim invDate As Date, taxAmt As Double, descText As String, nr As Long

        invCode = CStr(按表头取值(ws, r, map, "发票唯一识别码"))
        buyer = CStr(按表头取值(ws, r, map, "购买方名称"))
        dept = CStr(按表头取值(ws, r, map, "开票采点"))
        invDate = 标准化日期(按表头取值(ws, r, map, "开票日期"))
        taxAmt = 转金额(按表头取值(ws, r, map, "税额"))

        If taxAmt <> 0 Then
            descText = dept & "-" & invCode & "-" & Format(invDate, "yyyy-mm-dd") & "-向" & buyer & "销项税额"
            nr = 取凭证下一行(wb)
            写凭证行 wb, nr, 月末日期(invDate), "记", descText, "22210101", "销项税额", 0, taxAmt, False, dept, dept, "", False
        End If
    Next r
End Sub

Private Sub 销售开票_执行41修正(wb As Workbook)
    If Not 工作表存在(wb, WBS_SHT_TEMPLATE) Then Exit Sub

    Dim wsTpl As Worksheet
    Dim lastRow As Long, r As Long
    Dim wVal As String, gVal As String

    Set wsTpl = wb.Worksheets(WBS_SHT_TEMPLATE)
    lastRow = wsTpl.Cells(wsTpl.Rows.Count, "F").End(xlUp).Row
    If lastRow < 4 Then Exit Sub

    For r = 4 To lastRow
        wVal = CStr(wsTpl.Cells(r, "W").Value)
        gVal = Trim$(CStr(wsTpl.Cells(r, "G").Value))

        If InStr(1, wVal, "合顺", vbTextCompare) > 0 Then
            If gVal = "220201" Or gVal = "112201" Or gVal = "224102" Then
                wsTpl.Cells(r, "W").Value = "合顺"
                wsTpl.Cells(r, "V").Value = "BM002"
            End If
        End If
    Next r
End Sub

