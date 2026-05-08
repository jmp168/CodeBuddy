Option Explicit

'=======================
' 模块：采购取票（取票）
'=======================

Public Sub 仅处理采购发票凭证_V1()
    On Error GoTo EH

    Dim wb As Workbook
    Set wb = 获取业务工作簿()

    If Not 工作表存在(wb, WBS_SHT_TEMPLATE) Then 初始化工作簿_V1

    Application.ScreenUpdating = False

    Dim startRow As Long
    startRow = 取凭证下一行(wb)

    处理采购凭证 wb
    填充币种列 wb
    匹配客户辅助核算 wb
    匹配部门辅助核算 wb
    匹配职员辅助核算 wb
    采购取票_自动填写会计科目 wb, startRow
    采购取票_执行41修正 wb
    标准凭证模板_标记浅黄色行 wb

    Application.ScreenUpdating = True
    MsgBox "采购发票凭证处理完成", vbInformation
    Exit Sub

EH:
    Application.ScreenUpdating = True
    MsgBox "采购发票处理失败: " & Err.Number & " - " & Err.Description, vbCritical
End Sub

Private Sub 处理采购凭证(wb As Workbook)
    Dim cn As Object
    Set cn = 打开Access连接(WBS_PATH_ACCDB)

    清空工作表 wb, WBS_SHT_REG
    清空工作表 wb, WBS_SHT_BASE
    清空工作表 wb, WBS_SHT_SUM

    Dim maxYM As Variant
    Dim maxYMText As String

    maxYM = 取SQL单值(cn, "SELECT Max([取票年月]) FROM [采点发票统计-取]")
    If IsNull(maxYM) Or Len(Trim(CStr(maxYM))) = 0 Then GoTo CLEANUP
    maxYMText = Replace(Trim(CStr(maxYM)), "'", "''")

    SQL加载到表 cn, "SELECT * FROM [采点发票统计-取] WHERE CStr([取票年月])='" & maxYMText & "' ORDER BY [取票采点], [发票唯一识别码]", wb.Worksheets(WBS_SHT_REG), False
    排序发票登记簿 wb.Worksheets(WBS_SHT_REG)

    SQL加载到表 cn, _
        "SELECT d.*, r.[取票采点] " & _
        "FROM [取得发票-信息汇总] AS d " & _
        "INNER JOIN [采点发票统计-取] AS r ON CStr(d.[发票唯一识别码])=CStr(r.[发票唯一识别码]) " & _
        "WHERE CStr(r.[取票年月])='" & maxYMText & "' " & _
        "ORDER BY r.[取票采点], d.[开票日期], d.[发票唯一识别码]", wb.Worksheets(WBS_SHT_SUM), False

    SQL加载到表 cn, _
        "SELECT d.[发票唯一识别码], d.[销方名称], d.[开票日期], " & _
        "Sum(Val(Replace(Replace(Replace(CStr(IIf(IsNull(d.[金额]),0,d.[金额])),',',''),'(', '-'),')',''))) AS [金额], " & _
        "Sum(Val(Replace(Replace(Replace(CStr(IIf(IsNull(d.[税额]),0,d.[税额])),',',''),'(', '-'),')',''))) AS [税额], " & _
        "Sum(Val(Replace(Replace(Replace(CStr(IIf(IsNull(d.[价税合计]),0,d.[价税合计])),',',''),'(', '-'),')',''))) AS [价税合计], " & _
        "Max(d.[发票票种]) AS [发票票种], Max(r.[取票采点]) AS [取票采点] " & _
        "FROM [取得发票-信息汇总] AS d " & _
        "INNER JOIN [采点发票统计-取] AS r ON CStr(d.[发票唯一识别码])=CStr(r.[发票唯一识别码]) " & _
        "WHERE CStr(r.[取票年月])='" & maxYMText & "' " & _
        "GROUP BY d.[发票唯一识别码], d.[销方名称], d.[开票日期] " & _
        "ORDER BY Max(r.[取票采点]), d.[开票日期], d.[发票唯一识别码]", wb.Worksheets(WBS_SHT_BASE), False

    生成采购_按发票循环 wb

CLEANUP:
    On Error Resume Next
    cn.Close
    Set cn = Nothing
End Sub

Private Sub 排序发票登记簿(wsReg As Worksheet)
    Dim lastRow As Long, lastCol As Long
    Dim cDept As Long, cTime As Long, cUser As Long

    lastRow = wsReg.Cells(wsReg.Rows.Count, 1).End(xlUp).Row
    If lastRow < 2 Then Exit Sub

    lastCol = wsReg.Cells(1, wsReg.Columns.Count).End(xlToLeft).Column
    If lastCol < 1 Then Exit Sub

    cDept = 查找表头列(wsReg, 1, Array("取票采点"))
    cTime = 查找表头列(wsReg, 1, Array("报销时间"))
    cUser = 查找表头列(wsReg, 1, Array("报销人"))
    If cDept = 0 Or cTime = 0 Or cUser = 0 Then Exit Sub

    wsReg.Range(wsReg.Cells(1, 1), wsReg.Cells(lastRow, lastCol)).Sort _
        Key1:=wsReg.Cells(1, cDept), Order1:=xlAscending, _
        Key2:=wsReg.Cells(1, cTime), Order2:=xlAscending, _
        Key3:=wsReg.Cells(1, cUser), Order3:=xlAscending, _
        Header:=xlYes
End Sub

Private Sub 生成采购_按发票循环(wb As Workbook)
    Dim wsBase As Worksheet, wsSum As Worksheet, wsReg As Worksheet, wsTpl As Worksheet
    Dim mapBase As Object, mapSum As Object, mapReg As Object
    Dim mapInvUser As Object, mapInvYM As Object
    Dim lastBase As Long, lastSum As Long, lastReg As Long
    Dim rBase As Long, rSum As Long, rReg As Long, nr As Long

    Set wsBase = wb.Worksheets(WBS_SHT_BASE)
    Set wsSum = wb.Worksheets(WBS_SHT_SUM)
    Set wsReg = wb.Worksheets(WBS_SHT_REG)
    Set wsTpl = wb.Worksheets(WBS_SHT_TEMPLATE)
    Set mapBase = 表头映射(wsBase, 1)
    Set mapSum = 表头映射(wsSum, 1)
    Set mapReg = 表头映射(wsReg, 1)

    Set mapInvUser = CreateObject("Scripting.Dictionary")
    Set mapInvYM = CreateObject("Scripting.Dictionary")

    lastBase = wsBase.Cells(wsBase.Rows.Count, 1).End(xlUp).Row
    lastSum = wsSum.Cells(wsSum.Rows.Count, 1).End(xlUp).Row
    lastReg = wsReg.Cells(wsReg.Rows.Count, 1).End(xlUp).Row
    If lastBase < 2 Then Exit Sub

    If lastReg >= 2 Then
        For rReg = 2 To lastReg
            Dim regInvCode As String, regUser As String, regYM As Variant
            regInvCode = Trim$(CStr(按表头取值(wsReg, rReg, mapReg, "发票唯一识别码")))
            regUser = Trim$(CStr(按表头取值(wsReg, rReg, mapReg, "报销人")))
            regYM = 按表头取值(wsReg, rReg, mapReg, "取票年月")

            If regInvCode <> "" Then
                If Trim$(CStr(regYM)) <> "" Then mapInvYM(regInvCode) = regYM
                If regUser <> "" Then
                    mapInvUser(regInvCode) = regUser
                ElseIf Not mapInvUser.Exists(regInvCode) Then
                    mapInvUser(regInvCode) = ""
                End If
            End If
        Next rReg
    End If

    For rBase = 2 To lastBase
        Dim invCode As String, seller As String, dept As String, reimburseUser As String
        Dim invDate As Date, payableDate As Date, amtTotal As Double, taxAmt As Double
        Dim typeBase As String, descText As String, hasDetail As Boolean

        invCode = CStr(按表头取值(wsBase, rBase, mapBase, "发票唯一识别码"))
        seller = CStr(按表头取值(wsBase, rBase, mapBase, "销方名称"))
        dept = CStr(按表头取值(wsBase, rBase, mapBase, "取票采点"))
        invDate = 标准化日期(按表头取值(wsBase, rBase, mapBase, "开票日期"))
        typeBase = CStr(按表头取值(wsBase, rBase, mapBase, "发票票种"))

        reimburseUser = ""
        If mapInvUser.Exists(Trim$(invCode)) Then reimburseUser = Trim$(CStr(mapInvUser(Trim$(invCode))))

        If mapInvYM.Exists(Trim$(invCode)) Then
            payableDate = 取票年月转月末日期(mapInvYM(Trim$(invCode)), 月末日期(invDate))
        Else
            payableDate = 月末日期(invDate)
        End If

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
        descText = dept & "-" & invCode & "-" & Format(invDate, "yyyy-mm-dd") & "-应付" & seller & "货款"
        写凭证行 wb, nr, payableDate, "记", descText, "220201", "单位", 0, amtTotal, False, dept, dept, seller

        If reimburseUser <> "" Then
            wsTpl.Cells(nr, "Y").Value = reimburseUser
            wsTpl.Cells(nr, "G").Value = "224102"
            wsTpl.Cells(nr, "H").Value = "个人"
            wsTpl.Cells(nr, "S").Value = ""
        End If

        If hasDetail Then
            For rSum = 2 To lastSum
                If CStr(按表头取值(wsSum, rSum, mapSum, "发票唯一识别码")) = invCode Then
                    Dim goods As String, qty As String
                    Dim amt As Double, lineTax As Double, taxIncAmt As Double
                    Dim typeName As String, useAmt As Double

                    goods = CStr(按表头取值(wsSum, rSum, mapSum, "货物或应税劳务名称"))
                    qty = CStr(按表头取值(wsSum, rSum, mapSum, "数量"))
                    amt = 转金额(按表头取值(wsSum, rSum, mapSum, "金额"))
                    lineTax = 转金额(按表头取值(wsSum, rSum, mapSum, "税额"))
                    taxIncAmt = 转金额(按表头取值(wsSum, rSum, mapSum, "价税合计"))
                    If taxIncAmt = 0 And (amt <> 0 Or lineTax <> 0) Then taxIncAmt = amt + lineTax

                    typeName = CStr(按表头取值(wsSum, rSum, mapSum, "发票票种"))
                    If Len(Trim(typeName)) = 0 Then typeName = typeBase

                    If 是否专票(typeName) Then
                        useAmt = amt
                    Else
                        useAmt = taxIncAmt
                    End If

                    nr = 取凭证下一行(wb)
                    descText = dept & "-" & invCode & "-" & Format(invDate, "yyyy-mm-dd") & "-向" & seller & "购买" & qty & "单位" & goods
                    写凭证行 wb, nr, 月末日期(invDate), "记", descText, "", "", useAmt, 0, True, dept, dept, "", False
                End If
            Next rSum
        Else
            nr = 取凭证下一行(wb)
            If 是否专票(typeBase) Then
                写凭证行 wb, nr, 月末日期(invDate), "记", dept & "-" & invCode & "-" & Format(invDate, "yyyy-mm-dd") & "-向" & seller & "购买货物", "", "", amtTotal - taxAmt, 0, True, dept, dept, "", False
            Else
                写凭证行 wb, nr, 月末日期(invDate), "记", dept & "-" & invCode & "-" & Format(invDate, "yyyy-mm-dd") & "-向" & seller & "购买货物", "", "", amtTotal, 0, True, dept, dept, "", False
            End If
        End If

        If 是否专票(typeBase) And taxAmt <> 0 Then
            nr = 取凭证下一行(wb)
            descText = dept & "-" & invCode & "-" & Format(invDate, "yyyy-mm-dd") & "-向" & seller & "购买货物进项税"
            写凭证行 wb, nr, 月末日期(invDate), "记", descText, "22210102", "进项税额", taxAmt, 0, True, dept, dept, "", False
        End If
    Next rBase
End Sub

Private Function 取票年月转月末日期(v As Variant, fallbackDate As Date) As Date
    On Error GoTo Fallback

    Dim s As String, y As Long, m As Long
    Dim arr() As String, digits As String
    Dim i As Long, ch As String

    If IsDate(v) Then
        取票年月转月末日期 = DateSerial(Year(CDate(v)), Month(CDate(v)) + 1, 0)
        Exit Function
    End If

    s = Trim$(CStr(v))
    If s = "" Then GoTo Fallback

    s = Replace(s, "年", "/")
    s = Replace(s, "月", "")
    s = Replace(s, "-", "/")
    s = Replace(s, ".", "/")

    If InStr(1, s, "/") > 0 Then
        arr = Split(s, "/")
        If UBound(arr) >= 1 Then
            If IsNumeric(Trim$(arr(0))) And IsNumeric(Trim$(arr(1))) Then
                y = CLng(Trim$(arr(0)))
                m = CLng(Trim$(arr(1)))
                If y >= 1900 And m >= 1 And m <= 12 Then
                    取票年月转月末日期 = DateSerial(y, m + 1, 0)
                    Exit Function
                End If
            End If
        End If
    End If

    digits = ""
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then digits = digits & ch
    Next i

    If Len(digits) >= 6 Then
        y = CLng(Left$(digits, 4))
        m = CLng(Mid$(digits, 5, 2))
        If y >= 1900 And m >= 1 And m <= 12 Then
            取票年月转月末日期 = DateSerial(y, m + 1, 0)
            Exit Function
        End If
    End If

Fallback:
    取票年月转月末日期 = fallbackDate
End Function



Private Sub 采购取票_自动填写会计科目(wb As Workbook, ByVal startRow As Long)
    If Not 工作表存在(wb, WBS_SHT_TEMPLATE) Then Exit Sub
    If Not 工作表存在(wb, WBS_SHT_COA) Then Exit Sub

    Dim wsTpl As Worksheet, wsCoa As Worksheet
    Dim lastRow As Long, lastCoa As Long, r As Long
    Dim coaMap As Object

    Set wsTpl = wb.Worksheets(WBS_SHT_TEMPLATE)
    Set wsCoa = wb.Worksheets(WBS_SHT_COA)

    lastRow = wsTpl.Cells(wsTpl.Rows.Count, "F").End(xlUp).Row
    If lastRow < 4 Then Exit Sub
    If startRow < 4 Then startRow = 4
    If startRow > lastRow Then Exit Sub

    Set coaMap = CreateObject("Scripting.Dictionary")
    lastCoa = wsCoa.Cells(wsCoa.Rows.Count, "A").End(xlUp).Row
    For r = 2 To lastCoa
        Dim code As String
        code = Trim$(CStr(wsCoa.Cells(r, "A").Value))
        If code <> "" Then coaMap(code) = Trim$(CStr(wsCoa.Cells(r, "B").Value))
    Next r

    For r = startRow To lastRow
        Dim oldG As String
        oldG = Trim$(CStr(wsTpl.Cells(r, "G").Value))

        If oldG = "" Then
            Dim fText As String, subjectCode As String
            Dim fVal As Variant
            fVal = wsTpl.Cells(r, "F").Value
            If IsError(fVal) Then
                fText = ""
            Else
                fText = Trim$(CStr(fVal))
            End If

            subjectCode = 采购取票_匹配科目代码(wb, fText)
            wsTpl.Cells(r, "G").Value = subjectCode

            If coaMap.Exists(subjectCode) Then
                wsTpl.Cells(r, "H").Value = coaMap(subjectCode)
            End If
        End If
    Next r
End Sub

Private Sub 采购取票_执行41修正(wb As Workbook)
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

Private Function 采购取票_匹配科目代码(ByVal wb As Workbook, ByVal s As String) As String
    Dim wsKw As Worksheet
    Dim lastRow As Long, r As Long
    Dim kw As String, kwNorm As String, code As String

    采购取票_匹配科目代码 = ""
    s = Trim$(s)
    If s = "" Then Exit Function

    If Not 工作表存在(wb, WBS_SHT_SUBJECT_KEYWORD) Then Exit Function
    Set wsKw = wb.Worksheets(WBS_SHT_SUBJECT_KEYWORD)

    lastRow = wsKw.Cells(wsKw.Rows.Count, "A").End(xlUp).Row
    If lastRow < 1 Then Exit Function

    For r = 1 To lastRow
        kw = Trim$(CStr(wsKw.Cells(r, "A").Value))
        code = Trim$(CStr(wsKw.Cells(r, "B").Value))
        If kw <> "" And code <> "" Then
            kwNorm = Replace(kw, "*", "")
            If kwNorm <> "" Then
                If InStr(1, s, kwNorm, vbTextCompare) > 0 Then
                    采购取票_匹配科目代码 = code
                    Exit Function
                End If
            End If
        End If
    Next r
End Function

Private Sub 生成采购_成本费用(wb As Workbook)
    Dim ws As Worksheet, map As Object
    Dim lastRow As Long, r As Long

    Set ws = wb.Worksheets(WBS_SHT_SUM)
    Set map = 表头映射(ws, 1)

    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow < 2 Then Exit Sub

    For r = 2 To lastRow
        Dim invCode As String, seller As String, dept As String, goods As String, typeName As String
        Dim qty As String, invDate As Date, amt As Double, taxIncAmt As Double, useAmt As Double
        Dim descText As String, nr As Long

        invCode = CStr(按表头取值(ws, r, map, "发票唯一识别码"))
        seller = CStr(按表头取值(ws, r, map, "销方名称"))
        dept = CStr(按表头取值(ws, r, map, "取票采点"))
        goods = CStr(按表头取值(ws, r, map, "货物或应税劳务名称"))
        qty = CStr(按表头取值(ws, r, map, "数量"))
        typeName = CStr(按表头取值(ws, r, map, "发票票种"))
        invDate = 标准化日期(按表头取值(ws, r, map, "开票日期"))
        amt = 转金额(按表头取值(ws, r, map, "金额"))
        taxIncAmt = 转金额(按表头取值(ws, r, map, "价税合计"))

        If 是否专票(typeName) Then
            useAmt = amt
        Else
            useAmt = taxIncAmt
        End If

        descText = dept & "-" & invCode & "-" & Format(invDate, "yyyy-mm-dd") & "-向" & seller & "购买" & qty & "单位" & goods

        nr = 取凭证下一行(wb)
        写凭证行 wb, nr, 月末日期(invDate), "记", descText, "", "", useAmt, 0, True, dept, dept, ""
    Next r
End Sub

Private Sub 生成采购_进项税额(wb As Workbook)
    Dim ws As Worksheet, map As Object
    Dim lastRow As Long, r As Long

    Set ws = wb.Worksheets(WBS_SHT_BASE)
    Set map = 表头映射(ws, 1)

    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow < 2 Then Exit Sub

    For r = 2 To lastRow
        Dim invCode As String, seller As String, dept As String, typeName As String
        Dim invDate As Date, taxAmt As Double, descText As String, nr As Long

        invCode = CStr(按表头取值(ws, r, map, "发票唯一识别码"))
        seller = CStr(按表头取值(ws, r, map, "销方名称"))
        dept = CStr(按表头取值(ws, r, map, "取票采点"))
        invDate = 标准化日期(按表头取值(ws, r, map, "开票日期"))
        taxAmt = 转金额(按表头取值(ws, r, map, "税额"))
        typeName = CStr(按表头取值(ws, r, map, "发票票种"))

        If 是否专票(typeName) And taxAmt <> 0 Then
            descText = dept & "-" & invCode & "-" & Format(invDate, "yyyy-mm-dd") & "-向" & seller & "购买货物进项税"
            nr = 取凭证下一行(wb)
            写凭证行 wb, nr, 月末日期(invDate), "记", descText, "22210102", "进项税额", taxAmt, 0, True, dept, dept, "", False
        End If
    Next r
End Sub
