Option Explicit

'=======================
' 公共配置与工具（个人宏工作簿版）
' 说明：代码放 PERSONAL.XLSB 时，默认作用于“当前激活的业务工作簿”
'=======================

'==== 路径配置 ====
Public Const WBS_PATH_ACCDB As String = "D:\3.代理业务\1.贺州市望宝山石材有限公司\22.原始数据\贺州市望宝山石材有限公司发票数据.accdb"
Public Const WBS_PATH_BANK_DIR As String = "D:\3.代理业务\1.贺州市望宝山石材有限公司\17.凭证自动化数据\银行流水\各采点银行流水数据源\"
Public Const WBS_PATH_COA As String = "D:\3.代理业务\1.贺州市望宝山石材有限公司\17.凭证自动化数据\基础材料\引出数据_科目引入引出模板_0221.xlsx"
Public Const WBS_PATH_CUST As String = "D:\3.代理业务\1.贺州市望宝山石材有限公司\17.凭证自动化数据\基础材料\引出数据_客户预置模板_0221.xlsx"
Public Const WBS_PATH_STAFF As String = "D:\3.代理业务\1.贺州市望宝山石材有限公司\17.凭证自动化数据\基础材料\引出数据_职员预置模板_0221.xlsx"
Public Const WBS_PATH_DEPT As String = "D:\3.代理业务\1.贺州市望宝山石材有限公司\17.凭证自动化数据\基础材料\自用整理数据-部门客户.xlsx"
Public Const WBS_PATH_PERSON_COMPANY As String = "D:\3.代理业务\1.贺州市望宝山石材有限公司\17.凭证自动化数据\基础材料\个人公司客户对照表.xlsx"
Public Const WBS_PATH_SUBJECT_KEYWORD As String = "D:\3.代理业务\1.贺州市望宝山石材有限公司\17.凭证自动化数据\基础材料\科目代码关键词.xlsx"

Public Const WBS_PATH_VOUCHER As String = "D:\3.代理业务\1.贺州市望宝山石材有限公司\17.凭证自动化数据\基础材料\数据模板_凭证引入引出模板.xlsx"

'==== 工作表名 ====
Public Const WBS_SHT_TEMPLATE As String = "标准凭证模板"
Public Const WBS_SHT_COA As String = "会计科目"
Public Const WBS_SHT_CUST As String = "辅助核算客户"
Public Const WBS_SHT_STAFF As String = "辅助核算职员"
Public Const WBS_SHT_DEPT As String = "辅助核算部门"
Public Const WBS_SHT_REG As String = "发票登记簿"
Public Const WBS_SHT_BASE As String = "发票基础信息"
Public Const WBS_SHT_SUM As String = "发票信息汇总"
Public Const WBS_SHT_BANK As String = "银行流水"
Public Const WBS_SHT_PERSON_COMPANY As String = "个人公司名称"
Public Const WBS_SHT_SUBJECT_KEYWORD As String = "科目代码关键词"
Public Const WBS_SHT_NEWCUST As String = "待增加客户"
Public Const WBS_SHT_NEWSTAFF As String = "待增加职员"




Public Function 获取业务工作簿() As Workbook
    Dim wb As Workbook

    If Not ActiveWorkbook Is Nothing Then
        If UCase$(ActiveWorkbook.Name) <> "PERSONAL.XLSB" Then
            Set 获取业务工作簿 = ActiveWorkbook
            Exit Function
        End If
    End If

    For Each wb In Application.Workbooks
        If UCase$(wb.Name) <> "PERSONAL.XLSB" Then
            Set 获取业务工作簿 = wb
            Exit Function
        End If
    Next wb

    Err.Raise 1001, , "未找到业务工作簿。请先激活你的业务Excel文件。"
End Function

Public Function 工作表存在(wb As Workbook, sheetName As String) As Boolean
    On Error Resume Next
    工作表存在 = Not wb.Worksheets(sheetName) Is Nothing
    On Error GoTo 0
End Function

Public Sub 重建工作表(wb As Workbook, sheetName As String)
    Application.DisplayAlerts = False
    If 工作表存在(wb, sheetName) Then wb.Worksheets(sheetName).Delete
    wb.Worksheets.Add After:=wb.Worksheets(wb.Worksheets.Count)
    ActiveSheet.Name = sheetName
    Application.DisplayAlerts = True
End Sub

Public Sub 清空工作表(wb As Workbook, sheetName As String)
    If 工作表存在(wb, sheetName) Then wb.Worksheets(sheetName).Cells.Clear
End Sub

Public Sub 复制外部首表到业务簿(wbTarget As Workbook, srcFile As String, targetSheetName As String)
    If Dir(srcFile) = "" Then Err.Raise 53, , "文件不存在: " & srcFile

    Dim wbSrc As Workbook
    Dim wsSrc As Worksheet

    Set wbSrc = Workbooks.Open(srcFile, ReadOnly:=True)
    Set wsSrc = wbSrc.Worksheets(1)

    Application.DisplayAlerts = False
    If 工作表存在(wbTarget, targetSheetName) Then wbTarget.Worksheets(targetSheetName).Delete
    wsSrc.Copy After:=wbTarget.Worksheets(wbTarget.Worksheets.Count)
    wbTarget.Worksheets(wbTarget.Worksheets.Count).Name = targetSheetName
    Application.DisplayAlerts = True

    wbSrc.Close SaveChanges:=False
End Sub

Public Sub 重置银行流水表头(wb As Workbook)
    Dim ws As Worksheet
    Set ws = wb.Worksheets(WBS_SHT_BANK)

    ws.Cells.Clear
    ws.Cells(1, 1).Value = "交易日期"
    ws.Cells(1, 2).Value = "收入"
    ws.Cells(1, 3).Value = "支出"
    ws.Cells(1, 4).Value = "对方户名"
    ws.Cells(1, 5).Value = "对方账号"
    ws.Cells(1, 6).Value = "摘要"
    ws.Cells(1, 7).Value = "部门编码"
    ws.Cells(1, 8).Value = "部门名称"
    ws.Cells(1, 9).Value = "科目代码"
    ws.Cells(1, 10).Value = "科目名称"
End Sub

Public Function 打开Access连接(accdbPath As String) As Object
    Dim cn As Object
    Set cn = CreateObject("ADODB.Connection")
    cn.Open "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & accdbPath & ";Persist Security Info=False;"
    Set 打开Access连接 = cn
End Function

Public Sub SQL加载到表(cn As Object, sqlText As String, ws As Worksheet, appendMode As Boolean)
    Dim rs As Object
    Dim startRow As Long, i As Long

    Set rs = CreateObject("ADODB.Recordset")
    rs.Open sqlText, cn, 0, 1

    If appendMode Then
        startRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
        If startRow < 2 Then startRow = 1
    Else
        ws.Cells.Clear
        startRow = 1
    End If

    For i = 0 To rs.Fields.Count - 1
        ws.Cells(startRow, i + 1).Value = rs.Fields(i).Name
    Next i

    If Not rs.EOF Then ws.Cells(startRow + 1, 1).CopyFromRecordset rs

    rs.Close
    Set rs = Nothing
End Sub

Public Function 取SQL单值(cn As Object, sqlText As String) As Variant
    Dim rs As Object
    Set rs = CreateObject("ADODB.Recordset")
    rs.Open sqlText, cn, 0, 1

    If rs.EOF Then
        取SQL单值 = Null
    Else
        取SQL单值 = rs.Fields(0).Value
    End If

    rs.Close
    Set rs = Nothing
End Function

Public Function SQL值(v As Variant) As String
    If IsNull(v) Then
        SQL值 = "Null"
    ElseIf IsNumeric(v) Then
        SQL值 = CStr(v)
    Else
        SQL值 = "'" & Replace(CStr(v), "'", "''") & "'"
    End If
End Function

Public Function 表头映射(ws As Worksheet, headerRow As Long) As Object
    Dim d As Object
    Dim c As Long, lastCol As Long, k As String

    Set d = CreateObject("Scripting.Dictionary")
    lastCol = ws.Cells(headerRow, ws.Columns.Count).End(xlToLeft).Column

    For c = 1 To lastCol
        k = Trim(CStr(ws.Cells(headerRow, c).Value))
        If k <> "" Then d(k) = c
    Next c

    Set 表头映射 = d
End Function

Public Function 按表头取值(ws As Worksheet, rowNo As Long, map As Object, headerText As String) As Variant
    If map.Exists(headerText) Then
        按表头取值 = ws.Cells(rowNo, CLng(map(headerText))).Value
    Else
        按表头取值 = ""
    End If
End Function

Public Function 转金额(v As Variant) As Double
    On Error GoTo SAFE_EXIT

    Dim s As String
    s = Trim(CStr(v))
    If s = "" Then
        转金额 = 0#
        Exit Function
    End If

    s = Replace(s, "￥", "")
    s = Replace(s, "¥", "")
    s = Replace(s, ",", "")
    s = Replace(s, "，", "")
    s = Replace(s, "－", "-")
    s = Replace(s, "—", "-")
    s = Replace(s, "–", "-")

    If Left$(s, 1) = "(" And Right$(s, 1) = ")" And Len(s) >= 2 Then
        s = "-" & Mid$(s, 2, Len(s) - 2)
    End If
    If Right$(s, 1) = "-" And Len(s) >= 2 Then
        s = "-" & Left$(s, Len(s) - 1)
    End If

    If IsNumeric(s) Then
        转金额 = CDbl(s)
    Else
        转金额 = CDbl(Val(s))
    End If
    Exit Function

SAFE_EXIT:
    转金额 = 0#
End Function



Public Function 取凭证下一行(wb As Workbook) As Long
    Dim ws As Worksheet
    Set ws = wb.Worksheets(WBS_SHT_TEMPLATE)
    取凭证下一行 = ws.Cells(ws.Rows.Count, "F").End(xlUp).Row + 1
    If 取凭证下一行 < 4 Then 取凭证下一行 = 4
End Function

Public Function 标准化日期(v As Variant) As Date
    On Error GoTo Fallback

    If IsDate(v) Then
        标准化日期 = CDate(v)
        Exit Function
    End If

    Dim s As String
    s = Replace(Replace(Replace(Trim(CStr(v)), "/", ""), "-", ""), ".", "")
    If Len(s) = 8 And IsNumeric(s) Then
        标准化日期 = DateSerial(CInt(Left$(s, 4)), CInt(Mid$(s, 5, 2)), CInt(Right$(s, 2)))
        Exit Function
    End If

Fallback:
    标准化日期 = Date
End Function

Public Function 月末日期(d As Date) As Date
    月末日期 = DateSerial(Year(d), Month(d) + 1, 0)
End Function

Public Function 是否专票(typeName As String) As Boolean
    Dim t As String
    t = Trim(typeName)

    If t = "" Then
        是否专票 = False
    ElseIf InStr(t, "专用") > 0 Then
        是否专票 = True
    ElseIf InStr(t, "机动车销售统一发票") > 0 Then
        是否专票 = True
    ElseIf InStr(t, "铁路电子客票") > 0 Then
        是否专票 = True
    Else
        是否专票 = False
    End If
End Function

Public Function 查找表头列(ws As Worksheet, headerRow As Long, keys As Variant) As Long
    Dim c As Long, i As Long, lastCol As Long, h As String

    lastCol = ws.Cells(headerRow, ws.Columns.Count).End(xlToLeft).Column

    For c = 1 To lastCol
        h = Trim(CStr(ws.Cells(headerRow, c).Value))
        For i = LBound(keys) To UBound(keys)
            If InStr(1, h, CStr(keys(i)), vbTextCompare) > 0 Then
                查找表头列 = c
                Exit Function
            End If
        Next i
    Next c

    查找表头列 = 0
End Function

Public Function 整行是否为空(ws As Worksheet, rowNo As Long, fromCol As Long, toCol As Long) As Boolean
    Dim c As Long
    For c = fromCol To toCol
        If Trim(CStr(ws.Cells(rowNo, c).Value)) <> "" Then
            整行是否为空 = False
            Exit Function
        End If
    Next c
    整行是否为空 = True
End Function

Public Sub 加载部门映射(wsDept As Worksheet, ByRef mapCodeName As Object, ByRef mapAcctName As Object)
    Dim lastRow As Long, r As Long
    Dim code As String, name As String, acct As String

    lastRow = wsDept.Cells(wsDept.Rows.Count, "A").End(xlUp).Row
    For r = 2 To lastRow
        code = Trim(CStr(wsDept.Cells(r, "A").Value))
        name = Trim(CStr(wsDept.Cells(r, "B").Value))
        acct = Trim(CStr(wsDept.Cells(r, "I").Value))

        If code <> "" Then mapCodeName(code) = name
        If acct <> "" Then mapAcctName(acct) = name
    Next r
End Sub

Public Sub 追加未匹配到表(ws As Worksheet, d As Object)
    If d Is Nothing Then Exit Sub
    If d.Count = 0 Then Exit Sub

    Dim existsMap As Object
    Set existsMap = CreateObject("Scripting.Dictionary")

    Dim r As Long, lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    For r = 1 To lastRow
        If Trim(CStr(ws.Cells(r, "A").Value)) <> "" Then existsMap(Trim(CStr(ws.Cells(r, "A").Value))) = 1
    Next r

    If lastRow < 1 Then lastRow = 1

    Dim k As Variant
    For Each k In d.Keys
        If Not existsMap.Exists(CStr(k)) Then
            lastRow = lastRow + 1
            ws.Cells(lastRow, "A").Value = CStr(k)
            existsMap(CStr(k)) = 1
        End If
    Next k
End Sub

Public Sub 写凭证行(wb As Workbook, rowNo As Long, vDate As Date, bookMark As String, descText As String, subCode As String, subName As String, _
                   debitAmt As Double, creditAmt As Double, isDebitLine As Boolean, deptCode As String, deptName As String, custName As String, Optional 填写日期记字 As Boolean = True)
    Dim ws As Worksheet
    Set ws = wb.Worksheets(WBS_SHT_TEMPLATE)

    If 填写日期记字 Then
        ws.Cells(rowNo, "A").Value = Format(vDate, "yyyy-mm-dd")
        ws.Cells(rowNo, "B").Value = bookMark
    Else
        ws.Cells(rowNo, "A").Value = ""
        ws.Cells(rowNo, "B").Value = ""
    End If
    ws.Cells(rowNo, "F").Value = descText
    ws.Cells(rowNo, "G").Value = subCode
    ws.Cells(rowNo, "H").Value = subName

    If isDebitLine Then
        ws.Cells(rowNo, "O").Value = debitAmt
        ws.Cells(rowNo, "P").Value = debitAmt
        ws.Cells(rowNo, "Q").Value = ""
    Else
        ws.Cells(rowNo, "O").Value = creditAmt
        ws.Cells(rowNo, "Q").Value = creditAmt
        ws.Cells(rowNo, "P").Value = ""
    End If

    ws.Cells(rowNo, "S").Value = custName
    ws.Cells(rowNo, "V").Value = deptCode
    ws.Cells(rowNo, "W").Value = deptName
End Sub



Public Sub 填充币种列(wb As Workbook)
    Dim ws As Worksheet
    Dim lastRow As Long, r As Long

    Set ws = wb.Worksheets(WBS_SHT_TEMPLATE)
    lastRow = ws.Cells(ws.Rows.Count, "F").End(xlUp).Row
    If lastRow < 4 Then Exit Sub

    For r = 4 To lastRow
        If Trim(CStr(ws.Cells(r, "F").Value)) <> "" Then
            ws.Cells(r, "L").Value = "RMB"
            ws.Cells(r, "M").Value = "人民币"
            ws.Cells(r, "N").Value = 1#
        End If
    Next r
End Sub

Public Sub 标准凭证模板_标记浅黄色行(wb As Workbook)
    Dim ws As Worksheet
    Dim lastRow As Long, r As Long
    Dim gVal As String, rVal As String, sVal As String

    Set ws = wb.Worksheets(WBS_SHT_TEMPLATE)
    lastRow = ws.Cells(ws.Rows.Count, "F").End(xlUp).Row
    If lastRow < 4 Then Exit Sub

    For r = 4 To lastRow
        ws.Range("A" & r & ":Y" & r).Interior.Pattern = xlNone

        gVal = Trim$(CStr(ws.Cells(r, "G").Value))
        rVal = Trim$(CStr(ws.Cells(r, "R").Value))
        sVal = Trim$(CStr(ws.Cells(r, "S").Value))

        If gVal = "" Or (rVal = "" And sVal <> "") Then
            ws.Range("A" & r & ":Y" & r).Interior.Color = RGB(255, 255, 153)
        End If
    Next r
End Sub

Public Sub 匹配客户辅助核算(wb As Workbook)
    Dim wsTpl As Worksheet, wsCust As Worksheet, wsNew As Worksheet
    Dim map As Object, missing As Object
    Dim lastCust As Long, lastTpl As Long, r As Long, v As String

    Set wsTpl = wb.Worksheets(WBS_SHT_TEMPLATE)
    Set wsCust = wb.Worksheets(WBS_SHT_CUST)
    Set wsNew = wb.Worksheets(WBS_SHT_NEWCUST)

    Set map = CreateObject("Scripting.Dictionary")
    Set missing = CreateObject("Scripting.Dictionary")

    lastCust = wsCust.Cells(wsCust.Rows.Count, "B").End(xlUp).Row
    For r = 2 To lastCust
        If Trim(CStr(wsCust.Cells(r, "B").Value)) <> "" Then
            map(Trim(CStr(wsCust.Cells(r, "B").Value))) = Trim(CStr(wsCust.Cells(r, "A").Value))
        End If
    Next r

    lastTpl = wsTpl.Cells(wsTpl.Rows.Count, "S").End(xlUp).Row
    For r = 4 To lastTpl
        v = Trim(CStr(wsTpl.Cells(r, "S").Value))
        If v <> "" Then
            If map.Exists(v) Then
                wsTpl.Cells(r, "R").Value = map(v)
                wsTpl.Cells(r, "S").Font.Color = RGB(0, 0, 0)
            Else
                wsTpl.Cells(r, "S").Font.Color = RGB(255, 0, 0)
                missing(v) = 1
            End If
        End If
    Next r

    追加未匹配到表 wsNew, missing
End Sub

Public Sub 匹配部门辅助核算(wb As Workbook)
    Dim wsTpl As Worksheet, wsDept As Worksheet, wsNew As Worksheet
    Dim map As Object, missing As Object
    Dim lastDept As Long, lastTpl As Long, r As Long, v As String

    Set wsTpl = wb.Worksheets(WBS_SHT_TEMPLATE)
    Set wsDept = wb.Worksheets(WBS_SHT_DEPT)
    Set wsNew = wb.Worksheets(WBS_SHT_NEWCUST)

    Set map = CreateObject("Scripting.Dictionary")
    Set missing = CreateObject("Scripting.Dictionary")

    lastDept = wsDept.Cells(wsDept.Rows.Count, "B").End(xlUp).Row
    For r = 2 To lastDept
        If Trim(CStr(wsDept.Cells(r, "B").Value)) <> "" Then
            map(Trim(CStr(wsDept.Cells(r, "B").Value))) = Trim(CStr(wsDept.Cells(r, "A").Value))
        End If
    Next r

    lastTpl = wsTpl.Cells(wsTpl.Rows.Count, "W").End(xlUp).Row
    For r = 4 To lastTpl
        v = Trim(CStr(wsTpl.Cells(r, "W").Value))
        If v <> "" Then
            If map.Exists(v) Then
                wsTpl.Cells(r, "V").Value = map(v)
                wsTpl.Cells(r, "W").Font.Color = RGB(0, 0, 0)
            Else
                wsTpl.Cells(r, "W").Font.Color = RGB(255, 0, 0)
                missing(v) = 1
            End If
        End If
    Next r

    追加未匹配到表 wsNew, missing
End Sub

Public Sub 匹配职员辅助核算(wb As Workbook)
    Dim wsTpl As Worksheet, wsStaff As Worksheet, wsNew As Worksheet
    Dim map As Object, missing As Object
    Dim lastStaff As Long, lastTpl As Long, r As Long, v As String

    Set wsTpl = wb.Worksheets(WBS_SHT_TEMPLATE)
    Set wsStaff = wb.Worksheets(WBS_SHT_STAFF)

    If Not 工作表存在(wb, WBS_SHT_NEWSTAFF) Then
        wb.Worksheets.Add After:=wb.Worksheets(wb.Worksheets.Count)
        ActiveSheet.Name = WBS_SHT_NEWSTAFF
    End If
    Set wsNew = wb.Worksheets(WBS_SHT_NEWSTAFF)

    Set map = CreateObject("Scripting.Dictionary")
    Set missing = CreateObject("Scripting.Dictionary")

    lastStaff = wsStaff.Cells(wsStaff.Rows.Count, "B").End(xlUp).Row
    For r = 2 To lastStaff
        v = Trim$(CStr(wsStaff.Cells(r, "B").Value))
        If v <> "" Then
            map(v) = Trim$(CStr(wsStaff.Cells(r, "A").Value))
        End If
    Next r

    lastTpl = wsTpl.Cells(wsTpl.Rows.Count, "Y").End(xlUp).Row
    If lastTpl < 4 Then Exit Sub

    For r = 4 To lastTpl
        v = Trim$(CStr(wsTpl.Cells(r, "Y").Value))
        If v <> "" Then
            If map.Exists(v) Then
                wsTpl.Cells(r, "X").Value = map(v)
                wsTpl.Cells(r, "Y").Font.Color = RGB(0, 0, 0)
            Else
                wsTpl.Cells(r, "Y").Font.Color = RGB(255, 0, 0)
                missing(v) = 1
            End If
        End If
    Next r

    追加未匹配到表 wsNew, missing
End Sub





Public Sub 应用银行科目规则(wb As Workbook)
    Dim ws As Worksheet
    Dim lastRow As Long, r As Long, txt As String

    Set ws = wb.Worksheets(WBS_SHT_TEMPLATE)
    lastRow = ws.Cells(ws.Rows.Count, "F").End(xlUp).Row
    If lastRow < 4 Then Exit Sub

    For r = 4 To lastRow
        Dim gCode As String
        gCode = Trim$(CStr(ws.Cells(r, "G").Value))
        txt = CStr(ws.Cells(r, "F").Value)

        If gCode = "112201" Or gCode = "220201" Then
            If InStr(txt, "手续费") > 0 Or InStr(txt, "收费") > 0 Or InStr(txt, "短信") > 0 Then
                ws.Cells(r, "G").Value = "660304"
                ws.Cells(r, "H").Value = "手续费"
            ElseIf InStr(txt, "入息") > 0 Or InStr(txt, "结息") > 0 Or InStr(txt, "利息") > 0 Then
                ws.Cells(r, "G").Value = "660302"
                ws.Cells(r, "H").Value = "利息收入"
            ElseIf InStr(txt, "工资") > 0 Or InStr(txt, "过节费") > 0 Or InStr(txt, "福利费") > 0 Or InStr(txt, "年终奖") > 0 Or InStr(txt, "补贴") > 0 Then
                ws.Cells(r, "G").Value = "221101"
                ws.Cells(r, "H").Value = "工资"
            End If
        End If
    Next r
End Sub

Public Sub 应用销售会计科目规则(wb As Workbook)
    Dim ws As Worksheet
    Dim lastRow As Long, r As Long, txt As String, gCode As String

    Set ws = wb.Worksheets(WBS_SHT_TEMPLATE)
    lastRow = ws.Cells(ws.Rows.Count, "F").End(xlUp).Row
    If lastRow < 4 Then Exit Sub

    For r = 4 To lastRow
        gCode = Trim$(CStr(ws.Cells(r, "G").Value))
        If gCode = "" Then
            txt = CStr(ws.Cells(r, "F").Value)
            If (InStr(txt, "碎石") > 0 Or InStr(txt, "大理岩选矿") > 0) And InStr(txt, "二类") = 0 Then
                ws.Cells(r, "G").Value = "60010101"
                ws.Cells(r, "H").Value = "碎石"
            ElseIf InStr(txt, "二类") > 0 Then
                ws.Cells(r, "G").Value = "60010102"
                ws.Cells(r, "H").Value = "碎石二类"
            ElseIf InStr(txt, "荒料") > 0 Then
                ws.Cells(r, "G").Value = "60010103"
                ws.Cells(r, "H").Value = "荒料"
            ElseIf InStr(txt, "建筑") > 0 Then
                ws.Cells(r, "G").Value = "60010104"
                ws.Cells(r, "H").Value = "加工后建筑用大理岩/砂"
            End If
        End If
    Next r
End Sub

Public Sub 手工填充凭证号码()
    On Error GoTo EH

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim lastRow As Long, r As Long
    Dim startNo As Long, curNo As Long
    Dim inputText As String

    Set wb = 获取业务工作簿()
    If Not 工作表存在(wb, WBS_SHT_TEMPLATE) Then
        MsgBox "未找到“标准凭证模板”工作表。", vbExclamation
        Exit Sub
    End If
    Set ws = wb.Worksheets(WBS_SHT_TEMPLATE)

    inputText = Trim$(InputBox("请输入起始凭证号"))
    If inputText = "" Then Exit Sub
    If Not IsNumeric(inputText) Then
        MsgBox "起始凭证号必须是整数。", vbExclamation
        Exit Sub
    End If

    startNo = CLng(inputText)
    curNo = startNo

    lastRow = ws.Cells(ws.Rows.Count, "B").End(xlUp).Row
    If lastRow < 4 Then Exit Sub

    For r = 4 To lastRow
        If Trim$(CStr(ws.Cells(r, "B").Value)) = "记" Then
            ws.Cells(r, "C").Value = curNo
            curNo = curNo + 1
        End If
    Next r

    MsgBox "凭证号码填充完成。", vbInformation
    Exit Sub

EH:
    MsgBox "填充凭证号码失败: " & Err.Number & " - " & Err.Description, vbCritical
End Sub

Public Sub 手工导出标准凭证模板到桌面()
    On Error GoTo EH

    Dim wbBiz As Workbook, wbOut As Workbook
    Dim wsTpl As Worksheet, wsOut As Worksheet
    Dim targetPath As String
    Dim srcRange As Range
    Dim c As Long, r As Long
    Dim oldDisplayAlerts As Boolean, oldAskToUpdateLinks As Boolean
    Dim oldEnableEvents As Boolean, oldScreenUpdating As Boolean

    oldDisplayAlerts = Application.DisplayAlerts
    oldAskToUpdateLinks = Application.AskToUpdateLinks
    oldEnableEvents = Application.EnableEvents
    oldScreenUpdating = Application.ScreenUpdating

    Application.DisplayAlerts = False
    Application.AskToUpdateLinks = False
    Application.EnableEvents = False
    Application.ScreenUpdating = False

    targetPath = "D:\3.代理业务\1.贺州市望宝山石材有限公司\17.凭证自动化数据\数据模板_凭证引入引出模板.xlsx"

    Set wbBiz = 获取业务工作簿()
    If Not 工作表存在(wbBiz, WBS_SHT_TEMPLATE) Then GoTo SafeExit
    Set wsTpl = wbBiz.Worksheets(WBS_SHT_TEMPLATE)

    If Dir(targetPath) = "" Then GoTo SafeExit

    Set wbOut = Workbooks.Open(Filename:=targetPath, UpdateLinks:=0, ReadOnly:=False, IgnoreReadOnlyRecommended:=True, Notify:=False, AddToMru:=False)
    On Error Resume Next
    Set wsOut = wbOut.Worksheets("sheet1")
    On Error GoTo EH

    If wsOut Is Nothing Then GoTo SafeExit

    wsOut.Cells.Clear
    Set srcRange = wsTpl.UsedRange
    srcRange.Copy Destination:=wsOut.Range("A1")

    For c = 1 To srcRange.Columns.Count
        wsOut.Columns(c).ColumnWidth = wsTpl.Columns(c).ColumnWidth
    Next c

    For r = 1 To srcRange.Rows.Count
        wsOut.Rows(r).RowHeight = wsTpl.Rows(r).RowHeight
    Next r

    Application.CutCopyMode = False
    wbOut.Save

SafeExit:
    On Error Resume Next
    Application.CutCopyMode = False
    If Not wbOut Is Nothing Then wbOut.Close SaveChanges:=False
    Application.DisplayAlerts = oldDisplayAlerts
    Application.AskToUpdateLinks = oldAskToUpdateLinks
    Application.EnableEvents = oldEnableEvents
    Application.ScreenUpdating = oldScreenUpdating
    On Error GoTo 0
    Exit Sub

EH:
    Resume SafeExit
End Sub


