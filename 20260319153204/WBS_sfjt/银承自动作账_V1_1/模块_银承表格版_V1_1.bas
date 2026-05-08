'Attribute VB_Name = "模块_银承表格版"
'==============================================================================
' 银承自动作账宏（表格版）V1.1
' 平台：Microsoft 365 Excel（个人宏工作簿 PERSONAL.XLSB）
' 入口：运行 Main_银承表格版() 即可依次完成初始化→生成凭证→检查
'==============================================================================

Option Explicit

' ── 固定路径常量 ─────────────────────────────────────────────
Private Const PATH_凭证模板 As String = "D:\3.代理业务\1.贺州市望宝山石材有限公司\17.凭证自动化数据\基础材料\数据模板_凭证引入引出模板.xlsx"
Private Const PATH_客户辅助 As String = "D:\3.代理业务\1.贺州市望宝山石材有限公司\17.凭证自动化数据\基础材料\引出数据_客户预置模板_0221.xlsx"
Private Const PATH_部门客户 As String = "D:\3.代理业务\1.贺州市望宝山石材有限公司\17.凭证自动化数据\基础材料\自用整理数据-部门客户.xlsx"

'==============================================================================
' 主入口
'==============================================================================
Public Sub Main_银承表格版()
    Call TBStep1_初始化
    Call TBStep2_生成银承凭证
    Call TBStep3_凭证检查
    MsgBox "全部步骤执行完毕！", vbInformation, "银承表格版"
End Sub

'==============================================================================
' Step1：初始化
'   1. 复制三张基础表
'   2. 新建"提取结果"和"待添加客户"表
'   3. 设置"提取结果"表头
'   4. 将其他表数据汇总到"提取结果"，并填写部门编码/名称
'==============================================================================
Public Sub TBStep1_初始化()
    Dim wb As Workbook
    Set wb = ActiveWorkbook

    ' ── 1. 复制三张基础表（顺序：标准凭证模板→辅助核算客户→辅助核算部门）
    Dim srcPaths(1 To 3)  As String
    Dim srcSheets(1 To 3) As String
    Dim dstSheets(1 To 3) As String
    srcPaths(1) = PATH_凭证模板 : srcSheets(1) = "sheet1（名称勿改）" : dstSheets(1) = "标准凭证模板"
    srcPaths(2) = PATH_客户辅助 : srcSheets(2) = "Sheet1"            : dstSheets(2) = "辅助核算客户"
    srcPaths(3) = PATH_部门客户 : srcSheets(3) = "Sheet1"            : dstSheets(3) = "辅助核算部门"

    Dim i As Integer
    For i = 1 To 3
        Call TB_DeleteSheetIfExists(wb, dstSheets(i))
        Dim srcWb As Workbook
        Set srcWb = Nothing
        On Error Resume Next
        Set srcWb = Workbooks.Open(srcPaths(i), ReadOnly:=True)
        On Error GoTo 0
        If srcWb Is Nothing Then
            MsgBox "无法打开文件：" & srcPaths(i), vbCritical, "初始化失败"
            Exit Sub
        End If
        srcWb.Sheets(srcSheets(i)).Copy After:=wb.Sheets(wb.Sheets.Count)
        wb.Sheets(wb.Sheets.Count).Name = dstSheets(i)
        srcWb.Close SaveChanges:=False
    Next i

    ' ── 2. 新建"提取结果"和"待添加客户"表
    Call TB_DeleteSheetIfExists(wb, "提取结果")
    wb.Sheets.Add After:=wb.Sheets(wb.Sheets.Count)
    wb.Sheets(wb.Sheets.Count).Name = "提取结果"

    Call TB_DeleteSheetIfExists(wb, "待添加客户")
    wb.Sheets.Add After:=wb.Sheets(wb.Sheets.Count)
    wb.Sheets(wb.Sheets.Count).Name = "待添加客户"

    ' ── 3. 设置"提取结果"表头（第1行）
    Dim wsRes As Worksheet
    Set wsRes = wb.Sheets("提取结果")
    Dim headers As Variant
    headers = Array("类别", "收票日期", "票号（8位）", "票面金额", "出票日期", "到期日期", _
                    "上家单位", "承兑银行", "背书单位", "转让日期", "背书转让单位", "备注", _
                    "部门编码", "部门名称")
    Dim h As Integer
    For h = 0 To UBound(headers)
        wsRes.Cells(1, h + 1).Value = headers(h)
    Next h

    ' ── 4. 将其他表（排除系统表）数据汇总到"提取结果"
    Dim skipSheets As Variant
    skipSheets = Array("标准凭证模板", "辅助核算客户", "辅助核算部门", "提取结果", "待添加客户")

    Dim resNextRow As Long
    resNextRow = 2

    Dim ws As Worksheet
    For Each ws In wb.Sheets
        If Not TB_InArray(ws.Name, skipSheets) Then
            Dim srcLastRow As Long
            srcLastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
            If srcLastRow < 3 Then GoTo NextSheet  ' 无数据（第3行起才是数据）

            Dim srcLastCol As Long
            srcLastCol = ws.Cells(3, ws.Columns.Count).End(xlToLeft).Column

            Dim copyRows As Long
            copyRows = srcLastRow - 3 + 1
            If copyRows < 1 Then GoTo NextSheet

            ' 复制数据（从第3行起）
            ws.Range(ws.Cells(3, 1), ws.Cells(srcLastRow, srcLastCol)).Copy _
                wsRes.Cells(resNextRow, 1)
            resNextRow = resNextRow + copyRows
        End If
NextSheet:
    Next ws

    ' ── 5. 根据L列（备注）填写M列（部门编码）和N列（部门名称）
    '   注意：先匹配长字符串（98号、48号）再匹配短字符串（8号、6号），避免误匹配
    Dim resLastRow As Long
    resLastRow = wsRes.Cells(wsRes.Rows.Count, 1).End(xlUp).Row

    Dim r As Long
    For r = 2 To resLastRow
        Dim lVal As String
        lVal = CStr(wsRes.Cells(r, 12).Value)  ' L列=备注
        Dim mCode As String, nName As String
        mCode = ""
        nName = ""
        ' 先判断长字符串，再判断短字符串
        If InStr(lVal, "98号") > 0 Then
            mCode = "BM023" : nName = "鑫业98号"
        ElseIf InStr(lVal, "48号") > 0 Then
            mCode = "BM008" : nName = "联发48号"
        ElseIf InStr(lVal, "左德龙") > 0 Then
            mCode = "BM013" : nName = "联发左德龙"
        ElseIf InStr(lVal, "8号") > 0 Then
            mCode = "BM022" : nName = "鑫业8号"
        ElseIf InStr(lVal, "6号") > 0 Then
            mCode = "BM021" : nName = "鑫业6号"
        End If
        If mCode <> "" Then
            wsRes.Cells(r, 13).Value = mCode  ' M列
            wsRes.Cells(r, 14).Value = nName  ' N列
        End If
    Next r

    MsgBox "Step1 初始化完成！", vbInformation, "银承表格版"
End Sub

'==============================================================================
' Step2：生成银承凭证
'   判断逻辑（统一用K列）：
'   4.2  K列 = "到期承兑" → 先执行"收银承汇票"，再执行"银承到期付款"
'   4.3  K列 ≠ "到期承兑" → 执行"收银承汇票"，再执行"转让银承汇票"
'==============================================================================
Public Sub TBStep2_生成银承凭证()
    Dim wb    As Workbook
    Dim wsRes As Worksheet
    Dim wsTpl As Worksheet
    Set wb    = ActiveWorkbook
    Set wsRes = wb.Sheets("提取结果")
    Set wsTpl = wb.Sheets("标准凭证模板")

    ' ── 弹出记账日期（只弹一次，所有凭证共用）
    Dim inputDate As String
    Dim dateRaw As String
    Do
        dateRaw = InputBox("请输入记账日期", "记账日期", Format(Date, "YYYY-MM-DD"))
        If dateRaw = "" Then
            MsgBox "已取消，凭证未生成。", vbExclamation, "Step2"
            Exit Sub
        End If
        inputDate = Trim(dateRaw)
        If Len(inputDate) = 10 And Mid(inputDate, 5, 1) = "-" And Mid(inputDate, 8, 1) = "-" Then
            Exit Do
        End If
        MsgBox "日期格式错误，请按 YYYY-MM-DD 输入！", vbExclamation, "记账日期"
    Loop

    ' ── 找凭证模板写入起始行（表头第3行，数据从第4行起）
    Dim tplNextRow As Long
    tplNextRow = wsTpl.Cells(wsTpl.Rows.Count, 1).End(xlUp).Row + 1
    If tplNextRow < 4 Then tplNextRow = 4

    ' ── 逐行处理提取结果
    Dim resLastRow As Long
    resLastRow = wsRes.Cells(wsRes.Rows.Count, 1).End(xlUp).Row

    Dim r As Long
    For r = 2 To resLastRow
        ' 读取各列
        Dim 类别       As String : 类别       = Trim(CStr(wsRes.Cells(r, 1).Value))   ' A
        Dim 收票日期   As String : 收票日期   = Trim(CStr(wsRes.Cells(r, 2).Value))   ' B
        Dim 票号       As String : 票号       = Trim(CStr(wsRes.Cells(r, 3).Value))   ' C
        Dim 票面金额   As Double : 票面金额   = TB_ToDouble(wsRes.Cells(r, 4).Value)  ' D
        Dim 出票日期   As String : 出票日期   = Trim(CStr(wsRes.Cells(r, 5).Value))   ' E
        Dim 到期日期   As String : 到期日期   = Trim(CStr(wsRes.Cells(r, 6).Value))   ' F
        Dim 上家单位   As String : 上家单位   = Trim(CStr(wsRes.Cells(r, 7).Value))   ' G
        Dim 承兑银行   As String : 承兑银行   = Trim(CStr(wsRes.Cells(r, 8).Value))   ' H
        Dim 背书单位   As String : 背书单位   = Trim(CStr(wsRes.Cells(r, 9).Value))   ' I
        Dim 转让日期   As String : 转让日期   = Trim(CStr(wsRes.Cells(r, 10).Value))  ' J
        Dim 背书转让单位 As String : 背书转让单位 = Trim(CStr(wsRes.Cells(r, 11).Value)) ' K
        Dim 备注       As String : 备注       = Trim(CStr(wsRes.Cells(r, 12).Value))  ' L
        Dim 部门编码   As String : 部门编码   = Trim(CStr(wsRes.Cells(r, 13).Value))  ' M
        Dim 部门名称   As String : 部门名称   = Trim(CStr(wsRes.Cells(r, 14).Value))  ' N

        ' ── 判断凭证类型（统一用K列）
        If 背书转让单位 = "到期承兑" Then
            ' 4.2：收银承汇票 + 银承到期付款
            tplNextRow = TB_Write_收银承汇票(wsTpl, tplNextRow, inputDate, _
                收票日期, 票号, 票面金额, 上家单位, 承兑银行, 转让日期, 背书转让单位, 部门编码, 部门名称)
            tplNextRow = TB_Write_银承到期付款(wsTpl, tplNextRow, inputDate, _
                收票日期, 票号, 票面金额, 上家单位, 承兑银行, 转让日期, 背书转让单位, 部门编码, 部门名称)
        Else
            ' 4.3：收银承汇票 + 转让银承汇票
            tplNextRow = TB_Write_收银承汇票(wsTpl, tplNextRow, inputDate, _
                收票日期, 票号, 票面金额, 上家单位, 承兑银行, 转让日期, 背书转让单位, 部门编码, 部门名称)
            tplNextRow = TB_Write_转让银承汇票(wsTpl, tplNextRow, inputDate, _
                收票日期, 票号, 票面金额, 上家单位, 承兑银行, 转让日期, 背书转让单位, 部门编码, 部门名称)
        End If
    Next r

    MsgBox "Step2 凭证生成完毕！", vbInformation, "银承表格版"
End Sub

'==============================================================================
' 写入"收银承汇票"凭证
' 借：应收票据 112101
' 贷：应收账款 112201
' 摘要：N列 & "-" & B列 & "收" & G列 & "银承" & C列
'==============================================================================
Private Function TB_Write_收银承汇票( _
    wsTpl As Worksheet, startRow As Long, inputDate As String, _
    收票日期 As String, 票号 As String, 票面金额 As Double, _
    上家单位 As String, 承兑银行 As String, 转让日期 As String, 背书转让单位 As String, _
    部门编码 As String, 部门名称 As String) As Long

    Dim r As Long : r = startRow
    Dim 摘要 As String
    摘要 = 部门名称 & "-" & 收票日期 & "收" & 上家单位 & "银承" & 票号

    ' 借方：应收票据
    wsTpl.Cells(r, 1).Value  = inputDate    ' A 记账日期（仅第一行）
    wsTpl.Cells(r, 2).Value  = "记"          ' B 凭证字号
    wsTpl.Cells(r, 6).Value  = 摘要          ' F 摘要
    wsTpl.Cells(r, 7).Value  = "112101"      ' G 科目编码
    wsTpl.Cells(r, 8).Value  = "银行承兑汇票" ' H 科目名称
    wsTpl.Cells(r, 12).Value = "RMB"         ' L 币别编码
    wsTpl.Cells(r, 13).Value = "人民币"      ' M 币别名称
    wsTpl.Cells(r, 14).Value = 1             ' N 汇率
    wsTpl.Cells(r, 15).Value = 票面金额      ' O 原币金额
    wsTpl.Cells(r, 16).Value = 票面金额      ' P 借方
    wsTpl.Cells(r, 19).Value = 上家单位      ' S 辅助核算客户名称（G列=上家单位）
    wsTpl.Cells(r, 22).Value = 部门编码      ' V 辅助核算部门编码
    wsTpl.Cells(r, 23).Value = 部门名称      ' W 辅助核算部门名称
    r = r + 1

    ' 贷方：应收账款
    wsTpl.Cells(r, 6).Value  = 摘要
    wsTpl.Cells(r, 7).Value  = "112201"
    wsTpl.Cells(r, 8).Value  = "单位"
    wsTpl.Cells(r, 12).Value = "RMB"
    wsTpl.Cells(r, 13).Value = "人民币"
    wsTpl.Cells(r, 14).Value = 1
    wsTpl.Cells(r, 15).Value = 票面金额
    wsTpl.Cells(r, 17).Value = 票面金额      ' Q 贷方
    wsTpl.Cells(r, 19).Value = 上家单位      ' S
    wsTpl.Cells(r, 22).Value = 部门编码
    wsTpl.Cells(r, 23).Value = 部门名称
    r = r + 1

    TB_Write_收银承汇票 = r
End Function

'==============================================================================
' 写入"转让银承汇票"凭证
' 借：应付账款 220201
' 贷：应付票据 112101
' 摘要：N列 & "-" & J列 & "向" & K列 & "转让银承" & C列
'==============================================================================
Private Function TB_Write_转让银承汇票( _
    wsTpl As Worksheet, startRow As Long, inputDate As String, _
    收票日期 As String, 票号 As String, 票面金额 As Double, _
    上家单位 As String, 承兑银行 As String, 转让日期 As String, 背书转让单位 As String, _
    部门编码 As String, 部门名称 As String) As Long

    Dim r As Long : r = startRow
    Dim 摘要 As String
    摘要 = 部门名称 & "-" & 转让日期 & "向" & 背书转让单位 & "转让银承" & 票号

    ' 借方：应付账款
    wsTpl.Cells(r, 1).Value  = inputDate
    wsTpl.Cells(r, 2).Value  = "记"
    wsTpl.Cells(r, 6).Value  = 摘要
    wsTpl.Cells(r, 7).Value  = "220201"
    wsTpl.Cells(r, 8).Value  = "单位"
    wsTpl.Cells(r, 12).Value = "RMB"
    wsTpl.Cells(r, 13).Value = "人民币"
    wsTpl.Cells(r, 14).Value = 1
    wsTpl.Cells(r, 15).Value = 票面金额
    wsTpl.Cells(r, 16).Value = 票面金额      ' P 借方
    wsTpl.Cells(r, 19).Value = 背书转让单位  ' S（K列）
    wsTpl.Cells(r, 22).Value = 部门编码
    wsTpl.Cells(r, 23).Value = 部门名称
    r = r + 1

    ' 贷方：应付票据
    wsTpl.Cells(r, 6).Value  = 摘要
    wsTpl.Cells(r, 7).Value  = "112101"
    wsTpl.Cells(r, 8).Value  = "银行承兑汇票"
    wsTpl.Cells(r, 12).Value = "RMB"
    wsTpl.Cells(r, 13).Value = "人民币"
    wsTpl.Cells(r, 14).Value = 1
    wsTpl.Cells(r, 15).Value = 票面金额
    wsTpl.Cells(r, 17).Value = 票面金额      ' Q 贷方
    wsTpl.Cells(r, 19).Value = 上家单位      ' S（G列=上家单位）
    wsTpl.Cells(r, 22).Value = 部门编码
    wsTpl.Cells(r, 23).Value = 部门名称
    r = r + 1

    TB_Write_转让银承汇票 = r
End Function

'==============================================================================
' 写入"银承到期付款"凭证
' 借：应收账款 122101
' 贷：应付票据 112101
' 摘要：N列 & "-" & J列 & "向" & H列 & "到期承兑" & C列
'==============================================================================
Private Function TB_Write_银承到期付款( _
    wsTpl As Worksheet, startRow As Long, inputDate As String, _
    收票日期 As String, 票号 As String, 票面金额 As Double, _
    上家单位 As String, 承兑银行 As String, 转让日期 As String, 背书转让单位 As String, _
    部门编码 As String, 部门名称 As String) As Long

    Dim r As Long : r = startRow
    Dim 摘要 As String
    摘要 = 部门名称 & "-" & 转让日期 & "向" & 承兑银行 & "到期承兑" & 票号

    ' 借方：应收账款
    wsTpl.Cells(r, 1).Value  = inputDate
    wsTpl.Cells(r, 2).Value  = "记"
    wsTpl.Cells(r, 6).Value  = 摘要
    wsTpl.Cells(r, 7).Value  = "122101"
    wsTpl.Cells(r, 8).Value  = "单位"
    wsTpl.Cells(r, 12).Value = "RMB"
    wsTpl.Cells(r, 13).Value = "人民币"
    wsTpl.Cells(r, 14).Value = 1
    wsTpl.Cells(r, 15).Value = 票面金额
    wsTpl.Cells(r, 16).Value = 票面金额      ' P 借方
    wsTpl.Cells(r, 19).Value = 承兑银行      ' S（H列=承兑银行）
    wsTpl.Cells(r, 22).Value = 部门编码
    wsTpl.Cells(r, 23).Value = 部门名称
    r = r + 1

    ' 贷方：应付票据
    wsTpl.Cells(r, 6).Value  = 摘要
    wsTpl.Cells(r, 7).Value  = "112101"
    wsTpl.Cells(r, 8).Value  = "银行承兑汇票"
    wsTpl.Cells(r, 12).Value = "RMB"
    wsTpl.Cells(r, 13).Value = "人民币"
    wsTpl.Cells(r, 14).Value = 1
    wsTpl.Cells(r, 15).Value = 票面金额
    wsTpl.Cells(r, 17).Value = 票面金额      ' Q 贷方
    wsTpl.Cells(r, 19).Value = 上家单位      ' S（G列=上家单位）
    wsTpl.Cells(r, 22).Value = 部门编码
    wsTpl.Cells(r, 23).Value = 部门名称
    r = r + 1

    TB_Write_银承到期付款 = r
End Function

'==============================================================================
' Step3：凭证检查——S列匹配辅助核算客户，填R列编码；未匹配行标黄+记录到"待添加客户"
'==============================================================================
Public Sub TBStep3_凭证检查()
    Dim wb     As Workbook
    Dim wsTpl  As Worksheet
    Dim wsCust As Worksheet
    Dim wsPend As Worksheet
    Set wb     = ActiveWorkbook
    Set wsTpl  = wb.Sheets("标准凭证模板")
    Set wsCust = wb.Sheets("辅助核算客户")
    Set wsPend = wb.Sheets("待添加客户")

    ' 读取辅助核算客户表（A列=编码, B列=名称），建字典
    Dim custDict As Object
    Set custDict = CreateObject("Scripting.Dictionary")
    Dim custLastRow As Long
    custLastRow = wsCust.Cells(wsCust.Rows.Count, 2).End(xlUp).Row
    Dim ci As Long
    For ci = 2 To custLastRow
        Dim cName As String : cName = Trim(CStr(wsCust.Cells(ci, 2).Value))
        Dim cCode As String : cCode = Trim(CStr(wsCust.Cells(ci, 1).Value))
        If cName <> "" And Not custDict.Exists(cName) Then
            custDict.Add cName, cCode
        End If
    Next ci

    ' 找待添加客户表下一空行
    Dim pendNextRow As Long
    pendNextRow = wsPend.Cells(wsPend.Rows.Count, 1).End(xlUp).Row + 1
    If pendNextRow < 2 Then pendNextRow = 2

    ' 遍历标准凭证模板（第4行起）
    ' 用F列定位最后行，因为贷方行A列为空，用A列会少算最后一行
    Dim tplLastRow As Long
    tplLastRow = wsTpl.Cells(wsTpl.Rows.Count, 6).End(xlUp).Row

    Dim tr As Long
    For tr = 4 To tplLastRow
        Dim sVal As String
        sVal = Trim(CStr(wsTpl.Cells(tr, 19).Value)) ' S列
        If sVal = "" Then GoTo NextTplRow

        If custDict.Exists(sVal) Then
            wsTpl.Cells(tr, 18).Value = custDict(sVal) ' R列填编码
        Else
            ' 标黄整行
            wsTpl.Rows(tr).Interior.Color = RGB(255, 255, 0)
            ' 复制到"待添加客户"（去重）
            Dim alreadyIn As Boolean : alreadyIn = False
            Dim pr As Long
            For pr = 2 To pendNextRow - 1
                If Trim(CStr(wsPend.Cells(pr, 1).Value)) = sVal Then
                    alreadyIn = True
                    Exit For
                End If
            Next pr
            If Not alreadyIn Then
                wsPend.Cells(pendNextRow, 1).Value = sVal
                pendNextRow = pendNextRow + 1
            End If
        End If
NextTplRow:
    Next tr

    MsgBox "Step3 凭证检查完毕！", vbInformation, "银承表格版"
End Sub

'==============================================================================
' 辅助：删除工作簿中指定名称的Sheet（若存在）
'==============================================================================
Private Sub TB_DeleteSheetIfExists(wb As Workbook, sheetName As String)
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Sheets(sheetName)
    On Error GoTo 0
    If Not ws Is Nothing Then
        Application.DisplayAlerts = False
        ws.Delete
        Application.DisplayAlerts = True
    End If
End Sub

'==============================================================================
' 辅助：安全转换为 Double
'==============================================================================
Private Function TB_ToDouble(v As Variant) As Double
    On Error Resume Next
    TB_ToDouble = CDbl(v)
    On Error GoTo 0
End Function

'==============================================================================
' 辅助：判断字符串是否在数组中
'==============================================================================
Private Function TB_InArray(val As String, arr As Variant) As Boolean
    Dim i As Integer
    For i = LBound(arr) To UBound(arr)
        If arr(i) = val Then
            TB_InArray = True
            Exit Function
        End If
    Next i
    TB_InArray = False
End Function
