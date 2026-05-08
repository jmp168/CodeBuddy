'Attribute VB_Name = "模块_银承凭证"
'==============================================================================
' 银承自动作账宏 V1.1
' 平台：Microsoft 365 Excel（个人宏工作簿 PERSONAL.XLSB）
' 入口：运行 Main_银承作账() 即可依次完成初始化→选部门→生成凭证→检查
'==============================================================================

Option Explicit

' ── 固定路径常量 ──────────────────────────────────────────────
Private Const PATH_凭证模板  As String = "D:\3.代理业务\1.贺州市望宝山石材有限公司\17.凭证自动化数据\基础材料\数据模板_凭证引入引出模板.xlsx"
Private Const PATH_客户辅助  As String = "D:\3.代理业务\1.贺州市望宝山石材有限公司\17.凭证自动化数据\基础材料\引出数据_客户预置模板_0221.xlsx"
Private Const PATH_部门客户  As String = "D:\3.代理业务\1.贺州市望宝山石材有限公司\17.凭证自动化数据\基础材料\自用整理数据-部门客户.xlsx"

Private Const 目标公司       As String = "贺州市望宝山石材有限公司"

'==============================================================================
' 主入口：按顺序执行全部步骤
'==============================================================================
Public Sub Main_银承PDF版()
    Call Step1_初始化
    Call Step2_筛选行并选择部门
    Call Step3_生成银承凭证
    Call Step4_凭证检查
    MsgBox "全部步骤执行完毕！", vbInformation, "银承作账"
End Sub

'==============================================================================
' Step1：初始化——复制三张基础表，新建"待添加客户"表
'==============================================================================
Public Sub Step1_初始化()
    Dim wb As Workbook
    Set wb = ActiveWorkbook

    ' ── 定义要复制的三张表（源文件路径、源Sheet名、目标Sheet名）
    Dim srcPaths(1 To 3)  As String
    Dim srcSheets(1 To 3) As String
    Dim dstSheets(1 To 3) As String

    srcPaths(1) = PATH_凭证模板 : srcSheets(1) = "sheet1（名称勿改）" : dstSheets(1) = "标准凭证模板"
    srcPaths(2) = PATH_客户辅助 : srcSheets(2) = "Sheet1" : dstSheets(2) = "辅助核算客户"
    srcPaths(3) = PATH_部门客户 : srcSheets(3) = "Sheet1" : dstSheets(3) = "辅助核算部门"

    Dim i As Integer
    For i = 1 To 3
        ' 删除同名旧表
        Call DeleteSheetIfExists(wb, dstSheets(i))

        ' 打开源文件（只读），复制Sheet，关闭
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

    ' ── 新建"待添加客户"表（若已存在先删除）
    Call DeleteSheetIfExists(wb, "待添加客户")
    wb.Sheets.Add After:=wb.Sheets(wb.Sheets.Count)
    wb.Sheets(wb.Sheets.Count).Name = "待添加客户"

    MsgBox "Step1 初始化完成！", vbInformation, "银承作账"
End Sub

'==============================================================================
' Step2：筛选"提取结果"表行 + 新增部门列 + 弹窗选择部门
'==============================================================================
Public Sub Step2_筛选行并选择部门()
    Dim wb  As Workbook
    Dim ws  As Worksheet
    Set wb = ActiveWorkbook
    Set ws = wb.Sheets("提取结果")

    ' ── 2-1：删除 I列和J列都不是目标公司的行（只要有一个是目标公司就保留）
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row

    Dim r As Long
    For r = lastRow To 2 Step -1
        Dim valI As String
        Dim valJ As String
        valI = Trim(ws.Cells(r, 9).Value)  ' I列
        valJ = Trim(ws.Cells(r, 10).Value) ' J列
        If valI <> 目标公司 And valJ <> 目标公司 Then
            ws.Rows(r).Delete
        End If
    Next r

    ' ── 2-2：在O列（15）、P列（16）增加表头
    ws.Cells(1, 15).Value = "部门编码"
    ws.Cells(1, 16).Value = "部门名称"

    ' ── 2-3：弹出部门选择窗口
    Dim wsDept As Worksheet
    Set wsDept = wb.Sheets("辅助核算部门")

    ' 收集部门名称（B列，从第2行起到最后一行）
    Dim deptLastRow As Long
    deptLastRow = wsDept.Cells(wsDept.Rows.Count, 2).End(xlUp).Row
    Dim deptNames() As String
    Dim deptCodes() As String
    Dim deptCount As Integer
    deptCount = 0

    Dim d As Long
    For d = 2 To deptLastRow
        Dim dn As String
        dn = Trim(wsDept.Cells(d, 2).Value)
        If dn <> "" Then
            deptCount = deptCount + 1
            ReDim Preserve deptNames(1 To deptCount)
            ReDim Preserve deptCodes(1 To deptCount)
            deptNames(deptCount) = dn
            deptCodes(deptCount) = Trim(wsDept.Cells(d, 1).Value)
        End If
    Next d

    If deptCount = 0 Then
        MsgBox "辅助核算部门表B列无数据，请检查！", vbCritical, "Step2"
        Exit Sub
    End If

    ' 用InputBox+列表方式让用户选择
    Dim prompt As String
    prompt = "您是在为哪个采区做银承凭证？请选择。" & vbCrLf & vbCrLf
    Dim k As Integer
    For k = 1 To deptCount
        prompt = prompt & k & "、" & deptNames(k) & vbCrLf
    Next k
    prompt = prompt & vbCrLf & "请输入序号（1-" & deptCount & "）："

    Dim sel As String
    Dim selIdx As Integer
    Do
        sel = InputBox(prompt, "选择采区部门")
        If sel = "" Then
            MsgBox "已取消，部门列未填写。", vbExclamation, "Step2"
            Exit Sub
        End If
        If IsNumeric(sel) Then
            selIdx = CInt(sel)
            If selIdx >= 1 And selIdx <= deptCount Then Exit Do
        End If
        MsgBox "请输入 1 到 " & deptCount & " 之间的序号。", vbExclamation, "Step2"
    Loop

    Dim chosenCode As String
    Dim chosenName As String
    chosenCode = deptCodes(selIdx)
    chosenName = deptNames(selIdx)

    ' ── 2-4：将选定部门编码和名称填入所有数据行
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For r = 2 To lastRow
        ws.Cells(r, 15).Value = chosenCode ' O列
        ws.Cells(r, 16).Value = chosenName ' P列
    Next r

    MsgBox "Step2 完成！已选择：" & chosenName & "（" & chosenCode & "）", vbInformation, "银承作账"
End Sub

'==============================================================================
' Step3：生成银承凭证
'==============================================================================
Public Sub Step3_生成银承凭证()
    Dim wb   As Workbook
    Dim wsRes As Worksheet  ' 提取结果
    Dim wsTpl As Worksheet  ' 标准凭证模板
    Set wb    = ActiveWorkbook
    Set wsRes = wb.Sheets("提取结果")
    Set wsTpl = wb.Sheets("标准凭证模板")

    ' ── 弹出记账日期输入框（仅一次，所有凭证共用同一个记账日期）
    Dim inputDate As String
    Do
        Dim dateRet As Variant
        dateRet = Application.InputBox("请输入记账日期", "记账日期", Format(Date, "YYYY-MM-DD"), Type:=2)
        If TypeName(dateRet) = "Boolean" Then
            MsgBox "已取消，凭证未生成。", vbExclamation, "Step3"
            Exit Sub
        End If
        inputDate = Trim(CStr(dateRet))
        ' 简单验证格式
        If Len(inputDate) = 10 And Mid(inputDate, 5, 1) = "-" And Mid(inputDate, 8, 1) = "-" Then
            Exit Do
        End If
        MsgBox "日期格式错误，请按 YYYY-MM-DD 输入！", vbExclamation, "记账日期"
    Loop

    ' ── 找到凭证模板写入起始行（第3行是表头，从第4行起写数据；找已有数据末尾）
    Dim tplNextRow As Long
    tplNextRow = wsTpl.Cells(wsTpl.Rows.Count, 1).End(xlUp).Row + 1
    If tplNextRow < 4 Then tplNextRow = 4

    ' ── 逐行处理提取结果
    Dim resLastRow As Long
    resLastRow = wsRes.Cells(wsRes.Rows.Count, 1).End(xlUp).Row

    Dim r As Long
    For r = 2 To resLastRow
        ' 读取提取结果各列
        Dim 票据号码    As String : 票据号码    = Trim(wsRes.Cells(r, 1).Value)  ' A
        Dim 出票人      As String : 出票人      = Trim(wsRes.Cells(r, 2).Value)  ' B
        Dim 收款人      As String : 收款人      = Trim(wsRes.Cells(r, 3).Value)  ' C
        Dim 承兑人      As String : 承兑人      = Trim(wsRes.Cells(r, 4).Value)  ' D
        Dim 票据金额    As Double : 票据金额    = ToDouble(wsRes.Cells(r, 5).Value) ' E
        Dim 提示付款人  As String : 提示付款人  = Trim(wsRes.Cells(r, 6).Value)  ' F
        Dim 付款日期    As String : 付款日期    = Trim(wsRes.Cells(r, 7).Value)  ' G
        Dim 背书序号    As String : 背书序号    = Trim(wsRes.Cells(r, 8).Value)  ' H
        Dim 背书人      As String : 背书人      = Trim(wsRes.Cells(r, 9).Value)  ' I
        Dim 被背书人    As String : 被背书人    = Trim(wsRes.Cells(r, 10).Value) ' J
        Dim 背书日期    As String : 背书日期    = Trim(wsRes.Cells(r, 11).Value) ' K
        Dim 部门编码    As String : 部门编码    = Trim(wsRes.Cells(r, 15).Value) ' O
        Dim 部门名称    As String : 部门名称    = Trim(wsRes.Cells(r, 16).Value) ' P

        ' ── 判断凭证类型
        Dim fVal As String : fVal = Trim(wsRes.Cells(r, 6).Value) ' F列=提示付款人名称
        Dim iVal As String : iVal = 背书人

        If fVal <> "" Then
            ' 4.2：F不为空 → 先"收银承汇票"，再"银承到期付款"
            tplNextRow = Write_收银承汇票(wsTpl, tplNextRow, inputDate, _
                票据号码, 出票人, 收款人, 承兑人, 票据金额, 提示付款人, 付款日期, _
                背书序号, 背书人, 被背书人, 背书日期, 部门编码, 部门名称)
            tplNextRow = Write_银承到期付款(wsTpl, tplNextRow, inputDate, _
                票据号码, 出票人, 收款人, 承兑人, 票据金额, 提示付款人, 付款日期, _
                背书序号, 背书人, 被背书人, 背书日期, 部门编码, 部门名称)

        ElseIf fVal = "" And iVal <> 目标公司 Then
            ' 4.3：F为空 且 I列≠目标公司 → 收银承汇票
            tplNextRow = Write_收银承汇票(wsTpl, tplNextRow, inputDate, _
                票据号码, 出票人, 收款人, 承兑人, 票据金额, 提示付款人, 付款日期, _
                背书序号, 背书人, 被背书人, 背书日期, 部门编码, 部门名称)

        ElseIf fVal = "" And iVal = 目标公司 Then
            ' 4.4：F为空 且 I列=目标公司 → 转让银承汇票
            tplNextRow = Write_转让银承汇票(wsTpl, tplNextRow, inputDate, _
                票据号码, 出票人, 收款人, 承兑人, 票据金额, 提示付款人, 付款日期, _
                背书序号, 背书人, 被背书人, 背书日期, 部门编码, 部门名称, wsRes, r)
        End If
    Next r

    MsgBox "Step3 凭证生成完毕！", vbInformation, "银承作账"
End Sub

'==============================================================================
' 写入"收银承汇票"凭证（借：应收票据 贷：应收账款），返回下一写入行号
'==============================================================================
Private Function Write_收银承汇票( _
    wsTpl As Worksheet, startRow As Long, inputDate As String, _
    票据号码 As String, 出票人 As String, 收款人 As String, 承兑人 As String, _
    票据金额 As Double, 提示付款人 As String, 付款日期 As String, _
    背书序号 As String, 背书人 As String, 被背书人 As String, 背书日期 As String, _
    部门编码 As String, 部门名称 As String) As Long

    Dim r As Long : r = startRow

    ' 借方：应收票据（第一行填日期和"记"）
    Dim 摘要借 As String
    摘要借 = 部门名称 & "-" & 背书日期 & "收" & 背书人 & "银承" & 票据号码
    wsTpl.Cells(r, 1).Value  = inputDate   ' A 记账日期
    wsTpl.Cells(r, 2).Value  = "记"         ' B 凭证字号
    wsTpl.Cells(r, 6).Value  = 摘要借       ' F 摘要
    wsTpl.Cells(r, 7).Value  = "112101"     ' G 科目编码
    wsTpl.Cells(r, 8).Value  = "银行承兑汇票" ' H 科目名称
    wsTpl.Cells(r, 12).Value = "RMB"        ' L 币别编码
    wsTpl.Cells(r, 13).Value = "人民币"     ' M 币别名称
    wsTpl.Cells(r, 14).Value = 1            ' N 汇率
    wsTpl.Cells(r, 15).Value = 票据金额     ' O 原币金额
    wsTpl.Cells(r, 16).Value = 票据金额     ' P 借方
    wsTpl.Cells(r, 19).Value = 背书人       ' S 辅助核算客户名称
    wsTpl.Cells(r, 22).Value = 部门编码     ' V 辅助核算部门编码
    wsTpl.Cells(r, 23).Value = 部门名称     ' W 辅助核算部门名称
    r = r + 1

    ' 贷方：应收账款
    Dim 摘要贷 As String
    摘要贷 = 部门名称 & "-" & 背书日期 & "收" & 背书人 & "银承" & 票据号码
    wsTpl.Cells(r, 6).Value  = 摘要贷       ' F
    wsTpl.Cells(r, 7).Value  = "112201"     ' G
    wsTpl.Cells(r, 8).Value  = "单位"       ' H
    wsTpl.Cells(r, 12).Value = "RMB"
    wsTpl.Cells(r, 13).Value = "人民币"
    wsTpl.Cells(r, 14).Value = 1
    wsTpl.Cells(r, 15).Value = 票据金额     ' O
    wsTpl.Cells(r, 17).Value = 票据金额     ' Q 贷方
    wsTpl.Cells(r, 19).Value = 背书人       ' S
    wsTpl.Cells(r, 22).Value = 部门编码     ' V
    wsTpl.Cells(r, 23).Value = 部门名称     ' W
    r = r + 1

    Write_收银承汇票 = r
End Function

'==============================================================================
' 写入"转让银承汇票"凭证（借：应付账款 贷：应付票据），返回下一写入行号
' wsRes/curRow 用于找同票据号码另一行的 I列值（2.2.2）
'==============================================================================
Private Function Write_转让银承汇票( _
    wsTpl As Worksheet, startRow As Long, inputDate As String, _
    票据号码 As String, 出票人 As String, 收款人 As String, 承兑人 As String, _
    票据金额 As Double, 提示付款人 As String, 付款日期 As String, _
    背书序号 As String, 背书人 As String, 被背书人 As String, 背书日期 As String, _
    部门编码 As String, 部门名称 As String, _
    wsRes As Worksheet, curRow As Long) As Long

    Dim r As Long : r = startRow

    ' 借方：应付账款
    Dim 摘要借 As String
    摘要借 = 部门名称 & "-" & 背书日期 & "向" & 被背书人 & "转让银承" & 票据号码
    wsTpl.Cells(r, 1).Value  = inputDate
    wsTpl.Cells(r, 2).Value  = "记"
    wsTpl.Cells(r, 6).Value  = 摘要借
    wsTpl.Cells(r, 7).Value  = "220201"
    wsTpl.Cells(r, 8).Value  = "单位"
    wsTpl.Cells(r, 12).Value = "RMB"
    wsTpl.Cells(r, 13).Value = "人民币"
    wsTpl.Cells(r, 14).Value = 1
    wsTpl.Cells(r, 15).Value = 票据金额
    wsTpl.Cells(r, 16).Value = 票据金额     ' P 借方
    wsTpl.Cells(r, 19).Value = 被背书人     ' S
    wsTpl.Cells(r, 22).Value = 部门编码
    wsTpl.Cells(r, 23).Value = 部门名称
    r = r + 1

    ' 贷方：应付票据（2.2.2：S列填同票据号码另一行的I列值）
    Dim 摘要贷 As String
    摘要贷 = 部门名称 & "-" & 背书日期 & "向" & 被背书人 & "转让银承" & 票据号码

    ' 找同票据号码的另一行
    Dim peerI As String
    peerI = FindPeerIValue(wsRes, curRow, 票据号码)

    wsTpl.Cells(r, 6).Value  = 摘要贷
    wsTpl.Cells(r, 7).Value  = "112101"
    wsTpl.Cells(r, 8).Value  = "银行承兑汇票"
    wsTpl.Cells(r, 12).Value = "RMB"
    wsTpl.Cells(r, 13).Value = "人民币"
    wsTpl.Cells(r, 14).Value = 1
    wsTpl.Cells(r, 15).Value = 票据金额
    wsTpl.Cells(r, 17).Value = 票据金额     ' Q 贷方
    wsTpl.Cells(r, 19).Value = peerI        ' S（同票据号码另一行的I列）
    wsTpl.Cells(r, 22).Value = 部门编码
    wsTpl.Cells(r, 23).Value = 部门名称
    r = r + 1

    Write_转让银承汇票 = r
End Function

'==============================================================================
' 写入"银承到期付款"凭证（借：应收账款 贷：应付票据），返回下一写入行号
'==============================================================================
Private Function Write_银承到期付款( _
    wsTpl As Worksheet, startRow As Long, inputDate As String, _
    票据号码 As String, 出票人 As String, 收款人 As String, 承兑人 As String, _
    票据金额 As Double, 提示付款人 As String, 付款日期 As String, _
    背书序号 As String, 背书人 As String, 被背书人 As String, 背书日期 As String, _
    部门编码 As String, 部门名称 As String) As Long

    Dim r As Long : r = startRow

    ' 借方：应收账款
    Dim 摘要借 As String
    摘要借 = 部门名称 & "-" & 付款日期 & "银承到期向" & 承兑人 & "提示付款" & 票据号码
    wsTpl.Cells(r, 1).Value  = inputDate
    wsTpl.Cells(r, 2).Value  = "记"
    wsTpl.Cells(r, 6).Value  = 摘要借
    wsTpl.Cells(r, 7).Value  = "122101"
    wsTpl.Cells(r, 8).Value  = "单位"
    wsTpl.Cells(r, 12).Value = "RMB"
    wsTpl.Cells(r, 13).Value = "人民币"
    wsTpl.Cells(r, 14).Value = 1
    wsTpl.Cells(r, 15).Value = 票据金额
    wsTpl.Cells(r, 16).Value = 票据金额     ' P 借方
    wsTpl.Cells(r, 19).Value = 承兑人       ' S（提取结果D列）
    wsTpl.Cells(r, 22).Value = 部门编码
    wsTpl.Cells(r, 23).Value = 部门名称
    r = r + 1

    ' 贷方：应付票据
    Dim 摘要贷 As String
    摘要贷 = 部门名称 & "-" & 背书日期 & "向" & 被背书人 & "转让银承" & 票据号码
    wsTpl.Cells(r, 6).Value  = 摘要贷
    wsTpl.Cells(r, 7).Value  = "112101"
    wsTpl.Cells(r, 8).Value  = "银行承兑汇票"
    wsTpl.Cells(r, 12).Value = "RMB"
    wsTpl.Cells(r, 13).Value = "人民币"
    wsTpl.Cells(r, 14).Value = 1
    wsTpl.Cells(r, 15).Value = 票据金额
    wsTpl.Cells(r, 17).Value = 票据金额     ' Q 贷方
    wsTpl.Cells(r, 19).Value = 背书人       ' S（提取结果I列）
    wsTpl.Cells(r, 22).Value = 部门编码
    wsTpl.Cells(r, 23).Value = 部门名称
    r = r + 1

    Write_银承到期付款 = r
End Function

'==============================================================================
' Step4：凭证检查——S列匹配辅助核算客户，填R列编码；未匹配行标黄+记录到"待添加客户"
'==============================================================================
Public Sub Step4_凭证检查()
    Dim wb     As Workbook
    Dim wsTpl  As Worksheet
    Dim wsCust As Worksheet
    Dim wsPend As Worksheet
    Set wb     = ActiveWorkbook
    Set wsTpl  = wb.Sheets("标准凭证模板")
    Set wsCust = wb.Sheets("辅助核算客户")
    Set wsPend = wb.Sheets("待添加客户")

    ' 读取辅助核算客户表（A列=编码, B列=名称），建字典
    Dim custLastRow As Long
    custLastRow = wsCust.Cells(wsCust.Rows.Count, 2).End(xlUp).Row

    ' 用Dictionary模拟字典（键=客户名称, 值=客户编码）
    Dim custDict As Object
    Set custDict = CreateObject("Scripting.Dictionary")
    Dim ci As Long
    For ci = 2 To custLastRow
        Dim cName As String : cName = Trim(wsCust.Cells(ci, 2).Value)
        Dim cCode As String : cCode = Trim(wsCust.Cells(ci, 1).Value)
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
        sVal = Trim(wsTpl.Cells(tr, 19).Value) ' S列
        If sVal = "" Then GoTo NextTplRow

        If custDict.Exists(sVal) Then
            wsTpl.Cells(tr, 18).Value = custDict(sVal) ' R列填编码
        Else
            ' 标黄整行
            wsTpl.Rows(tr).Interior.Color = RGB(255, 255, 0)
            ' 复制到"待添加客户"（去重：检查是否已记录）
            Dim alreadyIn As Boolean : alreadyIn = False
            Dim pr As Long
            For pr = 2 To pendNextRow - 1
                If Trim(wsPend.Cells(pr, 1).Value) = sVal Then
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

    MsgBox "Step4 凭证检查完毕！", vbInformation, "银承作账"
End Sub

'==============================================================================
' 辅助：找同票据号码、不同行的 I列（背书人）值
'==============================================================================
Private Function FindPeerIValue(wsRes As Worksheet, curRow As Long, 票据号码 As String) As String
    Dim lastRow As Long
    lastRow = wsRes.Cells(wsRes.Rows.Count, 1).End(xlUp).Row
    Dim r As Long
    For r = 2 To lastRow
        If r <> curRow Then
            If Trim(wsRes.Cells(r, 1).Value) = 票据号码 Then
                FindPeerIValue = Trim(wsRes.Cells(r, 9).Value)
                Exit Function
            End If
        End If
    Next r
    FindPeerIValue = "" ' 找不到返回空
End Function

'==============================================================================
' 辅助：删除工作簿中指定名称的Sheet（若存在）
'==============================================================================
Private Sub DeleteSheetIfExists(wb As Workbook, sheetName As String)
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
Private Function ToDouble(v As Variant) As Double
    On Error Resume Next
    ToDouble = CDbl(v)
    On Error GoTo 0
End Function
