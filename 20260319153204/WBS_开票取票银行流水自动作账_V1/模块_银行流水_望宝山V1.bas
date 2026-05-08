Option Explicit

'=======================
' 模块：银行流水
'=======================

Public Sub 仅处理银行流水凭证_V1()
    On Error GoTo EH

    Dim wb As Workbook
    Set wb = 获取业务工作簿()

    If Not 工作表存在(wb, WBS_SHT_TEMPLATE) Then 初始化工作簿_V1

    Application.ScreenUpdating = False

    清空工作表 wb, WBS_SHT_BANK
    重置银行流水表头 wb

    加载全部银行文件 wb
    标准化银行流水表 wb
    生成银行流水凭证 wb

    填充币种列 wb
    匹配客户辅助核算 wb
    匹配部门辅助核算 wb
    应用银行科目规则 wb
    银行流水_执行43后44修正 wb
    银行流水_执行往来列清理规则 wb
    银行流水_执行合顺工资科目修正 wb
    银行流水之核对内部往来
    银行流水_执行银行关键词科目修正 wb
    标准凭证模板_标记浅黄色行 wb

    Application.ScreenUpdating = True
    MsgBox "银行流水凭证处理完成", vbInformation
    Exit Sub

EH:
    Application.ScreenUpdating = True
    MsgBox "银行流水处理失败: " & Err.Number & " - " & Err.Description, vbCritical
End Sub

Private Sub 加载全部银行文件(wb As Workbook)
    Dim fileName As String
    Dim bankType As String
    Dim ext As String
    Dim fileCount As Long
    Dim processedCount As Long
    Dim fso As Object
    Dim folder As Object
    Dim file As Object

    fileCount = 0
    processedCount = 0

    ' 使用 FileSystemObject 获取文件列表（更可靠）
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set folder = fso.GetFolder(WBS_PATH_BANK_DIR)

    Debug.Print "===== 开始加载银行文件 ====="
    Debug.Print "目录: " & WBS_PATH_BANK_DIR

    For Each file In folder.Files
        fileName = file.Name
        fileCount = fileCount + 1
        ext = LCase$(Mid$(fileName, InStrRev(fileName, ".") + 1))

        Debug.Print "找到文件(" & fileCount & "): " & fileName & " (扩展名: " & ext & ")"

        If ext = "xls" Or ext = "xlsx" Or ext = "xlsm" Then
            bankType = 银行流水_识别银行类型(fileName)
            If bankType = "" Then bankType = "AUTO"
            Debug.Print "  -> 识别银行类型: " & bankType & "，开始处理..."
            加载单个银行文件 wb, fileName, bankType
            processedCount = processedCount + 1
            Debug.Print "  -> 处理完成"
        Else
            Debug.Print "  -> 跳过（非Excel文件）"
        End If
    Next file

    Debug.Print "===== 加载完成 ====="
    Debug.Print "共找到 " & fileCount & " 个文件，处理了 " & processedCount & " 个Excel文件"
    MsgBox "共找到 " & fileCount & " 个文件，处理了 " & processedCount & " 个Excel文件", vbInformation
End Sub

Private Function 银行流水_识别银行类型(ByVal fileName As String) As String
    Select Case LCase$(Left$(Trim$(fileName), 5))
        Case "bm001": 银行流水_识别银行类型 = "DONGYING"
        Case "bm002": 银行流水_识别银行类型 = "GLBANK2"
        Case "bm007": 银行流水_识别银行类型 = "ICBC"
        Case "bm008": 银行流水_识别银行类型 = "GLBANK1"
        Case "bm010": 银行流水_识别银行类型 = "BBWB"
        Case "bm011": 银行流水_识别银行类型 = "GLBANK1"
        Case "bm013": 银行流水_识别银行类型 = "CCB"
        Case "bm016": 银行流水_识别银行类型 = "GLBANK1"
        Case "bm017": 银行流水_识别银行类型 = "CCB"
        Case "bm018": 银行流水_识别银行类型 = "BOC"
        Case "bm019": 银行流水_识别银行类型 = "GLBANK1"
        Case "bm021": 银行流水_识别银行类型 = "BOC"
        Case "bm022": 银行流水_识别银行类型 = "ABC"
        Case "bm023": 银行流水_识别银行类型 = "ABC"
        Case "bm024": 银行流水_识别银行类型 = "BOC"
        Case "bm025": 银行流水_识别银行类型 = "GXRC"
        Case "bm028": 银行流水_识别银行类型 = "PSBC"
        Case Else: 银行流水_识别银行类型 = ""
    End Select
End Function

Private Sub 加载单个银行文件(wbTarget As Workbook, fileName As String, bankType As String)
    On Error GoTo EH

    Dim fullPath As String
    fullPath = WBS_PATH_BANK_DIR & fileName
    If Dir(fullPath) = "" Then Exit Sub

    Dim wb As Workbook, ws As Worksheet
    Set wb = Workbooks.Open(fullPath, ReadOnly:=True)
    Set ws = wb.Worksheets(1)

    Select Case UCase$(bankType)
        Case "BOC"
            解析_中国银行 wbTarget, ws, fileName
        Case Else
            解析_通用银行 wbTarget, ws, fileName, UCase$(bankType)
    End Select

SAFE_EXIT:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    On Error GoTo 0
    Exit Sub

EH:
    Resume SAFE_EXIT
End Sub

Private Sub 解析_中国银行(wbTarget As Workbook, wsSrc As Worksheet, fileName As String)
    Dim colDate As Long
    Dim lastRow As Long
    Dim r As Long

    colDate = 查找表头列(wsSrc, 9, Array("交易日期"))
    If colDate = 0 Then colDate = 2

    lastRow = wsSrc.Cells(wsSrc.Rows.Count, colDate).End(xlUp).Row

    For r = 10 To lastRow
        Dim trxDate As Variant, amt As Double, income As Double, expense As Double
        Dim cpName As String, cpAcct As String, summary As String
        Dim rawName As String, rawAcct As String
        Dim dVal As String, fVal As String, jVal As String, eVal As String, iVal As String
        Dim nameBeforeDash As String, acctBeforeDash As String
        Dim xVal As String, yVal As String, zVal As String

        trxDate = wsSrc.Cells(r, colDate).Value
        amt = 转金额(wsSrc.Cells(r, "N").Value)

        If amt >= 0 Then
            income = amt: expense = 0
        Else
            income = 0: expense = Abs(amt)
        End If

        dVal = Trim$(CStr(wsSrc.Cells(r, "D").Text))
        fVal = Trim$(CStr(wsSrc.Cells(r, "F").Text))
        jVal = Trim$(CStr(wsSrc.Cells(r, "J").Text))
        eVal = Trim$(CStr(wsSrc.Cells(r, "E").Text))
        iVal = Trim$(CStr(wsSrc.Cells(r, "I").Text))

        rawName = dVal & "/" & fVal & "-" & jVal
        rawAcct = eVal & "-" & iVal

        xVal = Trim$(CStr(wsSrc.Cells(r, "X").Value))
        yVal = Trim$(CStr(wsSrc.Cells(r, "Y").Value))
        zVal = Trim$(CStr(wsSrc.Cells(r, "Z").Value))
        If yVal = "" And zVal = "" Then
            summary = xVal
        ElseIf yVal = zVal Then
            summary = zVal
        Else
            summary = Trim$(yVal & IIf(yVal <> "" And zVal <> "", " ", "") & zVal)
        End If

        If InStr(rawName, "-") > 0 Then
            nameBeforeDash = Split(rawName, "-")(0)
        Else
            nameBeforeDash = rawName
        End If

        If InStr(rawAcct, "-") > 0 Then
            acctBeforeDash = Split(rawAcct, "-")(0)
        Else
            acctBeforeDash = rawAcct
        End If

        If income <> 0 Then
            If InStr(nameBeforeDash, "/") > 0 Then
                cpName = Split(nameBeforeDash, "/")(1)
            Else
                cpName = nameBeforeDash
            End If
            cpAcct = acctBeforeDash
        Else
            If InStr(rawName, "-") > 0 Then
                cpName = Split(rawName, "-")(1)
            Else
                cpName = rawName
            End If

            If InStr(rawAcct, "-") > 0 Then
                cpAcct = Split(rawAcct, "-")(1)
            Else
                cpAcct = rawAcct
            End If
        End If

        If InStr(cpName, "承兑汇票") > 0 Or InStr(cpName, "电子银承") > 0 Then
            If InStr(nameBeforeDash, "/") > 0 Then
                cpName = Split(nameBeforeDash, "/")(0)
            Else
                cpName = nameBeforeDash
            End If
        End If

        追加银行流水行 wbTarget, trxDate, income, expense, cpName, cpAcct, summary, Left$(fileName, 5)
    Next r
End Sub

Private Sub 解析_通用银行(wbTarget As Workbook, wsSrc As Worksheet, fileName As String, bankType As String)
    Dim headerRow As Long, startRow As Long
    headerRow = 1: startRow = 2

    Select Case bankType
        Case "ABC": headerRow = 3: startRow = 4
        Case "ICBC": headerRow = 2: startRow = 3
        Case "CCB": headerRow = 1: startRow = 2
        Case "PSBC": headerRow = 1: startRow = 2
        Case "GXRC": headerRow = 4: startRow = 5
        Case "BBWB": headerRow = 3: startRow = 4
        Case "GLBANK1": headerRow = 2: startRow = 3
        Case "GLBANK2": headerRow = 1: startRow = 2
        Case "DONGYING": headerRow = 1: startRow = 2
    End Select

    Dim colDate As Long
    Dim colIn As Long
    Dim colOut As Long
    Dim colName As Long
    Dim colAcct As Long
    Dim colS1 As Long
    Dim colS2 As Long
    Dim colS3 As Long

    colDate = 查找表头列(wsSrc, headerRow, Array("交易日期", "交易时间", "记账日期"))
    colIn = 查找表头列(wsSrc, headerRow, Array("收入金额", "转入金额", "收入", "贷方金额", "贷"))
    colOut = 查找表头列(wsSrc, headerRow, Array("支出金额", "转出金额", "支出", "支取", "借方金额", "借"))
    colName = 查找表头列(wsSrc, headerRow, Array("对方户名", "对方单位"))
    colAcct = 查找表头列(wsSrc, headerRow, Array("对方账号"))

    If UCase$(bankType) = "GXRC" Then
        colS1 = 查找表头列(wsSrc, headerRow, Array("摘要"))
        colS2 = 查找表头列(wsSrc, headerRow, Array("附言"))
        colS3 = 0
    Else
        colS1 = 查找表头列(wsSrc, headerRow, Array("摘要", "交易用途", "用途", "备注", "附言", "付款用途", "注明"))
        colS2 = 查找表头列(wsSrc, headerRow, Array("用途", "备注", "付款用途", "附言", "股东"))
        colS3 = 查找表头列(wsSrc, headerRow, Array("股东"))
    End If

    Dim fixedSubCode As String
    Dim fixedSubName As String

    Select Case LCase$(fileName)
        Case "bm025-公司本部-5329.xls"
            fixedSubCode = "10020101"
            fixedSubName = "5329-桂东农合行东水分理处"
        Case "bm025-公司本部-8409.xls"
            fixedSubCode = "10020202"
            fixedSubName = "8409-桂东农合行平桂支行"
        Case Else
            fixedSubCode = ""
            fixedSubName = ""
    End Select


    Dim lastRow As Long
    lastRow = wsSrc.Cells(wsSrc.Rows.Count, IIf(colDate > 0, colDate, 1)).End(xlUp).Row

    Dim r As Long
    For r = startRow To lastRow
        If 整行是否为空(wsSrc, r, 1, wsSrc.UsedRange.Columns.Count) Then GoTo NEXT_ROW

        Dim trxDate As Variant, income As Double, expense As Double
        Dim cpName As String, cpAcct As String, summary As String

        trxDate = IIf(colDate > 0, wsSrc.Cells(r, colDate).Value, "")
        income = IIf(colIn > 0, 转金额(wsSrc.Cells(r, colIn).Value), 0)
        expense = IIf(colOut > 0, 转金额(wsSrc.Cells(r, colOut).Value), 0)
        cpName = IIf(colName > 0, Trim$(CStr(wsSrc.Cells(r, colName).Text)), "")
        cpAcct = IIf(colAcct > 0, Trim$(CStr(wsSrc.Cells(r, colAcct).Text)), "")

        summary = ""
        If colS1 > 0 Then summary = Trim$(CStr(wsSrc.Cells(r, colS1).Value))

        Dim s2Text As String, s3Text As String
        s2Text = ""
        s3Text = ""
        If colS2 > 0 Then s2Text = Trim$(CStr(wsSrc.Cells(r, colS2).Value))
        If colS3 > 0 Then s3Text = Trim$(CStr(wsSrc.Cells(r, colS3).Value))

        If s2Text <> "" Then
            If summary <> "" Then
                summary = summary & " " & s2Text
            Else
                summary = s2Text
            End If
        End If

        If s3Text <> "" Then
            If summary <> "" Then
                summary = summary & " " & s3Text
            Else
                summary = s3Text
            End If
        End If

        追加银行流水行 wbTarget, trxDate, income, expense, cpName, cpAcct, summary, Left$(fileName, 5), fixedSubCode, fixedSubName
NEXT_ROW:
    Next r
End Sub


Private Sub 追加银行流水行(wbTarget As Workbook, trxDate As Variant, income As Double, expense As Double, cpName As String, cpAcct As String, summary As String, deptCode As String, Optional fixedSubCode As String = "", Optional fixedSubName As String = "")
    Dim ws As Worksheet, nr As Long

    Set ws = wbTarget.Worksheets(WBS_SHT_BANK)
    nr = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    If nr < 2 Then nr = 2

    ws.Cells(nr, 1).Value = trxDate
    ws.Cells(nr, 2).Value = income
    ws.Cells(nr, 3).Value = expense
    ws.Cells(nr, 4).Value = cpName
    ws.Cells(nr, 5).NumberFormat = "@"
    ws.Cells(nr, 5).Value = CStr(cpAcct)
    ws.Cells(nr, 6).Value = summary
    ws.Cells(nr, 7).Value = deptCode

    If Trim$(fixedSubCode) <> "" Then ws.Cells(nr, 9).Value = fixedSubCode
    If Trim$(fixedSubName) <> "" Then ws.Cells(nr, 10).Value = fixedSubName
End Sub


Private Sub 标准化银行流水表(wb As Workbook)
    Dim ws As Worksheet
    Set ws = wb.Worksheets(WBS_SHT_BANK)

    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow < 2 Then Exit Sub

    Dim mapDeptName As Object, mapDeptSubCode As Object, mapDeptSubName As Object, mapAcctToName As Object
    Set mapDeptName = CreateObject("Scripting.Dictionary")
    Set mapDeptSubCode = CreateObject("Scripting.Dictionary")
    Set mapDeptSubName = CreateObject("Scripting.Dictionary")
    Set mapAcctToName = CreateObject("Scripting.Dictionary")

    Dim wsDept As Worksheet, lastDept As Long, rd As Long
    Dim dCode As String, dName As String, subCode As String, subName As String
    Dim deptAcct As String, deptAcctName As String

    Set wsDept = wb.Worksheets(WBS_SHT_DEPT)
    lastDept = wsDept.Cells(wsDept.Rows.Count, "A").End(xlUp).Row
    For rd = 2 To lastDept
        dCode = Trim$(CStr(wsDept.Cells(rd, "A").Value))
        If dCode <> "" Then
            dName = Trim$(CStr(wsDept.Cells(rd, "B").Value))
            subCode = Trim$(CStr(wsDept.Cells(rd, "G").Value))
            subName = Trim$(CStr(wsDept.Cells(rd, "H").Value))
            mapDeptName(dCode) = dName
            mapDeptSubCode(dCode) = subCode
            mapDeptSubName(dCode) = subName
        End If

        deptAcct = Trim$(CStr(wsDept.Cells(rd, "I").Text))
        deptAcctName = Trim$(CStr(wsDept.Cells(rd, "F").Value))
        If deptAcct <> "" And deptAcctName <> "" Then
            mapAcctToName(deptAcct) = deptAcctName
        End If
    Next rd

    Dim r As Long
    Dim cpAcct As String

    For r = 2 To lastRow
        ws.Cells(r, 1).Value = 标准化日期(ws.Cells(r, 1).Value)
        ws.Cells(r, 2).Value = CDbl(Val(Replace(CStr(ws.Cells(r, 2).Value), ",", "")))
        ws.Cells(r, 3).Value = CDbl(Val(Replace(CStr(ws.Cells(r, 3).Value), ",", "")))
    Next r

    ' 3.4.3：先按“对方账号”(银行流水E列) 匹配 “辅助核算部门”I列，回填“对方户名”(银行流水D列)=辅助核算部门F列
    For r = 2 To lastRow
        cpAcct = Trim$(CStr(ws.Cells(r, 5).Text))
        If mapAcctToName.Exists(cpAcct) Then ws.Cells(r, 4).Value = mapAcctToName(cpAcct)
    Next r

    ' 3.4.5：再按“部门编码”(银行流水G列) 匹配 “辅助核算部门”A列，回填部门名称/科目
    For r = 2 To lastRow
        dCode = Trim$(CStr(ws.Cells(r, 7).Value))
        If mapDeptName.Exists(dCode) Then ws.Cells(r, 8).Value = mapDeptName(dCode)

        ' BM025 特殊：科目代码/科目名称不走部门映射，保留已写入的相关值
        If UCase$(dCode) <> "BM025" Then
            If Trim$(CStr(ws.Cells(r, 9).Value)) = "" And mapDeptSubCode.Exists(dCode) Then ws.Cells(r, 9).Value = mapDeptSubCode(dCode)
            If Trim$(CStr(ws.Cells(r, 10).Value)) = "" And mapDeptSubName.Exists(dCode) Then ws.Cells(r, 10).Value = mapDeptSubName(dCode)
        End If
    Next r

    ws.Columns("A").NumberFormat = "yyyy-mm-dd"
    ws.Columns("B:C").NumberFormat = "0.00"

    排序银行流水表 ws
End Sub

Private Sub 排序银行流水表(ws As Worksheet)
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow < 2 Then Exit Sub

    ws.Range("A1:J" & lastRow).Sort _
        Key1:=ws.Range("G1"), Order1:=xlAscending, _
        Key2:=ws.Range("I1"), Order2:=xlAscending, _
        Key3:=ws.Range("A1"), Order3:=xlAscending, _
        Header:=xlYes
End Sub

Private Sub 生成银行流水凭证(wb As Workbook)

    Dim ws As Worksheet
    Set ws = wb.Worksheets(WBS_SHT_BANK)

    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow < 2 Then Exit Sub

    Dim r As Long
    For r = 2 To lastRow
        Dim dt As Date, inAmt As Double, outAmt As Double
        Dim cpName As String, summary As String, deptCode As String, deptName As String
        Dim subCode As String, subName As String
        Dim descText As String, dtEom As Date, nr As Long

        dt = 标准化日期(ws.Cells(r, 1).Value)
        inAmt = CDbl(Val(ws.Cells(r, 2).Value))
        outAmt = CDbl(Val(ws.Cells(r, 3).Value))
        cpName = Trim(CStr(ws.Cells(r, 4).Value))
        summary = Trim(CStr(ws.Cells(r, 6).Value))
        deptCode = Trim(CStr(ws.Cells(r, 7).Value))
        deptName = Trim(CStr(ws.Cells(r, 8).Value))
        subCode = Trim(CStr(ws.Cells(r, 9).Value))
        subName = Trim(CStr(ws.Cells(r, 10).Value))

        If subCode = "" Then
            If inAmt > 0 Then
                subCode = "112201": subName = "单位"
            Else
                subCode = "220201": subName = "单位"
            End If
        End If

        descText = deptName & "-" & Format(dt, "yyyy-mm-dd") & "-" & cpName & summary
        dtEom = 月末日期(dt)

        nr = 取凭证下一行(wb)
        写凭证行 wb, nr, dtEom, "记", descText, subCode, subName, inAmt, outAmt, (inAmt > 0), deptCode, deptName, ""

        nr = 取凭证下一行(wb)
        If inAmt > 0 Then
            写凭证行 wb, nr, dtEom, "记", descText, "112201", "单位", 0, inAmt, False, deptCode, deptName, cpName, False
        Else
            写凭证行 wb, nr, dtEom, "记", descText, "220201", "单位", outAmt, 0, True, deptCode, deptName, cpName, False
        End If
    Next r
End Sub

Private Sub 银行流水_执行43后44修正(wb As Workbook)
    If Not 工作表存在(wb, WBS_SHT_TEMPLATE) Then Exit Sub

    Dim wsTpl As Worksheet, wsPc As Worksheet, wsStaff As Worksheet
    Dim mapPc As Object, mapStaff As Object
    Dim lastTpl As Long, lastPc As Long, lastStaff As Long
    Dim r As Long
    Dim key As String, fText As String
    Dim pcItem As Variant, staffItem As Variant

    Set wsTpl = wb.Worksheets(WBS_SHT_TEMPLATE)
    Set mapPc = CreateObject("Scripting.Dictionary")
    Set mapStaff = CreateObject("Scripting.Dictionary")

    If 工作表存在(wb, WBS_SHT_PERSON_COMPANY) Then
        Set wsPc = wb.Worksheets(WBS_SHT_PERSON_COMPANY)
        lastPc = wsPc.Cells(wsPc.Rows.Count, "A").End(xlUp).Row
        For r = 2 To lastPc
            key = Trim$(CStr(wsPc.Cells(r, "A").Value))
            If key <> "" Then
                If Not mapPc.Exists(key) Then
                    mapPc(key) = Array(Trim$(CStr(wsPc.Cells(r, "B").Value)), Trim$(CStr(wsPc.Cells(r, "C").Value)))
                End If
            End If
        Next r
    End If

    If 工作表存在(wb, WBS_SHT_STAFF) Then
        Set wsStaff = wb.Worksheets(WBS_SHT_STAFF)
        lastStaff = wsStaff.Cells(wsStaff.Rows.Count, "B").End(xlUp).Row
        For r = 2 To lastStaff
            key = Trim$(CStr(wsStaff.Cells(r, "B").Value))
            If key <> "" Then
                If Not mapStaff.Exists(key) Then
                    mapStaff(key) = Array(Trim$(CStr(wsStaff.Cells(r, "A").Value)), Trim$(CStr(wsStaff.Cells(r, "B").Value)))
                End If
            End If
        Next r
    End If

    lastTpl = wsTpl.Cells(wsTpl.Rows.Count, "F").End(xlUp).Row
    If lastTpl < 4 Then Exit Sub

    ' 4.3
    If mapPc.Count > 0 Then
        For r = 4 To lastTpl
            fText = CStr(wsTpl.Cells(r, "F").Value)
            If InStr(1, fText, "工资", vbTextCompare) = 0 _
               And InStr(1, fText, "费用", vbTextCompare) = 0 _
               And InStr(1, fText, "年终奖", vbTextCompare) = 0 _
               And InStr(1, fText, "福利费", vbTextCompare) = 0 Then

                key = Trim$(CStr(wsTpl.Cells(r, "S").Value))
                If key <> "" Then
                    If mapPc.Exists(key) Then
                        pcItem = mapPc(key)
                        wsTpl.Cells(r, "R").Value = CStr(pcItem(0))
                        wsTpl.Cells(r, "S").Value = CStr(pcItem(1))
                    End If
                End If
            End If
        Next r
    End If

    ' 4.4（严格在 4.3 之后）
    If mapStaff.Count > 0 Then
        For r = 4 To lastTpl
            fText = CStr(wsTpl.Cells(r, "F").Value)
            If InStr(1, fText, "工资", vbTextCompare) = 0 _
               And InStr(1, fText, "年终奖", vbTextCompare) = 0 _
               And InStr(1, fText, "福利费", vbTextCompare) = 0 Then

                key = Trim$(CStr(wsTpl.Cells(r, "S").Value))
                If key <> "" Then
                    If mapStaff.Exists(key) Then
                        staffItem = mapStaff(key)
                        wsTpl.Cells(r, "X").Value = CStr(staffItem(0))
                        wsTpl.Cells(r, "Y").Value = CStr(staffItem(1))
                        wsTpl.Cells(r, "R").Value = ""
                        wsTpl.Cells(r, "S").Value = ""
                        wsTpl.Cells(r, "G").Value = "224102"
                        wsTpl.Cells(r, "H").Value = "个人"
                    End If
                End If
            End If
        Next r
    End If
End Sub

Private Sub 银行流水_执行往来列清理规则(wb As Workbook)
    If Not 工作表存在(wb, WBS_SHT_TEMPLATE) Then Exit Sub

    Dim wsTpl As Worksheet
    Dim lastRow As Long, r As Long
    Dim hVal As String

    Set wsTpl = wb.Worksheets(WBS_SHT_TEMPLATE)
    lastRow = wsTpl.Cells(wsTpl.Rows.Count, "F").End(xlUp).Row
    If lastRow < 4 Then Exit Sub

    For r = 4 To lastRow
        hVal = Trim$(CStr(wsTpl.Cells(r, "H").Value))

        If hVal = "工资" Or hVal = "手续费" Or hVal = "利息收入" Or hVal = "职工福利费" Then
            wsTpl.Cells(r, "R").Value = ""
            wsTpl.Cells(r, "S").Value = ""
            wsTpl.Cells(r, "X").Value = ""
            wsTpl.Cells(r, "Y").Value = ""
        ElseIf hVal = "个人" Then
            wsTpl.Cells(r, "R").Value = ""
            wsTpl.Cells(r, "S").Value = ""
        End If
    Next r
End Sub

Public Sub 银行流水之核对内部往来()
    On Error GoTo EH

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim i As Long, lastRow As Long
    Dim sVal As String, fVal As String
    Dim isMain As Boolean, isAffiliate As Boolean
    Dim hasTaxSocialIns As Boolean, hasSafety As Boolean, hasDept As Boolean
    Dim oldCalc As XlCalculation

    Set wb = 获取业务工作簿()
    If Not 工作表存在(wb, WBS_SHT_TEMPLATE) Then
        MsgBox "未找到“标准凭证模板”工作表。", vbExclamation
        Exit Sub
    End If
    Set ws = wb.Worksheets(WBS_SHT_TEMPLATE)

    lastRow = ws.Cells(ws.Rows.Count, "F").End(xlUp).Row
    If lastRow < 5 Then
        MsgBox "未找到有效数据行。", vbExclamation
        Exit Sub
    End If

    Application.ScreenUpdating = False
    oldCalc = Application.Calculation
    Application.Calculation = xlCalculationManual

    For i = 5 To lastRow
        sVal = Trim$(CStr(ws.Cells(i, "S").Value))
        fVal = CStr(ws.Cells(i, "F").Value)

        isMain = (sVal = "贺州市望宝山石材有限公司")
        isAffiliate = (InStr(1, sVal, "望宝山", vbTextCompare) > 0 And Not isMain) _
                      Or (sVal = "广西贺州市合顺石材有限公司")

        hasTaxSocialIns = (InStr(1, fVal, "税", vbTextCompare) > 0) _
                          Or (InStr(1, fVal, "社", vbTextCompare) > 0) _
                          Or (InStr(1, fVal, "保险", vbTextCompare) > 0)
        hasSafety = (InStr(1, fVal, "安全", vbTextCompare) > 0)
        hasDept = (InStr(1, fVal, "公司本部", vbTextCompare) > 0)

        If isMain Then
            If hasTaxSocialIns And Not hasDept Then
                ws.Cells(i, "G").Value = "122105"
                ws.Cells(i, "H").Value = "采区每月税费"
            ElseIf hasSafety And Not hasDept Then
                ws.Cells(i, "G").Value = "122104"
                ws.Cells(i, "H").Value = "安全生产经费"
            ElseIf Not (hasSafety Or hasTaxSocialIns) And Not hasDept Then
                ws.Cells(i, "G").Value = "122103"
                ws.Cells(i, "H").Value = "公司运营费用"
            End If
        ElseIf isAffiliate Then
            If hasTaxSocialIns And hasDept Then
                ws.Cells(i, "G").Value = "224105"
                ws.Cells(i, "H").Value = "采区每月税费"
            ElseIf hasSafety And hasDept Then
                ws.Cells(i, "G").Value = "224104"
                ws.Cells(i, "H").Value = "安全生产经费"
            ElseIf Not (hasSafety Or hasTaxSocialIns) And hasDept Then
                ws.Cells(i, "G").Value = "224103"
                ws.Cells(i, "H").Value = "公司运营费用"
            ElseIf Not hasDept Then
                ws.Cells(i, "G").Value = "122106"
                ws.Cells(i, "H").Value = "采区内部往来"
            End If
        End If

        If sVal = "贺州市望宝山石材有限公司" And Trim$(CStr(ws.Cells(i, "V").Value)) = "BM025" Then
            ws.Cells(i, "G").Value = "122105"
            ws.Cells(i, "H").Value = "采区每月税费"
        End If
    Next i

    Application.ScreenUpdating = True
    Application.Calculation = oldCalc
    MsgBox "内部往来核对完成！" & vbCrLf & "处理范围：第 5 行 至 第 " & lastRow & " 行", vbInformation
    Exit Sub

EH:
    Application.ScreenUpdating = True
    On Error Resume Next
    Application.Calculation = oldCalc
    On Error GoTo 0
    MsgBox "内部往来核对失败: " & Err.Number & " - " & Err.Description, vbCritical
End Sub

Private Sub 银行流水_执行合顺工资科目修正(wb As Workbook)
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim fValue As String

    If Not 工作表存在(wb, WBS_SHT_TEMPLATE) Then Exit Sub
    Set ws = wb.Worksheets(WBS_SHT_TEMPLATE)

    lastRow = ws.Cells(ws.Rows.Count, "F").End(xlUp).Row
    If lastRow < 4 Then Exit Sub

    For i = 4 To lastRow
        fValue = CStr(ws.Cells(i, "F").Value)

        If Left$(fValue, 2) = "合顺" And Trim$(CStr(ws.Cells(i, "H").Value)) = "工资" Then
            Select Case True
                Case InStr(1, fValue, "左德传", vbTextCompare) > 0
                    ws.Cells(i, "V").Value = "BM003"
                    ws.Cells(i, "W").Value = "合顺左德传"
                Case InStr(1, fValue, "左德亮", vbTextCompare) > 0
                    ws.Cells(i, "V").Value = "BM004"
                    ws.Cells(i, "W").Value = "合顺左德亮2"
                Case InStr(1, fValue, "廖步超", vbTextCompare) > 0
                    ws.Cells(i, "V").Value = "BM006"
                    ws.Cells(i, "W").Value = "合顺左德信"
            End Select
        End If
    Next i
End Sub

Private Sub 银行流水_执行银行关键词科目修正(wb As Workbook)
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim sVal As String

    If Not 工作表存在(wb, WBS_SHT_TEMPLATE) Then Exit Sub
    Set ws = wb.Worksheets(WBS_SHT_TEMPLATE)

    lastRow = ws.Cells(ws.Rows.Count, "F").End(xlUp).Row
    If lastRow < 4 Then Exit Sub

    For i = 4 To lastRow
        sVal = Trim$(CStr(ws.Cells(i, "S").Value))
        If InStr(1, sVal, "银行", vbTextCompare) > 0 Then
            ws.Cells(i, "G").Value = "122101"
        End If
    Next i
End Sub



















