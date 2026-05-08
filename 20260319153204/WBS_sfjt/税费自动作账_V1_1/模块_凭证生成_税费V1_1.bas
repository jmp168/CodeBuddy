'Attribute VB_Name = "模块_凭证生成_税费V1_1"
Option Explicit

Public Sub SFJT_执行税费自动作账_V1_1()
    On Error GoTo EH

    Dim wb As Workbook
    Dim wsTpl As Worksheet, wsTax As Worksheet, wsSocial As Worksheet, wsSafety As Worksheet, wsHousing As Worksheet
    Dim oldDisplayAlerts As Boolean, oldScreenUpdating As Boolean, oldEnableEvents As Boolean
    Dim voucherDate As Date
    Dim prevText As String, prevTwoText As String, prevQuarterText As String
    Dim safetyRowName As String
    Dim totalAmt As Double
    Dim lastColTax As Long, lastColSocial As Long, lastColSafety As Long
    Dim firstLine As Boolean
    Dim summary As String
    Dim actualVoucherCount As Long


    Set wb = SFJT_获取业务工作簿()
    SFJT_校验生成条件 wb

    Set wsTpl = wb.Worksheets(SFJT_SHT_TEMPLATE)
    Set wsTax = wb.Worksheets(SFJT_SHT_TAX_HEADER)
    Set wsSocial = wb.Worksheets(SFJT_SHT_SOCIAL)
    Set wsSafety = wb.Worksheets(SFJT_SHT_SAFETY)
    Set wsHousing = wb.Worksheets(SFJT_SHT_HOUSING)

    oldDisplayAlerts = Application.DisplayAlerts
    oldScreenUpdating = Application.ScreenUpdating
    oldEnableEvents = Application.EnableEvents
    Application.DisplayAlerts = False
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    SFJT_清空模板第4行及以后 wsTpl

    voucherDate = SFJT_上月月末(Date)
    prevText = SFJT_上月文本(Date)
    prevTwoText = SFJT_上两月文本(Date)
    prevQuarterText = SFJT_上季度文本(Date)

    lastColTax = SFJT_最后有效列_多行(wsTax, 3, 6)
    lastColSocial = SFJT_最后有效列_多行(wsSocial, 1, 4)
    lastColSafety = SFJT_最后有效列_多行(wsSafety, 2, 5)
    safetyRowName = SFJT_取首个存在名称(wsSafety, SFJT_SAFETY_FIRST_DATA_ROW, Array("安全生产经费", "每月安全生产经费", "安全生产经费表", "每月价款"))

    ' 1 计提当月出卡收入
    summary = "计提" & prevText & "出卡收入"
    firstLine = True
    SFJT_追加矩阵分录 wsTpl, wsTax, Array("当月出卡收入", "当月出卡销项税"), 2, lastColTax, 3, 4, summary, "112201", "单位", True, voucherDate, firstLine, 0, 0, "KH0892", "仅限计提使用"
    SFJT_追加矩阵分录 wsTpl, wsTax, "当月出卡收入", 2, lastColTax, 3, 4, summary, "60010106", "仅限计提使用", False, voucherDate, firstLine
    SFJT_追加矩阵分录 wsTpl, wsTax, "当月出卡销项税", 2, lastColTax, 3, 4, "计提" & prevText & "出卡收入销项税", "22210102", "销项税额", False, voucherDate, firstLine

    ' 2 计提未交增值税之结转销项
    summary = "计提" & prevText & "应缴增值税之结转销项税额"
    firstLine = True
    SFJT_追加矩阵分录 wsTpl, wsTax, "销项税额", 2, lastColTax, 3, 4, summary, "22210102", "销项税额", True, voucherDate, firstLine
    SFJT_追加矩阵分录 wsTpl, wsTax, "销项税额", 2, lastColTax, 3, 4, summary, "222102", "未交增值税", False, voucherDate, firstLine

    ' 3 计提未交增值税之结转进项
    summary = "计提" & prevText & "应缴增值税之结转进项税额"
    firstLine = True
    SFJT_追加矩阵分录 wsTpl, wsTax, "进项税额", 2, lastColTax, 3, 4, summary, "222102", "未交增值税", True, voucherDate, firstLine
    SFJT_追加矩阵分录 wsTpl, wsTax, "进项税额", 2, lastColTax, 3, 4, summary, "22210101", "进项税额", False, voucherDate, firstLine

    ' 4-9 各类税费
    SFJT_生成税费表头双分录 wsTpl, wsTax, lastColTax, voucherDate, prevText, "城市维护建设税", "应缴城市维护建设税", "6403", "税金及附加", "222105", "城市维护建设税"
    SFJT_生成税费表头双分录 wsTpl, wsTax, lastColTax, voucherDate, prevText, "教育费附加", "应缴教育费附加", "6403", "税金及附加", "222110", "教育费附加"
    SFJT_生成税费表头双分录 wsTpl, wsTax, lastColTax, voucherDate, prevText, "地方教育费附加", "应缴地方教育费附加", "6403", "税金及附加", "222127", "地方教育费附加"
    SFJT_生成税费表头双分录 wsTpl, wsTax, lastColTax, voucherDate, prevText, "资源税", "应缴资源税", "6403", "税金及附加", "222106", "资源税"
    SFJT_生成税费表头双分录 wsTpl, wsTax, lastColTax, voucherDate, prevText, "水土保持补偿费", "应缴水土保持补偿费", "660223", "水土保持补偿费", "222126", "水土保持补偿费"
    SFJT_生成税费表头双分录 wsTpl, wsTax, lastColTax, voucherDate, prevText, "印花税", "应缴印花税", "6403", "税金及附加", "222123", "印花税"

    ' 10 企业所得税
    summary = "计提" & prevQuarterText & "应缴企业所得税"
    firstLine = True
    SFJT_追加矩阵分录 wsTpl, wsTax, "企业所得税", 2, lastColTax, 3, 4, summary, "680101", "当期所得税费用", True, voucherDate, firstLine
    SFJT_追加矩阵分录 wsTpl, wsTax, "企业所得税", 2, lastColTax, 3, 4, summary, "222104", "企业所得税", False, voucherDate, firstLine

    ' 11 车辆购置税
    SFJT_生成税费表头双分录 wsTpl, wsTax, lastColTax, voucherDate, prevText, "车辆购置税", "应缴车辆购置税", "6403", "税金及附加", "222129", "车辆购置税"

    ' 12 耕地占用税
    SFJT_生成税费表头双分录 wsTpl, wsTax, lastColTax, voucherDate, prevText, "耕地占用税", "应缴耕地占用税", "6403", "税金及附加", "222130", "耕地占用税"

    ' 13 个人所得税计提
    summary = "计提" & prevTwoText & "应代扣代缴个人所得税"
    firstLine = True
    SFJT_追加矩阵分录 wsTpl, wsTax, "个人所得税", 2, lastColTax, 3, 4, summary, "660201", "职工薪酬", True, voucherDate, firstLine
    SFJT_追加矩阵分录 wsTpl, wsTax, "个人所得税", 2, lastColTax, 3, 4, summary, "221101", "工资", False, voucherDate, firstLine
    SFJT_追加矩阵分录 wsTpl, wsTax, "个人所得税", 2, lastColTax, 3, 4, summary, "221101", "工资", True, voucherDate, firstLine
    SFJT_追加矩阵分录 wsTpl, wsTax, "个人所得税", 2, lastColTax, 3, 4, summary, "222114", "个人所得税", False, voucherDate, firstLine

    ' 14 计提洗车费
    summary = "计提" & prevText & "洗车费"
    firstLine = True
    SFJT_追加矩阵分录 wsTpl, wsTax, "洗车费", 2, lastColTax, 3, 4, summary, "660220", "车辆冲洗费", True, voucherDate, firstLine, 0, 0, "", "", 1, 1.13
    SFJT_追加矩阵分录 wsTpl, wsTax, "洗车费", 2, lastColTax, 3, 4, summary, "222117", "待认证进项税", True, voucherDate, firstLine, 0, 0, "", "", (1 - 1 / 1.13), 1
    SFJT_追加矩阵分录 wsTpl, wsTax, "洗车费", 2, lastColTax, 3, 4, summary, "220201", "单位", False, voucherDate, firstLine, 0, 0, "KH1657", "贺州捷通投资管理有限公司"

    ' 15 收洗车费发票
    summary = "公司本部-收到" & prevText & "洗车费发票"
    firstLine = True
    ' 15.1 洗车费（借方）：G=660220，金额/1.13，部门倒序
    SFJT_追加矩阵分录 wsTpl, wsTax, "收到洗车费发票", 2, lastColTax, 3, 4, summary, "660220", "车辆冲洗费", True, voucherDate, firstLine, 0, 0, "", "", 1#, 1.13, SFJT_TAX_HEADER_FIRST_NAME_ROW, True
    ' 15.2 计提进项（借方）：G=22210101，金额*(1-1/1.13)，部门倒序
    SFJT_追加矩阵分录 wsTpl, wsTax, "收到洗车费发票", 2, lastColTax, 3, 4, summary, "22210101", "进项税额", True, voucherDate, firstLine, 0, 0, "", "", (1 - 1 / 1.13), 1#, SFJT_TAX_HEADER_FIRST_NAME_ROW, True
    ' 15.3 应付账款（贷方）：G=220201，R=KH1657，金额倒置（各列相加填一次）
    SFJT_追加矩阵分录 wsTpl, wsTax, "收到洗车费发票", 2, lastColTax, 3, 4, summary, "220201", "单位", False, voucherDate, firstLine, 0, 0, "KH1657", "贺州捷通投资管理有限公司", 1#, 1#, SFJT_TAX_HEADER_FIRST_NAME_ROW, True

    ' 16 推销采矿权收益
    summary = "计提" & prevText & "应交每月价款"
    firstLine = True
    ' 16.1 生产成本（借方）：G=50010105，部门倒序
    SFJT_追加矩阵分录 wsTpl, wsTax, "采矿权收益推销", 2, lastColTax, 3, 4, summary, "50010105", "矿价款-年交", True, voucherDate, firstLine, 0, 0, "", "", 1#, 1#, SFJT_TAX_HEADER_FIRST_NAME_ROW, True
    ' 16.2 摊销（贷方）：G=170201，部门倒序
    SFJT_追加矩阵分录 wsTpl, wsTax, "采矿权收益推销", 2, lastColTax, 3, 4, summary, "170201", "采矿权出让收益", False, voucherDate, firstLine, 0, 0, "", "", 1#, 1#, SFJT_TAX_HEADER_FIRST_NAME_ROW, True

    ' 17 每月价款
    summary = "计提" & prevText & "应交每月价款"
    firstLine = True
    SFJT_追加矩阵分录 wsTpl, wsTax, "每月价款", 2, lastColTax, 3, 4, summary, "50010106", "矿价款-月交", True, voucherDate, firstLine
    SFJT_追加矩阵分录 wsTpl, wsTax, "每月价款", 2, lastColTax, 3, 4, summary, "222128", "矿价款", False, voucherDate, firstLine

    ' 18 安全生产经费
    summary = "计提" & prevText & "安全生产经费"
    firstLine = True
    SFJT_追加矩阵分录 wsTpl, wsSafety, safetyRowName, 2, lastColSafety, 2, 3, summary, "660227", "安全生产经费", True, voucherDate, firstLine
    SFJT_追加矩阵分录 wsTpl, wsSafety, safetyRowName, 2, lastColSafety, 2, 3, summary, "430101", "安全生产经费", False, voucherDate, firstLine

    ' 19 公积金计提
    SFJT_复制公积金匹配行到模板 wsHousing, wsTpl, "计提", "计提" & prevText & "住房公积金", voucherDate

    ' 20 社保计提
    firstLine = True
    SFJT_追加矩阵分录 wsTpl, wsSocial, "总计", 2, lastColSocial, 1, 2, "计提" & prevText & "应缴社保", "510101", "职工薪酬", True, voucherDate, firstLine
    SFJT_追加矩阵分录 wsTpl, wsSocial, Array("养老保险(个人)", "医疗保险(个人)", "大额医疗(个人)", "失业保险(个人)"), 2, lastColSocial, 1, 2, "计提" & prevText & "应缴社保个人部分", "221101", "工资", False, voucherDate, firstLine
    SFJT_追加矩阵分录 wsTpl, wsSocial, "养老保险(单位)", 2, lastColSocial, 1, 2, "计提" & prevText & "应缴养老保险", "22110301", "养老保险", False, voucherDate, firstLine
    SFJT_追加矩阵分录 wsTpl, wsSocial, Array("医疗保险(单位)", "大额医疗(单位)"), 2, lastColSocial, 1, 2, "计提" & prevText & "应缴医疗保险", "22110302", "医疗保险", False, voucherDate, firstLine
    SFJT_追加矩阵分录 wsTpl, wsSocial, "失业保险(单位)", 2, lastColSocial, 1, 2, "计提" & prevText & "应缴失业保险", "22110303", "失业保险", False, voucherDate, firstLine
    SFJT_追加矩阵分录 wsTpl, wsSocial, "工伤保险(单位)", 2, lastColSocial, 1, 2, "计提" & prevText & "应缴工伤保险", "22110304", "工伤保险", False, voucherDate, firstLine

    ' 21 抵销公司代缴个税内部往来
    summary = "公司本部-代缴" & prevTwoText & "个人所得税-内部往来抵销"
    firstLine = True
    ' 21.1 借方：G=224105，R/S来自税费表头第5/6行，V=BM025，W=公司本部（固定），从右到左
    SFJT_追加矩阵分录 wsTpl, wsTax, "个人所得税", 2, lastColTax, 3, 4, summary, "224105", "采区每月税费", True, voucherDate, firstLine, 5, 6, "", "", 1#, 1#, SFJT_TAX_HEADER_FIRST_NAME_ROW, False, "BM025", "公司本部"
    ' 21.2 贷方：G=122105，R=KH0887，S=贺州市望宝山石材有限公司，V/W来自税费表头第3/4行，从左到右（倒序）
    SFJT_追加矩阵分录 wsTpl, wsTax, "个人所得税", 2, lastColTax, 3, 4, summary, "122105", "采区每月税费", False, voucherDate, firstLine, 0, 0, "KH0887", "贺州市望宝山石材有限公司", 1#, 1#, SFJT_TAX_HEADER_FIRST_NAME_ROW, True

    ' 22 抵销公司代缴公积金内部往来
    SFJT_复制公积金匹配行到模板 wsHousing, wsTpl, "抵销", "公司本部-代缴" & prevText & "公积金-内部往来抵销", voucherDate

    ' 23 抵销公司代缴社保内部往来
    firstLine = True
    ' 23.1 借方：G=224105，R/S来自社保表第3/4行，固定部门BM025/公司本部
    SFJT_追加矩阵分录 wsTpl, wsSocial, "总计", 2, lastColSocial, 1, 2, "公司本部-代缴" & prevText & "社会保险-内部往来抵销", "224105", "采区每月税费", True, voucherDate, firstLine, 3, 4, "", "", 1#, 1#, SFJT_SOCIAL_FIRST_DATA_ROW, False, "BM025", "公司本部"
    ' 23.2 贷方：G=122105，固定客户KH0887，V/W来自社保表第1行部门编码倒序，摘要用上两个月
    SFJT_追加矩阵分录 wsTpl, wsSocial, "总计", 2, lastColSocial, 1, 2, "公司本部-代缴" & prevTwoText & "社会保险-内部往来抵销", "122105", "采区每月税费", False, voucherDate, firstLine, 0, 0, "KH0887", "贺州市望宝山石材有限公司", 1#, 1#, SFJT_SOCIAL_FIRST_DATA_ROW, True

    ' 24 抵销公司代缴税费内部往来
    firstLine = True
    ' 24.1 借方：G=224105，R/S来自税费表头第5/6行，固定部门BM025/公司本部
    SFJT_追加矩阵分录 wsTpl, wsTax, "上月代缴税费合计", 2, lastColTax, 3, 4, "公司本部-代缴" & prevText & "税费-内部往来抵销", "224105", "采区每月税费", True, voucherDate, firstLine, 5, 6, "", "", 1#, 1#, SFJT_TAX_HEADER_FIRST_NAME_ROW, False, "BM025", "公司本部"
    ' 24.2 贷方：G=122105，固定客户KH0887，V/W来自税费表头第3/4行倒序，摘要用上两个月
    SFJT_追加矩阵分录 wsTpl, wsTax, "上月代缴税费合计", 2, lastColTax, 3, 4, "公司本部-代缴" & prevTwoText & "税费-内部往来抵销", "122105", "采区每月税费", False, voucherDate, firstLine, 0, 0, "KH0887", "贺州市望宝山石材有限公司", 1#, 1#, SFJT_TAX_HEADER_FIRST_NAME_ROW, True

    ' 25 抵销公司代付洗车费内部往来
    firstLine = True
    ' 25.1 借方：G=224105，R/S来自税费表头第5/6行，固定部门BM025/公司本部
    SFJT_追加矩阵分录 wsTpl, wsTax, "收到洗车费发票", 2, lastColTax, 3, 4, "公司本部-代付" & prevText & "洗车费-内部往来抵销", "224105", "采区每月税费", True, voucherDate, firstLine, 5, 6, "", "", 1#, 1#, SFJT_TAX_HEADER_FIRST_NAME_ROW, False, "BM025", "公司本部"
    ' 25.2 贷方：G=122105，固定客户KH0887，V/W来自税费表头第3/4行倒序
    SFJT_追加矩阵分录 wsTpl, wsTax, "收到洗车费发票", 2, lastColTax, 3, 4, "公司本部-代付" & prevText & "洗车费-内部往来抵销", "122105", "采区每月税费", False, voucherDate, firstLine, 0, 0, "KH0887", "贺州市望宝山石材有限公司", 1#, 1#, SFJT_TAX_HEADER_FIRST_NAME_ROW, True

    ' 26 代缴个人所得税
    summary = "公司本部-代缴" & prevTwoText & "应代扣代缴个人所得税"
    firstLine = True
    SFJT_追加矩阵分录 wsTpl, wsTax, "个人所得税", 2, lastColTax, 3, 4, summary, "222114", "个人所得税", True, voucherDate, firstLine
    totalAmt = SFJT_矩阵数据总额(wsTax, "个人所得税", 2, lastColTax)
    SFJT_追加合计单行 wsTpl, totalAmt, summary, "10020101", "5329-桂东农合行东水分理处", False, voucherDate, firstLine, "", "", "BM025", "公司本部"

    ' 27 代缴每月公积金
    SFJT_复制公积金匹配行到模板 wsHousing, wsTpl, "贺州市住房公积金管理中心", "公司本部-" & Format$(SFJT_上月20日(Date), "yyyy-mm-dd") & "向代扣贺州市住房公积金管理中心-付公积金-公积金款", voucherDate

    ' 28 导入上月税费计提凭证并改造
    SFJT_导入上月税费计提凭证 wsTpl

    ' 29 代缴上月社保
    SFJT_代缴上月社保 wsTpl, wsSocial, lastColSocial, voucherDate, prevText

    SFJT_整理标准凭证模板 wsTpl
    SFJT_校验凭证总数 wsTpl, 29

SAFE_EXIT:

    Application.DisplayAlerts = oldDisplayAlerts
    Application.ScreenUpdating = oldScreenUpdating
    Application.EnableEvents = oldEnableEvents
    Application.CutCopyMode = False
    Exit Sub

EH:
    MsgBox "税费自动作账失败: " & Err.Number & " - " & Err.Description, vbCritical
    Resume SAFE_EXIT
End Sub

Private Sub SFJT_校验生成条件(ByVal wb As Workbook)
    Dim missing As String

    If Not SFJT_工作表存在(wb, SFJT_SHT_TEMPLATE) Then missing = missing & vbCrLf & "- 缺少工作表：" & SFJT_SHT_TEMPLATE
    If Not SFJT_工作表存在(wb, SFJT_SHT_TAX_HEADER) Then missing = missing & vbCrLf & "- 缺少工作表：" & SFJT_SHT_TAX_HEADER
    If Not SFJT_工作表存在(wb, SFJT_SHT_SOCIAL) Then missing = missing & vbCrLf & "- 缺少工作表：" & SFJT_SHT_SOCIAL
    If Not SFJT_工作表存在(wb, SFJT_SHT_SAFETY) Then missing = missing & vbCrLf & "- 缺少工作表：" & SFJT_SHT_SAFETY
    If Not SFJT_工作表存在(wb, SFJT_SHT_HOUSING) Then missing = missing & vbCrLf & "- 缺少工作表：" & SFJT_SHT_HOUSING
    SFJT_校验文件存在 SFJT_PATH_PREV_VOUCHER, "上月税费计提凭证", missing

    If missing <> "" Then Err.Raise 2001, , "生成前校验失败：" & missing
End Sub

Private Function SFJT_取首个存在名称(ByVal ws As Worksheet, ByVal startRow As Long, ByVal names As Variant) As String
    Dim i As Long
    For i = LBound(names) To UBound(names)
        If SFJT_查找数据行(ws, CStr(names(i)), startRow) > 0 Then
            SFJT_取首个存在名称 = CStr(names(i))
            Exit Function
        End If
    Next i
    Err.Raise 2002, , "工作表“" & ws.Name & "”未找到目标数据名称。"
End Function

Private Function SFJT_取行号集合(ByVal ws As Worksheet, ByVal rowNames As Variant, ByVal startRow As Long) As Variant
    Dim names As Variant
    Dim rowIndexes() As Long
    Dim i As Long

    If IsArray(rowNames) Then
        names = rowNames
    Else
        names = Array(CStr(rowNames))
    End If

    ReDim rowIndexes(LBound(names) To UBound(names))
    For i = LBound(names) To UBound(names)
        rowIndexes(i) = SFJT_查找数据行(ws, CStr(names(i)), startRow)
        If rowIndexes(i) = 0 Then
            Err.Raise 2003, , "工作表“" & ws.Name & "”未找到数据名称：" & CStr(names(i))
        End If
    Next i

    SFJT_取行号集合 = rowIndexes
End Function

Private Function SFJT_列金额合计(ByVal ws As Worksheet, ByVal rowIndexes As Variant, ByVal colIndex As Long) As Double
    Dim i As Long
    For i = LBound(rowIndexes) To UBound(rowIndexes)
        SFJT_列金额合计 = SFJT_列金额合计 + SFJT_转金额(ws.Cells(rowIndexes(i), colIndex).Value)
    Next i
End Function

Private Function SFJT_矩阵数据总额(ByVal ws As Worksheet, ByVal rowNames As Variant, ByVal firstCol As Long, ByVal lastCol As Long, Optional ByVal startRow As Long = SFJT_TAX_HEADER_FIRST_NAME_ROW) As Double
    Dim rowIndexes As Variant
    Dim c As Long

    rowIndexes = SFJT_取行号集合(ws, rowNames, startRow)
    For c = firstCol To lastCol
        SFJT_矩阵数据总额 = SFJT_矩阵数据总额 + SFJT_列金额合计(ws, rowIndexes, c)
    Next c
End Function

Private Function SFJT_统计凭证数(ByVal ws As Worksheet, Optional ByVal startRow As Long = SFJT_TEMPLATE_FIRST_DATA_ROW) As Long
    Dim lastRow As Long
    Dim r As Long

    lastRow = SFJT_最后有效行(ws, 1, 25)
    For r = startRow To lastRow
        If Trim$(CStr(ws.Cells(r, "B").Value)) = "记" Then
            SFJT_统计凭证数 = SFJT_统计凭证数 + 1
        End If
    Next r
End Function

Private Sub SFJT_校验新增凭证数(ByVal wsTpl As Worksheet, ByVal beforeCount As Long, ByVal expectedAdd As Long, ByVal stepName As String)
    Dim actualAdd As Long

    actualAdd = SFJT_统计凭证数(wsTpl) - beforeCount
    If actualAdd <> expectedAdd Then
        Err.Raise 2010, , stepName & "应新增" & expectedAdd & "个凭证，实际新增" & actualAdd & "个。"
    End If
End Sub

Private Sub SFJT_校验凭证总数(ByVal wsTpl As Worksheet, ByVal expectedCount As Long)
    Dim actualCount As Long

    actualCount = SFJT_统计凭证数(wsTpl)
    If actualCount <> expectedCount Then
        Err.Raise 2011, , "税费凭证应生成" & expectedCount & "个，实际生成" & actualCount & "个。"
    End If
End Sub


Private Sub SFJT_追加矩阵分录(ByVal wsTpl As Worksheet, ByVal wsData As Worksheet, ByVal rowNames As Variant, ByVal firstCol As Long, ByVal lastCol As Long, ByVal metaDeptCodeRow As Long, ByVal metaDeptNameRow As Long, ByVal summary As String, ByVal subjectCode As String, ByVal subjectName As String, ByVal isDebit As Boolean, ByVal voucherDate As Date, ByRef firstLine As Boolean, Optional ByVal metaCustCodeRow As Long = 0, Optional ByVal metaCustNameRow As Long = 0, Optional ByVal fixedCustCode As String = "", Optional ByVal fixedCustName As String = "", Optional ByVal factor As Double = 1#, Optional ByVal divisor As Double = 1#, Optional ByVal startRow As Long = SFJT_TAX_HEADER_FIRST_NAME_ROW, Optional ByVal reverseOrder As Boolean = False, Optional ByVal fixedDeptCode As String = "", Optional ByVal fixedDeptName As String = "")
    Dim rowIndexes As Variant
    Dim c As Long
    Dim amt As Double
    Dim nr As Long
    Dim deptCode As String, deptName As String
    Dim custCode As String, custName As String
    Dim useFixedCustomer As Boolean
    Dim useFixedDept As Boolean
    Dim wroteAtLeastOne As Boolean
    Dim cStart As Long, cEnd As Long, cStep As Long

    If divisor = 0 Then Err.Raise 2004, , "除数不能为0。"

    rowIndexes = SFJT_取行号集合(wsData, rowNames, startRow)
    useFixedCustomer = (fixedCustCode <> "" Or fixedCustName <> "")
    useFixedDept = (fixedDeptCode <> "" Or fixedDeptName <> "")

    ' reverseOrder=False（默认）：从右到左；reverseOrder=True：从左到右
    If reverseOrder Then
        cStart = firstCol : cEnd = lastCol : cStep = 1
    Else
        cStart = lastCol : cEnd = firstCol : cStep = -1
    End If

    For c = cStart To cEnd Step cStep
        amt = SFJT_列金额合计(wsData, rowIndexes, c) * factor / divisor

        If useFixedDept Then
            deptCode = fixedDeptCode
            deptName = fixedDeptName
        Else
            deptCode = Trim$(CStr(wsData.Cells(metaDeptCodeRow, c).Value))
            deptName = Trim$(CStr(wsData.Cells(metaDeptNameRow, c).Value))
        End If

        If useFixedCustomer Then
            custCode = fixedCustCode
            custName = fixedCustName
        ElseIf metaCustCodeRow > 0 Or metaCustNameRow > 0 Then
            custCode = Trim$(CStr(wsData.Cells(metaCustCodeRow, c).Value))
            custName = Trim$(CStr(wsData.Cells(metaCustNameRow, c).Value))
        Else
            custCode = ""
            custName = ""
        End If

        nr = SFJT_取模板下一行(wsTpl)
        SFJT_写模板行 wsTpl, nr, firstLine, voucherDate, summary, subjectCode, subjectName, amt, isDebit, custCode, custName, deptCode, deptName
        firstLine = False
        wroteAtLeastOne = True
    Next c

    ' 若数据列全为空（lastCol < firstCol），仍需确保凭证头被写出
    If Not wroteAtLeastOne Then
        nr = SFJT_取模板下一行(wsTpl)
        SFJT_写模板行 wsTpl, nr, firstLine, voucherDate, summary, subjectCode, subjectName, 0, isDebit, "", "", "", ""
        firstLine = False
    End If
End Sub


Private Sub SFJT_追加合计单行(ByVal wsTpl As Worksheet, ByVal amt As Double, ByVal summary As String, ByVal subjectCode As String, ByVal subjectName As String, ByVal isDebit As Boolean, ByVal voucherDate As Date, ByRef firstLine As Boolean, Optional ByVal custCode As String = "", Optional ByVal custName As String = "", Optional ByVal deptCode As String = "", Optional ByVal deptName As String = "")
    Dim nr As Long

    nr = SFJT_取模板下一行(wsTpl)
    SFJT_写模板行 wsTpl, nr, firstLine, voucherDate, summary, subjectCode, subjectName, amt, isDebit, custCode, custName, deptCode, deptName
    firstLine = False
End Sub


Private Sub SFJT_生成税费表头双分录(ByVal wsTpl As Worksheet, ByVal wsTax As Worksheet, ByVal lastColTax As Long, ByVal voucherDate As Date, ByVal prevText As String, ByVal dataName As String, ByVal summaryTail As String, ByVal debitCode As String, ByVal debitName As String, ByVal creditCode As String, ByVal creditName As String)
    Dim summary As String
    Dim firstLine As Boolean

    summary = "计提" & prevText & summaryTail
    firstLine = True
    SFJT_追加矩阵分录 wsTpl, wsTax, dataName, 2, lastColTax, 3, 4, summary, debitCode, debitName, True, voucherDate, firstLine
    SFJT_追加矩阵分录 wsTpl, wsTax, dataName, 2, lastColTax, 3, 4, summary, creditCode, creditName, False, voucherDate, firstLine
End Sub

Private Sub SFJT_复制公积金匹配行到模板(ByVal wsHousing As Worksheet, ByVal wsTpl As Worksheet, ByVal keyword As String, ByVal newSummary As String, ByVal voucherDate As Date, Optional ByVal startRow As Long = SFJT_HOUSING_FIRST_DATA_ROW)
    Dim lastRow As Long
    Dim r As Long
    Dim nr As Long
    Dim fVal As String
    Dim copiedRows As Long

    lastRow = SFJT_最后有效行(wsHousing, 1, 25)

    ' 第零步：首次调用时将F列原始值备份到Z列（Z列空才备份，防止多次覆盖）
    For r = SFJT_HOUSING_FIRST_DATA_ROW To lastRow
        If Trim$(CStr(wsHousing.Cells(r, "Z").Value)) = "" Then
            wsHousing.Cells(r, "Z").Value = wsHousing.Cells(r, "F").Value
        End If
    Next r

    ' 第一步：将公积金表第2行起的A列改为上月最后一天
    For r = 2 To lastRow
        If Trim$(CStr(wsHousing.Cells(r, "A").Value)) <> "" Then
            wsHousing.Cells(r, "A").Value = Format$(voucherDate, "yyyy-mm-dd")
        End If
    Next r

    ' 第二步：用Z列（原始F值）匹配关键字，匹配行的F列改为新摘要并复制到模板
    For r = startRow To lastRow
        fVal = Trim$(CStr(wsHousing.Cells(r, "Z").Value))
        If InStr(1, fVal, keyword, vbTextCompare) > 0 Then
            wsHousing.Cells(r, "F").Value = newSummary
            nr = SFJT_取模板下一行(wsTpl)
            SFJT_复制行到模板 wsHousing, r, wsTpl, nr
            If copiedRows = 0 Then
                wsTpl.Cells(nr, "A").Value = Format$(voucherDate, "yyyy-mm-dd")
                wsTpl.Cells(nr, "B").Value = "记"
            Else
                wsTpl.Range("A" & nr & ":C" & nr).ClearContents
            End If
            wsTpl.Cells(nr, "F").Value = newSummary
            copiedRows = copiedRows + 1
        End If
    Next r

    If copiedRows = 0 Then
        Err.Raise 2005, , "公积金工作表未找到关键字：" & keyword
    End If
End Sub



Private Sub SFJT_导入上月税费计提凭证(ByVal wsTpl As Worksheet)
    Dim wbSrc As Workbook
    Dim wsSrc As Worksheet
    Dim lastRow As Long
    Dim r As Long
    Dim nextRow As Long
    Dim gVal As String
    Dim importedLastRow As Long
    Dim tmpP As Variant

    Set wbSrc = Workbooks.Open(Filename:=SFJT_PATH_PREV_VOUCHER, ReadOnly:=False, UpdateLinks:=0, IgnoreReadOnlyRecommended:=True, AddToMru:=False)

    On Error Resume Next
    Set wsSrc = wbSrc.Worksheets("sheet1")
    On Error GoTo 0
    If wsSrc Is Nothing Then Set wsSrc = wbSrc.Worksheets(1)

    ' 删除G列等于指定科目的行（从最后行往上删，避免行号错位）
    lastRow = SFJT_最后有效行(wsSrc, 1, 25)
    For r = lastRow To 2 Step -1
        gVal = Trim$(CStr(wsSrc.Cells(r, "G").Value))
        If SFJT_字符串等于任一(gVal, SFJT_DELETE_SUBJECTS) Then wsSrc.Rows(r).Delete
    Next r

    ' 将F列中的"计提"改为"公司代缴"
    lastRow = SFJT_最后有效行(wsSrc, 1, 25)
    For r = 2 To lastRow
        If Trim$(CStr(wsSrc.Cells(r, "F").Value)) <> "" Then
            wsSrc.Cells(r, "F").Value = Replace(CStr(wsSrc.Cells(r, "F").Value), "计提", "公司代缴")
        End If
    Next r

    ' 将A至C列第5行起的数据全部删除
    lastRow = SFJT_最后有效行(wsSrc, 1, 25)
    If lastRow >= 5 Then wsSrc.Range("A5:C" & lastRow).ClearContents

    ' 将第6行起P列和Q列的数据调换
    lastRow = SFJT_最后有效行(wsSrc, 1, 25)
    For r = 6 To lastRow
        tmpP = wsSrc.Cells(r, "P").Value
        wsSrc.Cells(r, "P").Value = wsSrc.Cells(r, "Q").Value
        wsSrc.Cells(r, "Q").Value = tmpP
    Next r

    ' 将第4行起的所有数据复制到模板最后一行
    lastRow = SFJT_最后有效行(wsSrc, 1, 25)
    nextRow = SFJT_取模板下一行(wsTpl)

    If lastRow >= 4 Then
        wsSrc.Range("A4:Y" & lastRow).Copy Destination:=wsTpl.Range("A" & nextRow)
        importedLastRow = nextRow + lastRow - 4
    Else
        ' 无数据行：写一个空占位行，确保凭证25始终存在
        importedLastRow = nextRow
        wsTpl.Cells(nextRow, "A").Value = Format$(SFJT_上月月末(Date), "yyyy-mm-dd")
        wsTpl.Cells(nextRow, "B").Value = "记"
        wsTpl.Cells(nextRow, "C").Value = ""
        wsTpl.Cells(nextRow, "F").Value = "公司代缴上月税费计提凭证（无数据）"
        wsTpl.Cells(nextRow, "G").Value = ""
        wsTpl.Cells(nextRow, "H").Value = ""
        wsTpl.Cells(nextRow, "O").Value = 0
        wsTpl.Cells(nextRow, "P").Value = 0
        wsTpl.Cells(nextRow, "Q").Value = 0
    End If

    wbSrc.Close SaveChanges:=False
End Sub


Private Sub SFJT_代缴上月社保(ByVal wsTpl As Worksheet, ByVal wsSocial As Worksheet, ByVal lastColSocial As Long, ByVal voucherDate As Date, ByVal prevText As String)
    Dim firstLine As Boolean
    Dim amt1 As Double, amt2 As Double

    firstLine = True

    ' 26.1 应发工资（借方）：养老保险(个人)+医疗保险(个人)+大额医疗(个人)+失业保险(个人) 之和
    SFJT_追加矩阵分录 wsTpl, wsSocial, Array("养老保险(个人)", "医疗保险(个人)", "大额医疗(个人)", "失业保险(个人)"), 2, lastColSocial, 1, 2, "公司本部-代缴" & prevText & "社保个人部分", "221101", "工资", True, voucherDate, firstLine, 0, 0, "", "", 1#, 1#, SFJT_SOCIAL_FIRST_DATA_ROW

    ' 26.2 养老保险（借方）
    SFJT_追加矩阵分录 wsTpl, wsSocial, "养老保险(单位)", 2, lastColSocial, 1, 2, "公司本部-代缴" & prevText & "养老保险", "22110301", "养老保险", True, voucherDate, firstLine, 0, 0, "", "", 1#, 1#, SFJT_SOCIAL_FIRST_DATA_ROW

    ' 26.3 医疗保险（借方）：医疗保险(单位)+大额医疗(单位) 之和
    SFJT_追加矩阵分录 wsTpl, wsSocial, Array("医疗保险(单位)", "大额医疗(单位)"), 2, lastColSocial, 1, 2, "公司本部-代缴" & prevText & "医疗保险", "22110302", "医疗保险", True, voucherDate, firstLine, 0, 0, "", "", 1#, 1#, SFJT_SOCIAL_FIRST_DATA_ROW

    ' 26.4 失业保险（借方）
    SFJT_追加矩阵分录 wsTpl, wsSocial, "失业保险(单位)", 2, lastColSocial, 1, 2, "公司本部-代缴" & prevText & "失业保险", "22110303", "失业保险", True, voucherDate, firstLine, 0, 0, "", "", 1#, 1#, SFJT_SOCIAL_FIRST_DATA_ROW

    ' 26.5 工伤保险（借方）
    SFJT_追加矩阵分录 wsTpl, wsSocial, "工伤保险(单位)", 2, lastColSocial, 1, 2, "公司本部-代缴" & prevText & "工伤保险", "22110304", "工伤保险", True, voucherDate, firstLine, 0, 0, "", "", 1#, 1#, SFJT_SOCIAL_FIRST_DATA_ROW

    ' 26.6 银行付款（贷方）第一行：养老保险(单位)+失业保险(单位)+工伤保险(单位)+养老保险(个人)+失业保险(个人)
    amt1 = SFJT_矩阵数据总额(wsSocial, Array("养老保险(单位)", "失业保险(单位)", "工伤保险(单位)", "养老保险(个人)", "失业保险(个人)"), 2, lastColSocial, SFJT_SOCIAL_FIRST_DATA_ROW)
    SFJT_追加合计单行 wsTpl, amt1, "公司本部-代缴" & prevText & "社会保险", "10020101", "5329-桂东农合行东水分理处", False, voucherDate, firstLine, "", "", "BM025", "公司本部"

    ' 26.6 银行付款（贷方）第二行：医疗保险(单位)+大额医疗(单位)+医疗保险(个人)+大额医疗(个人)
    amt2 = SFJT_矩阵数据总额(wsSocial, Array("医疗保险(单位)", "大额医疗(单位)", "医疗保险(个人)", "大额医疗(个人)"), 2, lastColSocial, SFJT_SOCIAL_FIRST_DATA_ROW)
    SFJT_追加合计单行 wsTpl, amt2, "公司本部-代缴" & prevText & "社会保险", "10020101", "5329-桂东农合行东水分理处", False, voucherDate, firstLine, "", "", "BM025", "公司本部"
End Sub



