Option Explicit

'=======================
' 模块：初始化
'=======================

Public Sub 初始化工作簿_V1()
    On Error GoTo EH

    Dim wb As Workbook
    Set wb = 获取业务工作簿()

    校验初始化源文件

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    重建工作表 wb, WBS_SHT_NEWSTAFF

    复制外部首表到业务簿 wb, WBS_PATH_VOUCHER, WBS_SHT_TEMPLATE
    复制外部首表到业务簿 wb, WBS_PATH_COA, WBS_SHT_COA
    复制外部首表到业务簿 wb, WBS_PATH_CUST, WBS_SHT_CUST
    复制外部首表到业务簿 wb, WBS_PATH_STAFF, WBS_SHT_STAFF
    复制外部首表到业务簿 wb, WBS_PATH_DEPT, WBS_SHT_DEPT
    复制外部首表到业务簿 wb, WBS_PATH_PERSON_COMPANY, WBS_SHT_PERSON_COMPANY
    复制外部首表到业务簿 wb, WBS_PATH_SUBJECT_KEYWORD, WBS_SHT_SUBJECT_KEYWORD


    重建工作表 wb, WBS_SHT_REG
    重建工作表 wb, WBS_SHT_BASE
    重建工作表 wb, WBS_SHT_SUM
    重建工作表 wb, WBS_SHT_BANK
    重建工作表 wb, WBS_SHT_NEWCUST

    重置银行流水表头 wb

    Application.ScreenUpdating = True
    Application.DisplayAlerts = True

    MsgBox "初始化完成（基础资料已复制，并重建业务表）", vbInformation
    Exit Sub

EH:
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    MsgBox "初始化失败: " & Err.Number & " - " & Err.Description, vbCritical
End Sub

Private Sub 校验初始化源文件()
    Dim missing As String

    If Dir(WBS_PATH_VOUCHER) = "" Then missing = missing & vbCrLf & "- 凭证模板: " & WBS_PATH_VOUCHER
    If Dir(WBS_PATH_COA) = "" Then missing = missing & vbCrLf & "- 科目模板: " & WBS_PATH_COA
    If Dir(WBS_PATH_CUST) = "" Then missing = missing & vbCrLf & "- 客户模板: " & WBS_PATH_CUST
    If Dir(WBS_PATH_STAFF) = "" Then missing = missing & vbCrLf & "- 职员模板: " & WBS_PATH_STAFF
    If Dir(WBS_PATH_DEPT) = "" Then missing = missing & vbCrLf & "- 部门模板: " & WBS_PATH_DEPT
    If Dir(WBS_PATH_PERSON_COMPANY) = "" Then missing = missing & vbCrLf & "- 个人公司客户对照表: " & WBS_PATH_PERSON_COMPANY
    If Dir(WBS_PATH_SUBJECT_KEYWORD) = "" Then missing = missing & vbCrLf & "- 科目代码关键词: " & WBS_PATH_SUBJECT_KEYWORD



    If missing <> "" Then
        Err.Raise 53, , "初始化依赖文件不存在，请先确认路径：" & missing
    End If
End Sub

Public Sub 初始化_仅建表和基础资料()
    初始化工作簿_V1
End Sub

Public Sub 初始化仅建表和基础资料()
    初始化工作簿_V1
End Sub

