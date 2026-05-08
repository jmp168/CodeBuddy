Option Explicit

'=======================
' 模块：总入口
'=======================

Public Sub 一键自动做账_生成凭证_V1()
    On Error GoTo EH

    Dim wb As Workbook
    Set wb = 获取业务工作簿()

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual

    初始化工作簿_V1
    仅处理销售发票凭证_V1
    仅处理采购发票凭证_V1
    仅处理银行流水凭证_V1

    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.Calculation = xlCalculationAutomatic

    MsgBox "一键自动做账完成", vbInformation
    Exit Sub

EH:
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.Calculation = xlCalculationAutomatic
    MsgBox "一键执行失败: " & Err.Number & " - " & Err.Description, vbCritical
End Sub

' 中文宏名（手工可直接运行）
Public Sub 运行一键自动做账_V1()
    一键自动做账_生成凭证_V1
End Sub

Public Sub 仅初始化工作簿_V1()
    初始化工作簿_V1
End Sub

' 兼容旧英文宏名（避免按钮/快捷方式失效）
Public Sub Run_WBS_AutoVoucher_V1()
    一键自动做账_生成凭证_V1
End Sub

Public Sub Init_WBS_V1_Only()
    初始化工作簿_V1
End Sub
