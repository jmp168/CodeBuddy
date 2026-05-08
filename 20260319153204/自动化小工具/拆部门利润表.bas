'=======================
' 拆部门利润表
' 功能：按部门拆分利润表，每个部门生成单独的利润表文件
' 使用方法：打开利润表文件后，运行此宏
'=======================
Public Sub 拆部门利润表()
    Dim ws As Worksheet
    Dim wb As Workbook
    Dim deptCols As Collection
    Dim deptName As Variant
    Dim col As Long
    Dim lastCol As Long
    Dim saveFolder As String
    Dim i As Long
    Dim titleRow1 As String, titleRow2 As String
    
    ' 让用户选择利润表文件
    Dim filePath As Variant
    filePath = Application.GetOpenFilename("Excel文件 (*.xlsx;*.xls), *.xlsx;*.xls", , "请选择利润表文件")
    If filePath = False Then Exit Sub
    
    ' 打开文件
    Set wb = Workbooks.Open(filePath)
    Set ws = wb.Worksheets(1)
    
    ' 获取表头信息
    titleRow1 = ws.Cells(1, 1).Value  ' 第1行合并单元格内容
    
    ' 让用户手动输入期数（如：2026年1月）
    titleRow2 = InputBox("请输入期数（如：2026年1月）", "输入期数", "")
    If titleRow2 = "" Then
        wb.Close False
        Exit Sub
    End If
    
    ' 收集所有部门列（C列开始，到空值为止）
    lastCol = ws.Cells(3, ws.Columns.Count).End(xlToLeft).Column
    Set deptCols = New Collection
    
    For col = 3 To lastCol
        Dim dept As String
        dept = Trim$(CStr(ws.Cells(3, col).Value))
        If dept <> "" Then
            deptCols.Add Array(col, dept)
        Else
            Exit For
        End If
    Next col
    
    If deptCols.Count = 0 Then
        MsgBox "未找到部门列！", vbExclamation
        wb.Close False
        Exit Sub
    End If
    
    ' 让用户选择保存文件夹
    Dim saveFd As FileDialog
    Set saveFd = Application.FileDialog(msoFileDialogFolderPicker)
    saveFd.Title = "请选择保存拆分后文件的文件夹"
    saveFd.AllowMultiSelect = False
    
    If saveFd.Show = -1 Then
        ' 确保路径末尾有反斜杠
        saveFolder = saveFd.SelectedItems(1)
        If Right$(saveFolder, 1) <> "\" Then saveFolder = saveFolder & "\"
    Else
        wb.Close False
        Exit Sub
    End If
    
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    
    ' 获取总行数
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    ' 一次性读取A、B列数据到数组
    Dim abData As Variant
    abData = ws.Range(ws.Cells(4, 1), ws.Cells(lastRow, 2)).Value
    
    ' 为每个部门生成单独的利润表
    For i = 1 To deptCols.Count
        Dim colInfo As Variant
        colInfo = deptCols(i)
        col = colInfo(0)
        deptName = colInfo(1)
        
        ' 清理部门名称中的特殊字符
        Dim deptShort As String
        deptShort = Trim$(CStr(deptName))
        deptShort = Replace(deptShort, "/", "-")
        deptShort = Replace(deptShort, "\", "-")
        deptShort = Replace(deptShort, ":", "-")
        deptShort = Replace(deptShort, "*", "")
        deptShort = Replace(deptShort, "?", "")
        
        ' 创建新工作簿
        Dim newWb As Workbook
        Set newWb = Workbooks.Add
        Dim newWs As Worksheet
        Set newWs = newWb.Worksheets(1)
        newWs.Name = "利润表"
        
        ' 设置第1行（表头合并）
        newWs.Cells(1, 1).Value = titleRow1
        newWs.Range(newWs.Cells(1, 1), newWs.Cells(1, 3)).Merge
        newWs.Cells(1, 1).HorizontalAlignment = xlCenter
        
        ' 设置第2行（期数合并）
        newWs.Cells(2, 1).Value = ""
        newWs.Cells(2, 2).Value = ""
        newWs.Cells(2, 3).Value = titleRow2
        newWs.Range(newWs.Cells(2, 3), newWs.Cells(2, 3)).Merge
        
        ' 设置第3行表头
        newWs.Cells(3, 1).Value = ws.Cells(3, 1).Value
        newWs.Cells(3, 2).Value = ws.Cells(3, 2).Value
        newWs.Cells(3, 3).Value = deptName
        
        ' 批量读取该部门数据到数组
        Dim deptData As Variant
        deptData = ws.Range(ws.Cells(4, col), ws.Cells(lastRow, col)).Value
        
        ' 批量写入A、B列数据
        newWs.Range(newWs.Cells(4, 1), newWs.Cells(lastRow, 2)).Value = abData
        
        ' 批量写入部门数据列
        newWs.Range(newWs.Cells(4, 3), newWs.Cells(lastRow, 3)).Value = deptData
        
        ' 设置C列数字格式（批量操作）
        newWs.Range(newWs.Cells(4, 3), newWs.Cells(lastRow, 3)).NumberFormat = "#,##0.00_);(#,##0.00)"
        
        ' 设置黑色连框边框
        With newWs.Range(newWs.Cells(1, 1), newWs.Cells(lastRow, 3))
            .Borders.LineStyle = xlContinuous
            .Borders.Color = RGB(0, 0, 0)
            .Borders.Weight = xlThin
        End With
        
        ' 表头行加粗
        newWs.Rows("1:3").Font.Bold = True
        
        ' 自适应列宽
        newWs.Columns("A:A").ColumnWidth = 30
        newWs.Columns("B:B").ColumnWidth = 25
        newWs.Columns("C:C").ColumnWidth = 18
        newWs.Columns("C:C").HorizontalAlignment = xlRight
        
        ' 文件名：期数-部门名称.xlsx
        Dim fileName As String
        fileName = saveFolder & titleRow2 & "-" & deptShort & ".xlsx"
        
        On Error Resume Next
        newWb.SaveAs Filename:=fileName, FileFormat:=xlOpenXMLWorkbook
        If Err.Number <> 0 Then
            MsgBox "保存失败: " & fileName, vbExclamation
            Err.Clear
        End If
        On Error GoTo 0
        
        newWb.Close False
    Next i
    
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    
    wb.Close False
    
    MsgBox "拆分完成！共生成 " & deptCols.Count & " 个部门利润表文件。" & vbCrLf & vbCrLf & "保存位置: " & saveFolder, vbInformation
End Sub
