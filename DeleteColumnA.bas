Attribute VB_Name = "DeleteColumnA"
Option Explicit

Sub DeleteColumnAFromSelectedWorkbook()
    '声明变量
    Dim selectedFile As Variant
    Dim targetWorkbook As Workbook
    Dim firstWorksheet As Worksheet

    '弹出文件选择对话框
    selectedFile = Application.GetOpenFilename( _
        FileFilter:="Excel 文件 (*.xlsx; *.xls; *.xlsm), *.xlsx; *.xls; *.xlsm", _
        Title:="请选择要处理的工作簿", _
        MultiSelect:=False)

    '检查用户是否取消了选择
    If selectedFile = False Then
        MsgBox "未选择文件，操作已取消。", vbInformation, "提示"
        Exit Sub
    End If

    '尝试打开选中的工作簿
    On Error GoTo ErrorHandler
    Set targetWorkbook = Workbooks.Open(selectedFile)

    '获取第一个工作表
    Set firstWorksheet = targetWorkbook.Worksheets(1)

    '删除A列
    firstWorksheet.Columns("A:A").Delete Shift:=xlToLeft

    '保存工作簿
    targetWorkbook.Save

    '显示成功消息
    MsgBox "已成功删除 " & targetWorkbook.Name & " 第一个工作表的A列并保存。", vbInformation, "操作成功"

    '关闭工作簿
    targetWorkbook.Close SaveChanges:=False

    Exit Sub

ErrorHandler:
    MsgBox "发生错误：" & Err.Description, vbCritical, "错误"
    If Not targetWorkbook Is Nothing Then
        targetWorkbook.Close SaveChanges:=False
    End If
End Sub
