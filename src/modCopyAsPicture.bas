Attribute VB_Name = "modCopyAsPicture"
Option Explicit

'==============================================================
'  复制选区为图片
'    Ctrl+Shift+C   选中区域 -> 位图进剪贴板
'                   微信 / 飞书 / 钉钉 / 邮件 / PPT / Word 都能直接粘
'  普通 Ctrl+C 不受影响
'==============================================================

Private Const HK_BITMAP As String = "^+C"

Public Sub RegisterHotkeys()
    On Error Resume Next
    Application.OnKey HK_BITMAP, "CopySelectionAsBitmap"
End Sub

Public Sub UnregisterHotkeys()
    On Error Resume Next
    Application.OnKey HK_BITMAP
End Sub

Public Function HotkeyStatus() As String
    On Error Resume Next
    HotkeyStatus = ThisWorkbook.CustomDocumentProperties("HotkeysRegistered").Value
End Function

Public Sub CopySelectionAsBitmap()
    Dim rng As Range

    On Error GoTo Fail

    If ActiveSheet Is Nothing Then Exit Sub

    ' 区域：整块是空的就跳过，别往剪贴板塞空白图
    If TypeOf Selection Is Range Then
        Set rng = Selection
        If rng.Cells.CountLarge > 1 Then
            If Application.WorksheetFunction.CountA(rng) = 0 Then
                Application.StatusBar = "选区是空的，没有复制"
                Exit Sub
            End If
        End If
        rng.CopyPicture Appearance:=xlScreen, Format:=xlBitmap
        Application.StatusBar = "已复制为图片，Ctrl+V 粘到微信 / 飞书 / PPT / 邮件"
    ElseIf TypeOf Selection Is ChartArea Or TypeName(Selection) = "ChartArea" Then
        ActiveChart.ChartArea.Copy
        Application.StatusBar = "已复制图表"
    Else
        Selection.Copy
        Application.StatusBar = "已复制"
    End If
    Exit Sub

Fail:
    Application.StatusBar = "复制为图片失败： " & Err.Description
End Sub
