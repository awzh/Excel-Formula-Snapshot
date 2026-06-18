Option Explicit

' 全局集合，用于存储被“冻结”的单元格地址
Public FrozenCells As New Collection

' =============================================
' Step 1: 冻结公式（将公式转为纯文本，并记住位置）
' =============================================
Sub FreezeFormulas()
    Dim cell As Range
    Dim rng As Range
    
    ' 检查是否选中了区域
    If TypeName(Selection) <> "Range" Then
        MsgBox "请先选中A表中需要冻结公式的单元格区域！", vbExclamation
        Exit Sub
    End If
    
    Set rng = Selection
    Set FrozenCells = New Collection  ' 清空旧记录
    
    Application.ScreenUpdating = False ' 关闭屏幕刷新，提速
    
    For Each cell In rng
        If cell.HasFormula Then
            ' 保存地址（用于还原时定位）
            FrozenCells.Add cell.Address(False, False), cell.Address(False, False)
            
            ' 将公式转换为纯文本（去掉最前面的 "="）
            cell.Value = Mid(cell.Formula, 2)
        End If
    Next cell
    
    Application.ScreenUpdating = True
    
    MsgBox "已冻结 " & FrozenCells.Count & " 个公式单元格。现在可以安全操作B表。", vbInformation
End Sub

' =============================================
' Step 2: 解冻公式（将之前冻结的文本恢复为公式）
' =============================================
Sub UnfreezeFormulas()
    Dim addr As Variant
    Dim cell As Range
    Dim count As Long
    
    If FrozenCells.Count = 0 Then
        MsgBox "没有可解冻的公式，请先运行 FreezeFormulas。", vbExclamation
        Exit Sub
    End If
    
    Application.ScreenUpdating = False
    
    ' 遍历所有记录的地址，逐个还原
    For Each addr In FrozenCells
        ' 注意：addr 是字符串，如 "A1"
        Set cell = Range(addr)
        
        ' 检查单元格是否仍然存在（未被删除）
        If Not cell Is Nothing Then
            ' 将内容（原本是去掉了等号的公式文本）重新加上等号，变为公式
            cell.Formula = "=" & cell.Value
            count = count + 1
        End If
    Next addr
    
    ' 清空集合，避免重复解冻
    Set FrozenCells = New Collection
    
    Application.ScreenUpdating = True
    
    MsgBox "已成功还原 " & count & " 个公式。", vbInformation
End Sub