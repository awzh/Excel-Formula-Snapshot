Option Explicit

Public FrozenCells As New Collection

' =============================================
' Step 1: 冻结公式（闪电优化版）
' =============================================
Sub FreezeFormulas()
    Dim rngSelected As Range
    Dim rngTarget As Range
    Dim rngFormulas As Range
    Dim area As Range
    Dim cell As Range
    Dim totalCount As Long
    Dim processedCount As Long
    
    ' 1. 检查是否选中了区域
    If TypeName(Selection) <> "Range" Then
        MsgBox "请先选中需要冻结公式的单元格区域！", vbExclamation
        Exit Sub
    End If
    
    ' 2. 【核心优化】将你的选中区域 与 "实际有数据区域(UsedRange)" 做交集
    '    即使你全选了整列(100万行)，这里也只会截取到有数据的最后一行，瞬间缩小范围！
    Set rngTarget = Intersect(Selection, ActiveSheet.UsedRange)
    If rngTarget Is Nothing Then
        MsgBox "选中区域无有效数据，无需操作。", vbExclamation
        Exit Sub
    End If
    
    ' 3. 【核心优化】直接抓取该区域内的所有公式单元格（SpecialCells）
    '    这一步在底层极速完成，替代了逐个单元格判断 HasFormula 的慢动作
    On Error Resume Next
    Set rngFormulas = rngTarget.SpecialCells(xlCellTypeFormulas)
    On Error GoTo 0
    
    If rngFormulas Is Nothing Then
        MsgBox "当前选中区域内未发现任何公式！", vbInformation
        Exit Sub
    End If
    
    ' 4. 清空旧记录，准备开始
    Set FrozenCells = New Collection
    
    ' 5. 关闭屏幕刷新、自动计算、事件，全力加速
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    
    totalCount = rngFormulas.Count
    processedCount = 0
    
    ' 6. 遍历公式区域（注意：SpecialCells可能返回多个不连续区块 Area）
    For Each area In rngFormulas.Areas
        For Each cell In area.Cells
            ' 记录地址
            FrozenCells.Add cell.Address(False, False), cell.Address(False, False)
            ' 去掉等号，变为文本
            cell.Value = Mid(cell.Formula, 2)
            
            processedCount = processedCount + 1
            ' 每处理500个就更新一次状态栏并交出控制权（防止黑屏假死）
            If processedCount Mod 500 = 0 Then
                Application.StatusBar = "正在冻结公式... " & Format(processedCount / totalCount, "0%") & " (" & processedCount & "/" & totalCount & ")"
                DoEvents ' 这一句专治"窗口黑屏"！
            End If
        Next cell
    Next area
    
    ' 7. 恢复Excel设置
    Application.StatusBar = False
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    
    MsgBox "🎉 冻结完成！共处理 " & FrozenCells.Count & " 个公式单元格。", vbInformation
End Sub

' =============================================
' Step 2: 解冻公式（优化版）
' =============================================
Sub UnfreezeFormulas()
    Dim addr As Variant
    Dim cell As Range
    Dim count As Long
    Dim total As Long
    
    If FrozenCells.Count = 0 Then
        MsgBox "没有可解冻的公式，请先运行 FreezeFormulas。", vbExclamation
        Exit Sub
    End If
    
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    
    total = FrozenCells.Count
    count = 0
    
    ' 遍历所有记录的地址
    For Each addr In FrozenCells
        Set cell = Range(addr)
        
        ' 检查单元格是否还存在（防止中间有人删了行）
        If Not cell Is Nothing Then
            ' 重新加上等号，变回公式
            cell.Formula = "=" & cell.Value
            count = count + 1
        End If
        
        ' 每500个更新状态，防止卡顿
        If count Mod 500 = 0 Then
            Application.StatusBar = "正在还原公式... " & Format(count / total, "0%") & " (" & count & "/" & total & ")"
            DoEvents
        End If
    Next addr
    
    ' 清空集合
    Set FrozenCells = New Collection
    
    Application.StatusBar = False
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    
    MsgBox "🎉 还原完成！共恢复 " & count & " 个公式。", vbInformation
End Sub
