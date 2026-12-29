Sub TotalExample()
'
' TotalExample Macro
' Macro to total columns E through I and reformat the output
'
' Keyboard Shortcut: Ctrl+q
'
    Range("E1").Select
    Range(Selection, Selection.End(xlDown)).Select
    Range("E1:E47").Select
    Range("E47").Activate
    ActiveCell.FormulaR1C1 = "=SUM(R[-45]C:R[-1]C)"
    Range("E2:E47").Select
    ActiveWindow.SmallScroll Down:=36
    Range("E47").Select
    Selection.AutoFill Destination:=Range("E47:I47"), Type:=xlFillDefault
    Range("E47:I47").Select
    ActiveWindow.SmallScroll Down:=-10
    Selection.NumberFormat = "$#,##0.00"
    Range("G50").Select
End Sub
Sub Color()
'
' Color Macro
' Color a Region
'
' Keyboard Shortcut: Ctrl+n
'
    For i = 1 To 24
    Cells.Find(What:="central", After:=ActiveCell, LookIn:=xlFormulas2, _
        LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlNext, _
        MatchCase:=False, SearchFormat:=False).Activate
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .Color = 65535
        .TintAndShade = 0
        .PatternTintAndShade = 0
    End With
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .Color = 13434777
        .TintAndShade = 0
        .PatternTintAndShade = 0
    End With
    Next i
End Sub
Sub AddComission()
'
' AddComission Macro
' Calculate 10% comission based on total
'
' Keyboard Shortcut: Ctrl+m
'
    ActiveCell.Offset(0, 2).Range("A1").Select
    Selection.FormulaR1C1 = "=RC[-2]*0.1"
    Selection.NumberFormat = "$#,##0.00"
End Sub
Sub CopyEvery5()
'
' CopyEvery5 Macro
' Copy every 5
'
' Keyboard Shortcut: Ctrl+y
'
    Sheets("Sales").Select
    Range("A1").Select
    Range(Selection, Selection.End(xlToRight)).Select
    Selection.Copy
    Sheets("Every5").Select
    ActiveCell.Select
    ActiveSheet.Paste
    For k = 1 To 9
    m$ = "A" & CStr(k)
    ActiveCell.Offset(1, 0).Range(m$).Select
    Sheets("Sales").Select
    ActiveCell.Offset(k, 0).Range("A1").Select
    Range(Selection, Selection.End(xlToRight)).Select
    Application.CutCopyMode = False
    Selection.Copy
    Sheets("Every5").Select
    ActiveCell.Select
    ActiveSheet.Paste
    Next k
End Sub
