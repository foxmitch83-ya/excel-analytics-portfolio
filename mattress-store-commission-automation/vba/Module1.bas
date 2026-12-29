Sub CommissionCalculator()
'
' CommissionCalculator Macro
' Calculate 5% commission based on the total revenue cell for each store
'
' Keyboard Shortcut: Ctrl+k
'
    Range("H2").Select
    ActiveCell.FormulaR1C1 = "=RC[-1]*0.05"
    Range("H2").Select
    Selection.AutoFill Destination:=Range("H2:H51")
    Range("H2:H51").Select
End Sub
Sub Totals()
'
' Totals Macro
' Total Units Sold, Unit Price, Total Revenue, Commission
'
' Keyboard Shortcut: Ctrl+q
'
    Range("E52").Select
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = "=SUM(R[-51]C:R[-1]C)"
    Range("F52").Select
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = "=SUM(R[-51]C:R[-1]C)"
    Range("G52").Select
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = "=SUM(R[-51]C:R[-1]C)"
    Range("H52").Select
    With Selection.Interior
        .Pattern = xlSolid
        .PatternThemeColor = xlThemeColorAccent1
        .ThemeColor = xlThemeColorAccent1
        .TintAndShade = 0.599993896298105
        .PatternTintAndShade = 0.599993896298105
    End With
    Selection.Borders(xlDiagonalDown).LineStyle = xlNone
    Selection.Borders(xlDiagonalUp).LineStyle = xlNone
    With Selection.Borders(xlEdgeLeft)
        .LineStyle = xlContinuous
        .ThemeColor = 1
        .TintAndShade = 0
        .Weight = xlThin
    End With
    Selection.Borders(xlEdgeTop).LineStyle = xlNone
    Selection.Borders(xlEdgeBottom).LineStyle = xlNone
    With Selection.Borders(xlEdgeRight)
        .LineStyle = xlContinuous
        .ThemeColor = 1
        .TintAndShade = 0
        .Weight = xlThin
    End With
    Selection.Borders(xlInsideVertical).LineStyle = xlNone
    Selection.Borders(xlInsideHorizontal).LineStyle = xlNone
    ActiveCell.FormulaR1C1 = "=SUM"
    Range("H52").Select
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = "=SUM(R[-51]C:R[-1]C)"
    Range("E52:H52").Select
    Selection.Font.Bold = True
    Range("F52").Select
    ActiveCell.FormulaR1C1 = "=SUM(R[-51]C:R[-1]C)"
    Range("F52:H52").Select
    Range("H52").Activate
    Selection.NumberFormat = "$#,##0.00"
End Sub
Sub Every5()
'
' Every5 Macro
' Copy every 5
'
' Keyboard Shortcut: Ctrl+e
'
    Sheets("Mattress Data").Select
    ActiveCell.Select
    Range(Selection, Selection.End(xlToRight)).Select
    Selection.Copy
    Sheets("5th Rows").Select
    ActiveCell.Select
    ActiveSheet.Paste
    For k = 1 To 9
    Sheets("Mattress Data").Select
    ActiveCell.Offset(6, 0).Range("A1").Select
    Range(Selection, Selection.End(xlToRight)).Select
    Application.CutCopyMode = False
    Selection.Copy
    Sheets("5th Rows").Select
    ActiveCell.Offset(1, 0).Range("A1").Select
    ActiveSheet.Paste
    Next k
End Sub
Sub NorthRegion()
'
' NorthRegion Macro
'  Highlight each region labeled North
'
' Keyboard Shortcut: Ctrl+x
'
    Range("C6").Select
    ActiveCell.Select
    With Selection.Interior
        .Pattern = xlSolid
        .PatternThemeColor = xlThemeColorAccent1
        .Color = 65535
        .TintAndShade = 0
        .PatternTintAndShade = 0.599993896298105
    End With
    ActiveCell.Offset(1, 0).Range("A1").Select
    With Selection.Interior
        .Pattern = xlSolid
        .PatternThemeColor = xlThemeColorAccent1
        .Color = 65535
        .TintAndShade = 0
        .PatternTintAndShade = 0.799981688894314
        Next k
    End With
End Sub
Sub Macro9()
'
' Macro9 Macro
' copy every 5
'
' Keyboard Shortcut: Ctrl+z
'
    ActiveCell.Select
    Range(Selection, Selection.End(xlToRight)).Select
    Selection.Copy
    Sheets("5th Rows").Select
    ActiveCell.Offset(0, -4).Range("A1").Select
    ActiveSheet.Paste
    Sheets("Mattress Data").Select
    ActiveCell.Offset(5, 0).Range("A1").Select
    Range(Selection, Selection.End(xlToRight)).Select
    Application.CutCopyMode = False
    Selection.Copy
    Sheets("5th Rows").Select
    ActiveCell.Offset(1, 0).Range("A1").Select
    ActiveSheet.Paste
    Next k
End Sub
