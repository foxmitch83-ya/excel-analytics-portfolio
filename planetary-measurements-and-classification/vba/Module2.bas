Attribute VB_Name = "Module2"

Sub MakeAllFormulasAbsolute()
    Dim cell As Range
    
    For Each cell In ActiveSheet.Cells.SpecialCells(xlCellTypeFormulas)
        cell.Formula = Application.ConvertFormula(cell.Formula, xlA1, xlA1, xlAbsolute)
    Next cell
End Sub

