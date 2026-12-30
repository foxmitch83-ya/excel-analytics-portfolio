Attribute VB_Name = "Module3"
Sub FullFormulaLockKelvinNM()
    Dim formulaRange As Range
    
    ' Change to your actual formula columns
    Set formulaRange = ActiveSheet.Range("B2:C" & ActiveSheet.Cells(Rows.Count, "A").End(xlUp).Row)
    
    ' Make absolute
    For Each cell In formulaRange.SpecialCells(xlCellTypeFormulas)
        cell.Formula = Application.ConvertFormula(cell.Formula, xlA1, xlA1, xlAbsolute)
    Next cell
    
    ' Lock + Hide formulas
    formulaRange.Locked = True
    formulaRange.Hidden = True
    
    ' Protect sheet
    ActiveSheet.Protect Password:="YourStrongPasswordHere", AllowFiltering:=True, AllowSorting:=True
    
    MsgBox "Formulas are now fully locked and hidden. Nothing inside can be changed.", vbInformation
End Sub
