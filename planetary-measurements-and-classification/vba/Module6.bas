Attribute VB_Name = "Module6"
Sub UnlockAllCells_KeepFormulas()

    Dim rng As Range
    
    ' Option 1: Unlock the entire active sheet
    Set rng = ActiveSheet.Cells
    
    ' Option 2: Only unlock currently selected cells (recommended)
    ' Set rng = Selection
    
    Application.ScreenUpdating = False
    
    ' Unlock the cells without touching formulas
    rng.Locked = False
    
    ' Optional: Also remove any hidden formulas (if you want)
    ' rng.FormulaHidden = False
    
    Application.ScreenUpdating = True
    
    MsgBox "Cells have been unlocked successfully!" & vbCrLf & _
           "Formulas are preserved.", vbInformation

End Sub

