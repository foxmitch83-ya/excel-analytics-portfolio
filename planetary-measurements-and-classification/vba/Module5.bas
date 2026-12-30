Attribute VB_Name = "Module5"
Private Sub Worksheet_Change(ByVal Target As Range)
    Dim ws As Worksheet
    Set ws = Me
    
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    
    ' Define your main calculator rows (adjust as needed)
    Dim calcRows As Range
    Set calcRows = ws.Range("B6:B100")   ' Change if your inputs start elsewhere
    
    If Not Intersect(Target, calcRows) Is Nothing Then
        Dim rowNum As Long
        rowNum = Target.Row
        
        ' === CORE CALCULATIONS (add more as needed) ===
        
        ' Distance (m) from Parallax (arcsec) - Column D
        If ws.Cells(rowNum, 2).Value > 0 Then   ' Column B = Parallax
            ws.Cells(rowNum, 4).Value = 3.08567758146719E+16 / ws.Cells(rowNum, 2).Value
        End If
        
        ' Distance (AU) - Column E
        If ws.Cells(rowNum, 4).Value <> 0 Then
            ws.Cells(rowNum, 5).Value = ws.Cells(rowNum, 4).Value / 149597870700#
        End If
        
        ' Luminosity (W) from Flux - Column H (assuming Flux in G)
        If ws.Cells(rowNum, 7).Value > 0 And ws.Cells(rowNum, 4).Value > 0 Then
            ws.Cells(rowNum, 8).Value = ws.Cells(rowNum, 7).Value * 4 * Application.WorksheetFunction.Pi() * (ws.Cells(rowNum, 4).Value ^ 2)
        End If
        
        ' Solar Luminosity (Ls) - Column I
        If ws.Cells(rowNum, 8).Value <> 0 Then
            ws.Cells(rowNum, 9).Value = ws.Cells(rowNum, 8).Value / 3.826E+26
        End If
        
        ' Temperature from Peak Wavelength (Wien's Law) - Column L
        If ws.Cells(rowNum, 11).Value > 0 Then   ' Column K = Peak wavelength (nm)
            ws.Cells(rowNum, 12).Value = 2897771 / ws.Cells(rowNum, 11).Value
        End If
        
        ' **Solar Radius (Rs)** - Column N (Stefan-Boltzmann)
        If ws.Cells(rowNum, 8).Value > 0 And ws.Cells(rowNum, 12).Value > 0 Then
            Dim L As Double, T As Double
            L = ws.Cells(rowNum, 8).Value
            T = ws.Cells(rowNum, 12).Value
            ws.Cells(rowNum, 14).Value = Sqr(L / (4 * Application.WorksheetFunction.Pi() * 0.00000005670367 * (T ^ 4))) / 695700000#
        End If
        
        ' Lifetime (years) rough estimate - Column O
        If ws.Cells(rowNum, 13).Value > 0 Then   ' Column M = Solar Mass
            ws.Cells(rowNum, 15).Value = 10000000000# * (ws.Cells(rowNum, 13).Value ^ -2.5)
        End If
        
        ' Kepler's 3rd Law - Orbital Radius (AU) - Column V
        If ws.Cells(rowNum, 21).Value > 0 And ws.Cells(rowNum, 13).Value > 0 Then   ' Orbital Period (days) in U
            ws.Cells(rowNum, 22).Value = ((ws.Cells(rowNum, 21).Value / 365.25) ^ 2 * ws.Cells(rowNum, 13).Value) ^ (1 / 3)
        End If
        
        ' Planet Effective Temperature (K) - Blackbody
        If ws.Cells(rowNum, 31).Value > 0 Then   ' Flux at Planet in AC
            ws.Cells(rowNum, 35).Value = ((ws.Cells(rowNum, 31).Value * (1 - ws.Cells(rowNum, 32).Value) / (4 * 0.00000005670367)) ^ 0.25)
        End If
        
        ' Density
        If ws.Cells(rowNum, 29).Value > 0 And ws.Cells(rowNum, 30).Value > 0 Then
            ws.Cells(rowNum, 31).Value = ws.Cells(rowNum, 29).Value / ws.Cells(rowNum, 30).Value   ' Mass(g) / Volume(cm³)
        End If
    End If
    
    Application.EnableEvents = True
    Application.ScreenUpdating = True
End Sub
Sub s()

End Sub
