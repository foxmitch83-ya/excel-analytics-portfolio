Sub CopyEvery5()
'
' CopyEvery5 Macro
' Copys evey 5
'
' Keyboard Shortcut: Ctrl+t
'
    Sheets("AuditData").Select
    Range("A1").Select
    Range(Selection, Selection.End(xlToRight)).Select
    Selection.Copy
    Sheets("High Priority Sheet").Select
    ActiveCell.Select
    ActiveSheet.Paste
    For k = 1 To 10

    ActiveCell.Offset(1, 0).Range("A1").Select
    Sheets("AuditData").Select
    ActiveCell.Offset(5, 0).Range("A1").Select
    Range(Selection, Selection.End(xlToRight)).Select
    Application.CutCopyMode = False
    Selection.Copy
    Sheets("High Priority Sheet").Select
    ActiveCell.Select
    ActiveSheet.Paste
    Next k
End Sub
