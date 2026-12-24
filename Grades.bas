Attribute VB_Name = "Grades"
Option Explicit

Public Sub RecalculateGrades()
    Dim sheet As Worksheet, cell As Range
    Set sheet = ActiveWorkbook.Worksheets("Grades")
    For Each cell In sheet.Range("B2:C4")
        If IsEmpty(cell.Value) Or Not IsNumeric(cell.Value) Then
            MsgBox "Enter a number in " & cell.Address
            Exit Sub
        End If
        If cell.Value < 0 Or cell.Value > 100 Then
            MsgBox "Invalid value in " & cell.Address
            Exit Sub
        End If
    Next cell
    If Abs(Application.Sum(sheet.Range("C2:C4")) - 100) > 0.00001 Then
        MsgBox "Weights must total 100"
        Exit Sub
    End If
    sheet.Range("D2:D4").FormulaR1C1 = "=RC[-2]*RC[-1]/100"
    sheet.Range("D6").Formula = "=SUM(D2:D4)"
    sheet.Calculate
End Sub
