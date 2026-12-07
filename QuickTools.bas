Attribute VB_Name = "QuickTools"
' Excel Quick Tools - tiny macros for everyday cleanup.
' Select some cells, then run a macro (Alt+F8).

Option Explicit

' Remove extra spaces from text in the selected cells
Public Sub TrimSpaces()
    Dim c As Range
    For Each c In Selection.Cells
        If Not c.HasFormula And VarType(c.Value) = vbString Then
            c.Value = Application.WorksheetFunction.Trim(c.Value)
        End If
    Next c
End Sub

' Convert selected text to UPPER CASE
Public Sub ToUpperCase()
    Dim c As Range
    For Each c In Selection.Cells
        If Not c.HasFormula And VarType(c.Value) = vbString Then c.Value = UCase$(c.Value)
    Next c
End Sub

' Convert selected text to lower case
Public Sub ToLowerCase()
    Dim c As Range
    For Each c In Selection.Cells
        If Not c.HasFormula And VarType(c.Value) = vbString Then c.Value = LCase$(c.Value)
    Next c
End Sub

' Convert selected text to Proper Case
Public Sub ToProperCase()
    Dim c As Range
    For Each c In Selection.Cells
        If Not c.HasFormula And VarType(c.Value) = vbString Then
            c.Value = Application.WorksheetFunction.Proper(c.Value)
        End If
    Next c
End Sub

' Replace formulas in the selection with their current values
Public Sub FormulasToValues()
    Dim area As Range
    For Each area In Selection.Areas
        area.Value = area.Value
    Next area
End Sub

' Unhide every sheet in the workbook
Public Sub UnhideAllSheets()
    Dim ws As Worksheet
    For Each ws In ActiveWorkbook.Worksheets
        ws.Visible = xlSheetVisible
    Next ws
End Sub

' Highlight duplicate values in the selection (yellow)
Public Sub HighlightDuplicates()
    Dim c As Range
    For Each c In Selection.Cells
        If Not IsEmpty(c.Value) Then
            If Application.WorksheetFunction.CountIf(Selection, c.Value) > 1 Then
                c.Interior.Color = vbYellow
            End If
        End If
    Next c
End Sub
