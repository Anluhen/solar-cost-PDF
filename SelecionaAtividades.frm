VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} SelecionaAtividades 
   Caption         =   "Selecione as Atividades"
   ClientHeight    =   6960
   ClientLeft      =   120
   ClientTop       =   468
   ClientWidth     =   3060
   OleObjectBlob   =   "SelecionaAtividades.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "SelecionaAtividades"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private Sub CheckBoxTodos_Click()
    
    If CheckBoxTodos.Value = True Then
        CheckBox400.Value = True
        CheckBox401.Value = True
        CheckBox405.Value = True
        CheckBox415.Value = True
        CheckBox420.Value = True
        CheckBox425.Value = True
        CheckBox430.Value = True
        CheckBox435.Value = True
        CheckBox440.Value = True
        CheckBox445.Value = True
        CheckBox450.Value = True
        CheckBox455.Value = True
        CheckBox460.Value = True
        CheckBox465.Value = True
        CheckBox475.Value = True
        CheckBox476.Value = True
        CheckBox477.Value = True
        CheckBox470.Value = True
        CheckBox480.Value = True
        CheckBox485.Value = True
    Else
        CheckBox400.Value = False
        CheckBox401.Value = False
        CheckBox405.Value = False
        CheckBox415.Value = False
        CheckBox420.Value = False
        CheckBox425.Value = False
        CheckBox430.Value = False
        CheckBox435.Value = False
        CheckBox440.Value = False
        CheckBox445.Value = False
        CheckBox450.Value = False
        CheckBox455.Value = False
        CheckBox460.Value = False
        CheckBox465.Value = False
        CheckBox475.Value = False
        CheckBox476.Value = False
        CheckBox477.Value = False
        CheckBox470.Value = False
        CheckBox480.Value = False
        CheckBox485.Value = False
    End If
    
End Sub

Sub Confirmar_Click()
    SelecionaAtividades.Hide
End Sub

Sub UserForm_Activate()
    
    Dim xPos As Long, yPos As Long
    Dim wbLeft As Long, wbTop As Long
    Dim wbWidth As Long, wbHeight As Long
    
    ' Get workbook window position and size
    wbLeft = Application.Left
    wbTop = Application.Top
    wbWidth = Application.Width
    wbHeight = Application.Height
    
    ' Calculate the position to center the UserForm
    xPos = wbLeft + (wbWidth - Me.Width) / 2
    yPos = wbTop + (wbHeight - Me.Height) / 2
    
    ' Set the UserForm start position
    Me.StartUpPosition = 0 ' Manual position
    Me.Left = xPos
    Me.Top = yPos
    
    Dim i As Long
    Dim j As Long
    Dim startRow As Long
    Dim lastRow As Long
    Dim checkboxValues As Variant
    Dim found As Boolean
    Dim allTrue As Boolean
    
    Me.Caption = "Atividades PEP " & PEP
    
    ' Define the checkbox values
    checkboxValues = Array(400, 401, 405, 415, 420, 425, 430, 435, 440, 445, 450, 455, 460, 465, 475, 476, 477, 470, 480, 485)
    
    ' Convert numbers to string format with wildcards
    ReDim checkboxValuesStrings(LBound(checkboxValues) To UBound(checkboxValues))
    For i = LBound(checkboxValues) To UBound(checkboxValues)
        checkboxValuesStrings(i) = CStr(checkboxValues(i)) ' Convert to string
    Next i
    
    ' Define the starting row (adjust as needed)
    startRow = 2  ' Change this to your desired starting row
    
    ' Find the last row in column C
    lastRow = ws.Cells(ws.Rows.Count, "C").End(xlUp).Row
    
    ' Loop through each checkbox value
    For j = startRow To lastRow
    
        If Not ws.Range("C" & j).EntireRow.Hidden Then
    
            found = False
            
            ' Check if the checkbox value exists in column C
            For i = LBound(checkboxValuesStrings) To UBound(checkboxValuesStrings)
                If Right(ws.Range("C" & j).Value, Len(checkboxValuesStrings(i))) = checkboxValuesStrings(i) Then
                    found = True
                    Exit For
                End If
            Next i
            
            ' Set the checkbox value based on the found status
            If found Then
                Me.Controls("CheckBox" & checkboxValuesStrings(i)).Value = True
            End If
            
            allTrue = False
            
            For i = LBound(checkboxValuesStrings) To UBound(checkboxValuesStrings)
                If Me.Controls("CheckBox" & checkboxValuesStrings(i)).Value = False Then
                    allTrue = False
                    Exit For
                End If
            Next i
        
        End If
        
        If allTrue Then
            Exit For
        End If
    Next j
End Sub
