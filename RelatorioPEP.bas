Attribute VB_Name = "RelatorioPEP"
Option Explicit

Public wb As Workbook
Public ws As Worksheet
Public PEP As String

Sub SeparaAtividadePEPMes(Optional DoNotShowOnMacroList As Boolean = True)
    
    ' Otimiza o tempo de execução do código
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    
    Dim filePaths As Variant
    Dim lastRow As Long
    Dim startRow As Long
    Dim Datas As Variant
    Dim StartDate As String
    Dim EndDate As String
    Dim oldPath As String
    Dim ThisMonth As VbMsgBoxResult
    
    Dim i As Long
    
    ' Prompt the user to select a workbook
    filePaths = Application.GetOpenFilename( _
        FileFilter:="Excel Files (*.xls; *.xlsx; *.xlsm), *.xls; *.xlsx; *.xlsm", _
        Title:="Selecione uma planilha de custos exportada do IPEX", _
        MultiSelect:=True)

    ' Check if the user pressed Cancel
    If Not IsArray(filePaths) Then
        'MsgBox "Operação cancelada."
        Exit Sub
    End If
    
' Inicia a contagem do tempo de impressão
Dim tempo As Long
tempo = Timer

    For i = LBound(filePaths) To UBound(filePaths)
        ' Open the selected workbook
        Set wb = Workbooks.Open(filePaths(i))
        
        ' Set the worksheet (for example, using the first worksheet)
        Set ws = wb.Sheets(1) ' You can modify this to specify a different sheet if needed
        
        'Limpa os filtros
        If ws.AutoFilterMode Then
            ws.AutoFilterMode = False
        End If
        ws.Rows.Hidden = False
        If ws.Sort.SortFields.Count > 0 Then
            ws.Sort.SortFields.Clear
        End If
            
        startRow = 2 ' Começa a varrer a planilha depois do cabeçalho
        lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
        
        ' Chama as funções que agrupam os dados antes de imprimir
        AgrupaPorData lastRow
        AgrupaPorTarefa lastRow
        AgrupaPorPEP lastRow
        
        PEP = Mid(ws.Columns("F").Find(What:="*", _
                                  LookIn:=xlValues, _
                                  LookAt:=xlPart).Value, 1, InStrRev(ws.Columns("F").Find(What:="*", _
                                  LookIn:=xlValues, _
                                  LookAt:=xlPart).Value, "-") - 1)
        
        Datas = solicitaDatas(lastRow, startRow, StartDate, EndDate, PEP)
    
        StartDate = Datas(1)
        EndDate = Datas(2)
        ThisMonth = Datas(3)
        
        If StartDate = "" Then
            MsgBox "Nenhuma data inicial informada.", vbInformation
            GoTo Terminate
        ElseIf Not IsDate(StartDate) Or Not IsDate(EndDate) Then
            MsgBox "Uma das datas digitadas é inválida. Tente novamente.", vbInformation
            GoTo Terminate
        End If
        
        HideFilteredRows lastRow, startRow, CDate(StartDate), CDate(EndDate), ThisMonth
        
' Informa o tempo de execução na Verificação Imediata
Debug.Print Format(Timer - tempo, "0.00") & " segundos"
tempo = Timer
        
        ' Ajusta o formato de número para Reais
        ws.Range("B1:B" & lastRow).NumberFormat = "$#,##0.00"
        
        ' Ajusta a largura das colunas
        ws.Columns("A:K").AutoFit
        
        ' Formata o cabeçalho
        With ws.Rows(1)
            .Font.Bold = True
            .Font.Size = 14
        End With
        
        Application.DisplayAlerts = False
        
        oldPath = wb.Path & "\" & wb.Name
        wb.SaveAs Filename:=wb.Path & "\" & PEP & ".xlsx"
        If oldPath <> wb.Path & "\" & wb.Name Then
            Kill oldPath
        End If
        
        Application.DisplayAlerts = True
        
        ' Chama a função que exporta os PDFs
        GerarPDFs lastRow, startRow, PEP, wb.Path
        
' Informa o tempo de execução na Verificação Imediata
Debug.Print Format(Timer - tempo, "0.00") & " segundos"
        
        ' Close the workbook without saving
        wb.Close False
    Next i
    
    ' Mensagem de concluido
    MsgBox "Todas as planilhas foram verificadas.", vbInformation
          
Terminate:
    On Error Resume Next
    ' Close the workbook without saving
    wb.Close False
    On Error GoTo 0
    
    ' Desliga a otimização
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
End Sub

Function GerarPDFs(lastRow As Long, startRow As Long, PEP As String, saveLocal As String)
        
    Dim pdfLocal As String
    Dim pdfNome As String
    Dim currentRow As Long
    Dim endRow As Long
    Dim cellDate As Long
    Dim mesAno1 As String
    Dim PEP1 As String
    Dim Ativ1 As String
    Dim mesAno2 As String
    Dim copia As Integer
    Dim originalNome As String

    ' Define o diretorio onde os PDFs serão salvos
    pdfLocal = saveLocal & "\" & PEP & "\" ' Adjust the path and file name as needed
    
    ' Cria a pasta PDFs existe
    On Error Resume Next
    MkDir pdfLocal
    On Error GoTo 0
    
    ' Define a orientação da página como paisagem e ajusta todas as colunas a uma página
    With ws.PageSetup
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .PrintGridlines = True
        .CenterFooter = "Página &P of &N"
    End With
    
    ' Roda enquanto a última linha impressa não for a última linha com dados
    While endRow <= lastRow
        
        ' Ajusta a área de impressão e gera o PDF
        If Not ws.Rows(startRow).Hidden Then
        
            ' Pega o mês e o ano da linha
            mesAno1 = Format(ws.Cells(startRow, 8).Value, "mm/yyyy")
            PEP1 = ws.Cells(startRow, 7).Value
            Ativ1 = ws.Cells(startRow, 4).Value
        
            ' Verifica a área de impressão
            For currentRow = startRow To lastRow
                
                ' Pega o mês e o ano da linha
                mesAno2 = Format(ws.Cells(currentRow, 8).Value, "mm/yyyy")
            
                ' Verifica se a atividade, o PEP e o mês são iguais entre a linha anterior e a próxima
                If ws.Cells(currentRow, 7).Value = PEP1 _
                    And ws.Cells(currentRow, 4).Value = Ativ1 _
                    And mesAno1 = mesAno2 Then
                
                    ' Inclui a linha na área de impressão
                    endRow = currentRow
                Else
                    ' Para se a atividade, PEP ou mês são diferentes
                    Exit For
                End If
            Next currentRow
        
            ' Adiciona linha com o valor total das tarefas em questão
            Rows(endRow + 1 & ":" & endRow + 1).Insert Shift:=xlDown
            Range("B" & endRow + 1).Value = Application.WorksheetFunction.Sum(Range("B" & startRow & ":B" & endRow))
    
            ' Ajusta a largura das colunas
            ws.Columns("A:K").AutoFit
            
            ' Define a área de impressão
            ws.PageSetup.PrintArea = "A1:K" & endRow + 1
        
            ' Nomeia o PDF com o PEP, Data e atividade para ficar bem organizado na pasta
            pdfNome = Range("G" & endRow).Value & " - " & Year(Range("H" & endRow).Value) & "-" & Month(Range("H" & endRow).Value) & " - " & Replace(Range("D" & endRow).Value, "/", "-")
            
            ws.PageSetup.CenterHeader = pdfNome
            
            If Len(pdfNome) < 20 Then
                ' Para a execução do código caso o nome do arquivo gerado seja muito curto
                ' Indica que houve algum erro no último loop que precisa ser verificado
                MsgBox "Se você está vendo essa mensagem algo de inesperado aconteceu. Contate o suporte."
                Stop
            End If
            
            ' Verifica se já existe um arquivo com o mesmo nome
            copia = 0
            originalNome = pdfNome ' Assume pdfNome is initialized elsewhere
            
            Do
                If Dir(pdfLocal & pdfNome & ".pdf") = "" Then Exit Do
                copia = copia + 1
                pdfNome = originalNome & " - Cópia " & copia
                
                ' Check for excessive copies to prevent infinite loop
                If copia = 100 Then
                    MsgBox "Se você está vendo essa mensagem, algo de inesperado aconteceu. Contate o suporte."
                    Stop
                End If
            Loop While copia <= 100
            
            ' Exporta para PDF
            ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=pdfLocal & pdfNome, Quality:=xlQualityMinimum
            
            ' Remove a linha com o total
            Rows(endRow + 1).Delete
    
            ' Esconde as linhas para o próximo arquivo
            ws.Rows(startRow & ":" & endRow).Hidden = True
            
            ' Faz a próxima linha não impressa ser o novo início
            startRow = endRow + 1
            
            ' Para a execução ao atingir uma linha vazia
            If Range("D" & endRow).Value = "" And Range("G" & endRow).Value = "" And Range("H" & endRow).Value = "" Then
                Exit Function
            End If
        Else
            startRow = startRow + 1
            endRow = startRow
        End If
    Wend
    
End Function

Function HideFilteredRows(lastRow As Long, startRow As Long, StartDate As Date, EndDate As Date, ThisMonth As VbMsgBoxResult)
    
    Dim currentRow As Long
    Dim i As Long
    Dim nullCheckBox As Boolean
    Dim matchFound As Boolean
    Dim checkboxName As String
    
    ' Roda enquanto a última linha impressa não for a última linha com dados
    For currentRow = startRow To lastRow
    
        ' Checa se o registro está dentro do intervalo de datas indicado
        If (ws.Range("H" & currentRow) < StartDate Or ws.Range("H" & currentRow) > EndDate) Then
            ws.Range("C" & currentRow).EntireRow.Hidden = True
        End If
    
    Next currentRow
    
    If ThisMonth = vbYes Then
        Call SelecionaAtividades.UserForm_Activate
        Call SelecionaAtividades.Confirmar_Click
    Else
        SelecionaAtividades.Show
    End If
    
    ' Define the numbers corresponding to each checkbox
    Dim checkboxValues As Variant
    checkboxValues = Array(400, 401, 405, 415, 420, 425, 430, 435, 440, 445, 450, 455, 460, 465, 475, 476, 477, 470, 480, 485)
    
    ReDim numbers(0 To 0)
    nullCheckBox = True
    
    ' Loop through each checkbox value
    For i = LBound(checkboxValues) To UBound(checkboxValues)
        checkboxName = "CheckBox" & checkboxValues(i)
        
        ' Check if the checkbox is checked
        If SelecionaAtividades.Controls(checkboxName).Value = True Then
            If numbers(UBound(numbers)) <> "" Then
                ReDim Preserve numbers(0 To UBound(numbers) + 1) ' Resize array to hold the new number
            End If
            
            numbers(UBound(numbers)) = Right(checkboxName, 3) ' Add the number to the array
            nullCheckBox = False
        End If
    Next i
    
    ' Convert Collection to Array
    If UBound(numbers) = 0 And nullCheckBox Then
        numbers = Array() ' Return an empty array if no checkboxes are checked
        startRow = lastRow
    End If
    
    If UBound(numbers) = -1 Then
        MsgBox "Nenhuma atividade selecionada para esse PEP."
        ws.Rows(startRow & ":" & lastRow).EntireRow.Hidden = True
        Exit Function
    End If
   
    Dim numberStrings() As String
   
    ' Convert numbers to string format with wildcards
    ReDim numberStrings(LBound(numbers) To UBound(numbers))
    For i = LBound(numbers) To UBound(numbers)
        numberStrings(i) = CStr(numbers(i)) ' Convert to string
    Next i
    
    ' Roda enquanto a última linha impressa não for a última linha com dados
    For currentRow = startRow To lastRow
        
        If Not ws.Range("C" & currentRow).EntireRow.Hidden Then
        
            matchFound = False
        
            ' Check if the value ends with any of the specified numbers
                For i = LBound(numberStrings) To UBound(numberStrings)
                    If Right(ws.Range("C" & currentRow).Value, Len(numberStrings(i))) = numberStrings(i) Then
                        matchFound = True
                        Exit For
                    End If
                Next i
            
            ' Hide the row if no match is found
            If Not matchFound Then
                ws.Range("C" & currentRow).EntireRow.Hidden = True
            End If
        End If
    
    Next currentRow
    
End Function

Function solicitaDatas(lastRow As Long, startRow As Long, StartDate As String, EndDate As String, PEP As String) As Variant

    Dim datasTemp(1 To 3) As Variant
    Dim dataMax As Date
    Dim dataMin As Date
    Dim resposta As Integer
    
    dataMax = CDate(Application.WorksheetFunction.Max(ws.Range("H" & startRow & ":H" & lastRow)))
    dataMin = CDate(Application.WorksheetFunction.Min(ws.Range("H" & startRow & ":H" & lastRow)))
    
    If StartDate = "" Then
    
        resposta = MsgBox("PEP - " & PEP & vbCrLf & "Foram encontrados " & lastRow - 1 & " custos. Deseja filtrar as atividades desse mês?", vbYesNoCancel)
        
        If resposta = vbCancel Then
            GoTo Terminate
        ElseIf resposta = vbNo Then
            StartDate = InputBox("Informe a data inicial." & vbCrLf & "Data mais antiga: " & dataMin & vbCrLf & _
                                "Data mais recente: " & dataMax & " (dd/mm/yyyy):")
            
            If StartDate = "" Then
                GoTo Terminate
            End If
            
            EndDate = InputBox("Informe a data final." & vbCrLf & "Data mais antiga: " & dataMin & vbCrLf & _
                                "Data mais recente: " & dataMax & " (dd/mm/yyyy):")
            
            If EndDate = "" Then
                EndDate = dataMax
            End If
        ElseIf resposta = vbYes Then
            StartDate = DateSerial(Year(Date), Month(Date), 1)
            EndDate = DateSerial(Year(Date), Month(Date) + 1, 0)
        End If
        
        If Not CDate(StartDate) <= CDate(EndDate) Then
            ' Generate report for the specified date range
            MsgBox "Data de início maior que a data final."
            GoTo Terminate
        End If
    
    End If

Terminate:
    datasTemp(1) = StartDate
    datasTemp(2) = EndDate
    datasTemp(3) = resposta
    
    solicitaDatas = datasTemp
    
End Function

Function AgrupaPorData(lastRow As Long)

    ' Essa função agrupa a coluna de data em ordem da mais nova para a mais antiga
    
    Dim cell As Range
    Dim Valor As Variant
    
    ' Converte a coluna H para o formato data DD/MM/AAAA
    For Each cell In ws.Range("H1:H" & lastRow)
        If IsDate(cell.Value) Then
            Valor = DateValue(cell.Value)
            cell.Value = Valor
        End If
    Next cell
    
    ws.Range("H1:H" & lastRow).NumberFormat = "DD/MM/YYYY"

    ' Calssifica as datas
    With ws.Sort
        .SortFields.Clear 'Limpa os filtros
        .SortFields.Add key:=ws.Range("H1:H" & lastRow), _
            Order:=xlDescending 'Define a coluna das datas e a ordem decrescente
        .SetRange ws.Range("A1:K" & lastRow) 'Define quais colunas ordenar
        .Header = xlYes ' Indica existência do cabeçalho
        .Apply ' Aplica o filtro
    End With
    
End Function

Function AgrupaPorPEP(lastRow As Long)

    ' Essa função agrupa a coluna de PEP de A a Z
    
    ' Classifica os PEPs
    With ws.Sort
        .SortFields.Clear 'Limpa os filtros
        .SortFields.Add key:=ws.Range("F1:F" & lastRow), _
            Order:=xlAscending 'Define a coluna das datas e a ordem crescente
        .SetRange ws.Range("A1:K" & lastRow) 'Define quais colunas ordenar
        .Header = xlYes ' Indica existência do cabeçalho
        .Apply ' Aplica o filtro
    End With
    
End Function

Function AgrupaPorTarefa(lastRow As Long)

    ' Essa função agrupa a coluna de data por mês e ano

    ' Classifica as tarefas
    With ws.Sort
        .SortFields.Clear 'Limpa os filtros
        .SortFields.Add key:=ws.Range("D1:D" & lastRow), _
            Order:=xlAscending 'Define a coluna das datas e a ordem decrescente
        .SetRange ws.Range("A1:K" & lastRow) 'Define quais colunas ordenar
        .Header = xlYes ' Indica existência do cabeçalho
        .Apply ' Aplica o filtro
    End With
End Function

Private Function IsHttpUrl(p As String) As Boolean
    IsHttpUrl = (LCase$(Left$(p, 4)) = "http")
End Function

Private Function OneDriveLocalRoot() As String
    ' Try OneDrive for Business, then personal, then Documents
    Dim p As String
    p = Environ$("OneDriveCommercial")
    If Len(p) = 0 Then p = Environ$("OneDrive")
    If Len(p) = 0 Then p = Environ$("USERPROFILE") & "\Documents"
    OneDriveLocalRoot = p
End Function

Private Function SafeLocalBaseFolder() As String
    ' If current workbook path is URL, fall back to a local base
    If IsHttpUrl(ThisWorkbook.Path) Then
        SafeLocalBaseFolder = OneDriveLocalRoot()
    Else
        SafeLocalBaseFolder = ThisWorkbook.Path
    End If
End Function

Private Sub EnsureFolderExists(ByVal folderPath As String)
    Dim parts() As String, i As Long, cur As String
    parts = Split(folderPath, "\")
    cur = parts(0)
    For i = 1 To UBound(parts)
        cur = cur & "\" & parts(i)
        If Len(Dir(cur, vbDirectory)) = 0 Then MkDir cur
    Next i
End Sub

Private Sub SafeChDir(ByVal folderPath As String)
    ' Works even if drive letter differs
    If Len(folderPath) = 0 Then Exit Sub
    If Mid$(folderPath, 2, 1) = ":" Then ChDrive Left$(folderPath, 1)
    ChDir folderPath
End Sub

Private Function IsLocalFile(pathOrUrl As String) As Boolean
    IsLocalFile = Not IsHttpUrl(pathOrUrl)
End Function

