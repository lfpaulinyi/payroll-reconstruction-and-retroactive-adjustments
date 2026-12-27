Attribute VB_Name = "HistoricalPayrollExtraction"
' Historic VBA by Luis Felipe Paulinyi (pre-generative-AI).
' Portfolio edition, 2026: comments translated and identifying constants generalized with AI assistance.
' ARCHIVAL SOURCE: original workbook layout is not provided; do not execute against real data.
Sub Macro1()
'
' Extract payroll history.
' Read data from the workbook containing all payroll records.
' The historical source workbook must be open.
'
Dim progressao(2, 18) As String
Dim matricula_c, folha, arquivo As String
Dim flag As Boolean

Windows("DemoUnit.xlsm").Activate  ' Change the filename for each processing unit.
'
' Count populated rows.
upag = Cells(2, 4)
Sheets("EmployeeList").Select
arquivo = upag & ".xlsm"
i = 2
While Cells(i, 1) <> ""
    i = i + 1
Wend
linhas = i - 1

For i = 2 To linhas
    flag = False
    Nome = Cells(i, 1)
    matricula = Cells(i, 2)
    matricula_c = CStr(matricula)
    portaria = Cells(i, 6)
    For j = 1 To 18
        progressao(1, j) = Cells(1, j + 6)
        progressao(2, j) = Cells(i, j + 6)
    Next j
    Sheets.Add After:=ActiveSheet
    ActiveSheet.Name = matricula
    Columns("A:A").Select
    Selection.NumberFormat = "@"

    Cells(1, 1) = "Name:"
    Cells(1, 2) = Nome
    Cells(2, 1) = "Employee ID:"
    Cells(2, 2) = matricula
    Cells(2, 3) = "Progression order:"
    Cells(2, 4) = portaria
    
    Columns("H:H").Select
    Selection.NumberFormat = "@"

    
    For j = 1 To 18
        Cells(j + 4, 8) = progressao(1, j)
        Cells(j + 4, 9) = progressao(2, j)
    Next j

    
    l = 4
    
    Windows("PayrollHistory.xlsm").Activate
' Select the applicable partition of the payroll history.
    If matricula > 500000 Then
        Sheets("HistoryPart2").Select
    Else
        Sheets("HistoryPart1").Select
    End If
    
    For k = 1 To 10000
' When the employee identifier is found, select the relevant pay components.
        If Cells(k, 1) = matricula Then
            rubrica = Cells(k, 6)
            If rubrica = 101 Or rubrica = 102 Or rubrica = 103 Or rubrica = 105 Or rubrica = 106 Or rubrica = 108 Or rubrica = 107 Or rubrica = 103 Or rubrica = 104 Then
                flag = True
                folha = Cells(k, 4)
                R_D = Cells(k, 5)
                N_rubrica = Cells(k, 7)
                valor = Cells(k, 11)
                Windows(arquivo).Activate
                Sheets(matricula_c).Select
                Cells(l, 1) = folha
                Cells(l, 2) = R_D
                Cells(l, 3) = rubrica
                Cells(l, 4) = N_rubrica
                Cells(l, 5) = valor
                l = l + 1
                
' Return to the payroll history workbook.
                Windows("PayrollHistory.xlsm").Activate
                If matricula > 500000 Then
                    Sheets("HistoryPart2").Select
                Else
                    Sheets("HistoryPart1").Select
                End If
            End If
        Else
' Stop scanning after all records for this employee have been read.
            If Cells(k, 1) > matricula Then k = 10000
        End If
    Next k
  
    Windows(upag & ".xlsm").Activate
    Sheets("EmployeeList").Select

Next i

End Sub


