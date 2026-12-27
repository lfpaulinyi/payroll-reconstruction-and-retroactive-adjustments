Attribute VB_Name = "HistoricalRemunerationCalculation"
' Historic VBA by Luis Felipe Paulinyi (pre-generative-AI).
' Portfolio edition, 2026: comments translated and identifying constants generalized with AI assistance.
' ARCHIVAL SOURCE: original workbook layout is not provided; do not execute against real data.
Sub Macro2()
'
' Prepare the extracted records for processing.
'
Dim planilha As String

'
' Count populated rows containing the employee payroll records.
i = 4
While Cells(i, 1) <> 0
i = i + 1
Wend

planilha = Cells(2, 2)  ' Store the worksheet name so it can be reactivated later.

' Insert a new column.
Columns("F:F").Select
Selection.Insert Shift:=xlToRight, CopyOrigin:=xlFormatFromLeftOrAbove
    
' Split the payroll period into month and year, then construct a sortable date.
For j = 4 To i - 1
    Cells(j, 6) = "=LEFT(RC[-5],3)"
        Select Case Cells(j, 6)
            Case "JAN"
                Cells(j, 6) = 1
            Case "FEV"
                Cells(j, 6) = 2
            Case "MAR"
                Cells(j, 6) = 3
            Case "ABR"
                Cells(j, 6) = 4
            Case "MAI"
                Cells(j, 6) = 5
            Case "JUN"
                Cells(j, 6) = 6
            Case "JUL"
                Cells(j, 6) = 7
            Case "AGO"
                Cells(j, 6) = 8
            Case "SET"
                Cells(j, 6) = 9
            Case "OUT"
                Cells(j, 6) = 10
            Case "NOV"
                Cells(j, 6) = 11
            Case "DEZ"
                Cells(j, 6) = 12
        End Select
    Cells(j, 7) = "=RIGHT(RC[-6],4)"
    Cells(j, 8) = "=DATE(RC[-1],RC[-2],1)"
Next j

' Sort the remuneration records chronologically.
    Range("A4:H" & i - 1).Select
    ActiveWorkbook.Worksheets(planilha).Sort.SortFields.Clear
    ActiveWorkbook.Worksheets(planilha).Sort.SortFields.Add Key:=Range("H4:H" & i - 1 _
        ), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
    With ActiveWorkbook.Worksheets(planilha).Sort
        .SetRange Range("A4:H" & i - 1)
        .Header = xlGuess
        .MatchCase = False
        .Orientation = xlTopToBottom
        .SortMethod = xlPinYin
        .Apply
    End With

End Sub


Sub Macro3()

Dim mais_linha As Boolean
Dim remun(5) As Double
Dim rub_remun(5) As String



' Count remuneration rows.
i = 4
While Cells(i, 1) <> 0
i = i + 1
Wend
registros = i - 1  ' Count payroll history rows for the next lookup.

data_inic = Cells(4, 8)
mes = Cells(4, 6)
ano = Cells(4, 7)
matricula = Cells(2, 2)
portaria = Cells(2, 4)

' Set the column headings.
Cells(1, 14) = "PAYMENTS"
Cells(2, 14) = "BASE PAY"
Cells(2, 15) = "VACATION"
Cells(2, 16) = "SERVICE BONUS"
Cells(2, 17) = "YEAR-END BONUS"
Cells(2, 18) = "ALLOWANCE A"
Cells(2, 19) = "ALLOWANCE B"
Cells(2, 20) = "ALLOWANCE C"
Cells(2, 21) = "CONSOLIDATED PAY"

Cells(1, 22) = "DEDUCTIONS"
Cells(2, 22) = "BASE PAY"
Cells(2, 23) = "VACATION"
Cells(2, 24) = "SERVICE BONUS"
Cells(2, 25) = "YEAR-END BONUS"
Cells(2, 26) = "ALLOWANCE A"
Cells(2, 27) = "ALLOWANCE B"
Cells(2, 28) = "ALLOWANCE C"
Cells(2, 29) = "CONSOLIDATED PAY"
Cells(2, 30) = "TOTAL PAID"

Cells(2, 31) = "GRADE/STEP"

Cells(2, 32) = "ORDER GRADE/STEP"
Cells(2, 33) = "Total Due"
Cells(2, 34) = "Vacation"
Cells(2, 35) = "Service Bonus"
Cells(2, 36) = "Year-end Bonus"
Cells(2, 37) = "Total Regular Pay"
Cells(2, 38) = "Expected Pay"
Cells(2, 43) = "Expected Components"



linha = 4
coluna = 12
' Start building the monthly remuneration table.
Do Until mes = 8 And ano = 2016
    
    Cells(linha, coluna) = mes & " - " & ano  ' linha = output row.
    mais_linha = False  ' coluna = output column.
    
    For i = 4 To registros  ' Look up the remuneration records.
        
        data = Cells(i, 8)  ' data = remuneration date.
            
' Find the month in the payroll history.
        If Cells(i, 6) = mes And Cells(i, 7) = CStr(ano) Then
            
' Determine whether the entry is a payment or deduction.
' PAYMENTS
            If Cells(i, 2) = "R" Then
            
' Identify the pay component and its output column.
' If a pay component already has an entry, accumulate additional values on the next row.
' Base salary
                If Cells(i, 3) = 101 Then
                    If Cells(linha, 14) = "" Then  ' If the cell has no entry, write to the first row.
                        Cells(linha, 14) = CDbl(Cells(i, 5))
                        VB = CDbl(Cells(i, 5))
                        C_P = buscaclassepadrao(VB, data, matricula)
                        Cells(linha, 31) = C_P
                        C_P_port = classe_portaria(data, portaria)
                        Cells(linha, 32) = C_P_port
' Output the applicable remuneration schedule.
                            Sheets("PaySchedule").Activate
                            lin = 23
                            col = 54
                            While data < Cells(lin, col) Or Cells(lin, col) = ""
                                col = col - 1
                                If col = 0 Then col = 56
                            Wend
                            While Cells(lin, col) <> C_P_port And lin < 43
                                lin = lin + 1
                            Wend
                            If col = 56 Or lin = 43 Then
                                Sheets(CStr(matricula)).Activate
                                Cells(linha, 37) = "Pay not found"
                            Else
                                t = 1
                                While Cells(lin, col + 1) <> ""
                                    rub_remun(t) = Cells(24, col + 1)
                                    remun(t) = Cells(lin, col + 1)
                                    col = col + 1
                                    t = t + 1
                                Wend
                                t = t - 1
                                Sheets(CStr(matricula)).Activate
                                For u = 1 To t
                                    Cells(linha, 37 + u) = remun(u)
                                    Cells(linha, 42 + u) = rub_remun(u)
                                Next u
                            End If
                    Else  ' If a record already exists on the first row, accumulate it on the second.
                        Cells(linha + 1, 14) = CDbl(Cells(linha + 1, 14)) + CDbl(Cells(i, 5))
                        mais_linha = True
                    End If
                End If
                
' Vacation supplement
                If Cells(i, 3) = 102 Then
                    If Cells(linha, 15) = "" Then
                        Cells(linha, 15) = CDbl(Cells(i, 5))
                    Else  ' If a record already exists on the first row, accumulate it on the second.
                        Cells(linha + 1, 15) = CDbl(Cells(linha + 1, 15)) + CDbl(Cells(i, 5))
                        mais_linha = True
                    End If
                End If
                
' Length-of-service supplement
                If Cells(i, 3) = 103 Then
                    If Cells(linha, 16) = "" Then
                        Cells(linha, 16) = CDbl(Cells(i, 5))
                    Else  ' If a record already exists on the first row, accumulate it on the second.
                        Cells(linha + 1, 16) = CDbl(Cells(linha + 1, 16)) + CDbl(Cells(i, 5))
                        mais_linha = True
                    End If
                End If
                
' Year-end bonus
                If Cells(i, 3) = 104 Then
                    If Cells(linha, 17) = "" Then
                        Cells(linha, 17) = CDbl(Cells(i, 5))
                    Else  ' If a record already exists on the first row, accumulate it on the second.
                        Cells(linha + 1, 17) = CDbl(Cells(linha + 1, 17)) + CDbl(Cells(i, 5))
                        mais_linha = True
                    End If
                End If
                
' Allowance A
                If Cells(i, 3) = 105 Then
                    If Cells(linha, 18) = "" Then
                        Cells(linha, 18) = CDbl(Cells(i, 5))
                    Else  ' If a record already exists on the first row, accumulate it on the second.
                        Cells(linha + 1, 18) = CDbl(Cells(linha + 1, 18)) + CDbl(Cells(i, 5))
                        mais_linha = True
                    End If
                End If
                
' Allowance B
                If Cells(i, 3) = 106 Then
                    If Cells(linha, 19) = "" Then
                        Cells(linha, 19) = CDbl(Cells(i, 5))
                    Else  ' If a record already exists on the first row, accumulate it on the second.
                        Cells(linha + 1, 19) = CDbl(Cells(linha + 1, 19)) + CDbl(Cells(i, 5))
                        mais_linha = True
                    End If
                End If
                
' Allowance C
                If Cells(i, 3) = 107 Then
                    If Cells(linha, 20) = "" Then
                        Cells(linha, 20) = CDbl(Cells(i, 5))
                    Else  ' If a record already exists on the first row, accumulate it on the second.
                        Cells(linha + 1, 20) = CDbl(Cells(linha + 1, 20)) + CDbl(Cells(i, 5))
                        mais_linha = True
                    End If
                End If
                
' Consolidated salary
                If Cells(i, 3) = 108 Then
                    If Cells(linha, 21) = "" Then
                        Cells(linha, 21) = CDbl(Cells(i, 5))
                        subsidio = CDbl(Cells(i, 5))
                        C_P = buscaclassepadrao(subsidio, data, matricula)
                        Cells(linha, 31) = C_P
                        C_P_port = classe_portaria(data, portaria)
                        Cells(linha, 32) = C_P_port
' Output the applicable remuneration schedule.
                            Sheets("PaySchedule").Activate
                            lin = 23
                            col = 54
                            While data < Cells(lin, col) Or Cells(lin, col) = ""
                                col = col - 1
                                If col = 0 Then col = 56
                            Wend
                            While Cells(lin, col) <> C_P_port And lin < 43
                                lin = lin + 1
                            Wend
                            If col = 56 Or lin = 43 Then
                                Sheets(CStr(matricula)).Activate
                                Cells(linha, 37) = "Pay not found"
                            Else
                                t = 1
                                While Cells(lin, col + 1) <> ""
                                    rub_remun(t) = Cells(24, col + 1)
                                    remun(t) = Cells(lin, col + 1)
                                    col = col + 1
                                    t = t + 1
                                Wend
                                t = t - 1
                                Sheets(CStr(matricula)).Activate
                                For u = 1 To t
                                    Cells(linha, 37 + u) = remun(u)
                                    Cells(linha, 42 + u) = rub_remun(u)
                                Next u
                            End If
                    Else
                        Cells(linha + 1, 21) = CDbl(Cells(linha + 1, 21)) + CDbl(Cells(i, 5))
                        mais_linha = True
                    End If
                End If
                
' DEDUCTIONS
            Else
' Identify the pay component and its output column.
' If a pay component already has an entry, accumulate additional values on the next row.
' Base salary
                If Cells(i, 3) = 101 Then
                    If Cells(linha, 22) = "" Then
                        Cells(linha, 22) = CDbl(Cells(i, 5))
                    Else
                        Cells(linha + 1, 22) = CDbl(Cells(linha + 1, 22)) + CDbl(Cells(i, 5))
                        mais_linha = True
                    End If
                End If
                
' Vacation supplement
                If Cells(i, 3) = 102 Then
                    If Cells(linha, 23) = "" Then
                        Cells(linha, 23) = CDbl(Cells(i, 5))
                    Else  ' If a record already exists on the first row, accumulate it on the second.
                        Cells(linha + 1, 23) = CDbl(Cells(linha + 1, 23)) + CDbl(Cells(i, 5))
                        mais_linha = True
                    End If
                End If
                
' Length-of-service supplement
                If Cells(i, 3) = 103 Then
                    If Cells(linha, 24) = "" Then
                        Cells(linha, 24) = CDbl(Cells(i, 5))
                    Else  ' If a record already exists on the first row, accumulate it on the second.
                        Cells(linha + 1, 24) = CDbl(Cells(linha + 1, 24)) + CDbl(Cells(i, 5))
                        mais_linha = True
                    End If
                End If
                
' Year-end bonus
                If Cells(i, 3) = 104 Then
                    If Cells(linha, 25) = "" Then
                        Cells(linha, 25) = CDbl(Cells(i, 5))
                    Else  ' If a record already exists on the first row, accumulate it on the second.
                        Cells(linha + 1, 25) = CDbl(Cells(linha + 1, 25)) + CDbl(Cells(i, 5))
                        mais_linha = True
                    End If
                End If
                
' Allowance A
                If Cells(i, 3) = 105 Then
                    If Cells(linha, 26) = "" Then
                        Cells(linha, 26) = CDbl(Cells(i, 5))
                    Else
                        Cells(linha + 1, 26) = CDbl(Cells(linha + 1, 26)) + CDbl(Cells(i, 5))
                        mais_linha = True
                    End If
                End If
                
' Allowance B
                If Cells(i, 3) = 106 Then
                    If Cells(linha, 27) = "" Then
                        Cells(linha, 27) = CDbl(Cells(i, 5))
                    Else
                        Cells(linha + 1, 27) = CDbl(Cells(linha + 1, 27)) + CDbl(Cells(i, 5))
                        mais_linha = True
                    End If
                End If
                
' Allowance C
                If Cells(i, 3) = 107 Then
                    If Cells(linha, 28) = "" Then
                        Cells(linha, 28) = CDbl(Cells(i, 5))
                    Else
                        Cells(linha + 1, 28) = CDbl(Cells(linha + 1, 28)) + CDbl(Cells(i, 5))
                        mais_linha = True
                    End If
                End If
                
' Consolidated salary
                If Cells(i, 3) = 108 Then
                    If Cells(linha, 29) = "" Then
                        Cells(linha, 29) = CDbl(Cells(i, 5))
                    Else
                        Cells(linha + 1, 29) = CDbl(Cells(linha + 1, 29)) + CDbl(Cells(i, 5))
                        mais_linha = True
                    End If
                End If
            End If
        End If
    Next i
    
' Sum the relevant pay components into the totalizer.
    totalizador = 0
    If mais_linha = True Then
        For x = 14 To 21
            totalizador = totalizador + Cells(linha, x) + Cells(linha + 1, x) - Cells(linha, x + 8)
        Next x
    Else
        For x = 14 To 21
            totalizador = totalizador + Cells(linha, x) - Cells(linha, x + 8)
        Next x
    End If
    
' Calculate the expected amount due under the grade and step of the progression order.
    totalizador_dev_ant = totalizador_dev
    totalizador_dev = 0
' Only sum amounts when the order determines a grade and step.
    If Cells(linha, 32) <> "Grade not specified by order" Then
        For x = 38 To 42
            totalizador_dev = totalizador_dev + Cells(linha, x)
        Next x
' If a length-of-service supplement was paid, recalculate it for the grade and step in the order.
        anuenio_val_ant = anuenio_val
        anuenio_val = 0
        If Cells(linha, 16) <> "" Then
            anuenio = Cells(linha, 16) / Cells(linha, 14)
            anuenio_val = Round(anuenio * Cells(linha, 37), 2)
        End If
' If vacation pay was received, calculate the amount due for the applicable grade and step.
        ferias_val = 0
        If Cells(linha, 15) <> "" Then
            If Cells(linha, 15) / totalizador > 0.2 Then
                ferias_val = Round((totalizador_dev + anuenio_val) * (1 / 3), 2)
            Else
                ferias_val = Round((totalizador_dev + anuenio_val - totalizador_dev_ant - anuenio_val_ant) * (1 / 3), 2)
            End If
        End If
    
' Include the year-end bonus by adding another month of December remuneration.
        GN_val = 0
        If mes = 12 Then
            GN_val = totalizador_dev
        End If
    
    
    
    
    Cells(linha, 37) = totalizador_dev
    Cells(linha, 36) = GN_val
    Cells(linha, 35) = anuenio_val
    Cells(linha, 34) = ferias_val
    Cells(linha, 33) = totalizador_dev + anuenio_val + ferias_val + GN_val
    
    End If
    
    Cells(linha, 30) = totalizador
    
' Advance to the next month.
    mes = mes + 1
    linha = linha + 1
    If mais_linha = True Then linha = linha + 1
    
    mais_linha = False
    
    If mes = 13 Then
        mes = 1
        ano = ano + 1
    End If
Loop

End Sub

Function buscaclassepadrao(VB, data, matricula) As String

Sheets("PaySchedule").Activate

k = 15  ' Start with the last base-salary column and work backwards.

While data < Cells(1, k) Or k = 1
    k = k - 1
Wend

If k = 1 Then
    buscaclassepadrao = "Grade/step not found"  ' Remuneration date not found.
Else
    m = 4  ' Search for the grade and step from worksheet row 4.
    While VB <> Cells(m, k) And m < 22
        m = m + 1
    Wend
    If m > 21 Then
        buscaclassepadrao = "Grade/step not found"
    Else
        buscaclassepadrao = Cells(m, 1)
    End If
End If

Sheets(CStr(matricula)).Activate

End Function

Function classe_portaria(data, portaria)

Dim classe(18) As String
Dim data_prog(18) As Date
Dim p As Integer


Select Case portaria
    Case 9001
' Only records 1 through 14 matter.
        For n = 5 To 22  ' The information begins in worksheet row 5.
            classe(n - 4) = Cells(n, 10)
           data_prog(n - 4) = Cells(n, 9)
        Next n
' Find the first populated record.
        n = 1
        While classe(n) = CStr(0) Or classe(n) = ""
            n = n + 1
        Wend
        data_prog1 = data_prog(n)  ' Date of the first progression.
' Fill gaps in the grade-and-step array.
        For o = n + 1 To 14  ' Until the end of the order period.
            If classe(o) = "" Or classe(o) = "0" Then classe(o) = classe(o - 1)
        Next o
        
        If classe(n) = "AII" Then  ' If the initial step is AII, return AI until the first progression date.
            If data < data_prog1 Then
                classe_portaria = "AI"
            Else
                p = n  ' p indexes the progression array.
                While data >= data_prog(p) And p < 14  ' Continue while the comparison date falls within the progression array and index bounds.
                    p = p + 1
                Wend
                If p < 14 Then  ' Adjust the boundary for orders that cover a longer period.
                    classe_portaria = classe(p - 1)
                Else
                    If data = data_prog(14) Then  ' If the date equals the last entry in the order.
                        classe_portaria = classe(p)
                    Else
                        If data < data_prog(14) Then
                            classe_portaria = classe(p - 1)
                        Else
                            classe_portaria = "Grade not specified by order"  ' If the date is later than the last entry in the order.
                        End If
                    End If
                End If
            End If
        End If

    Case 9002
' Only records 1 through 17 matter.
        For n = 5 To 22  ' The information begins in worksheet row 5.
            classe(n - 4) = Cells(n, 10)
           data_prog(n - 4) = Cells(n, 9)
        Next n
' Find the first populated record.
        n = 1
        While classe(n) = CStr(0) Or classe(n) = ""
            n = n + 1
        Wend
        data_prog1 = data_prog(n)  ' Date of the first progression.
' Fill gaps in the grade-and-step array.
        For o = n + 1 To 17  ' Until the end of the order period.
            If classe(o) = "" Or classe(o) = "0" Then classe(o) = classe(o - 1)
        Next o
        
        If classe(n) = "AII" Then  ' If the initial step is AII, return AI until the first progression date.
            If data < data_prog1 Then
                classe_portaria = "AI"
            Else
                p = n  ' p indexes the progression array.
                While data >= data_prog(p) And p < 17  ' Continue while the comparison date falls within the progression array and index bounds.
                    p = p + 1
                Wend
                If p < 17 Then  ' Adjust the boundary for orders that cover a longer period.
                    classe_portaria = classe(p - 1)
                Else
                    If data = data_prog(17) Then  ' If the date equals the last entry in the order.
                        classe_portaria = classe(p)
                    Else
                        If data < data_prog(17) Then
                            classe_portaria = classe(p - 1)
                        Else
                            classe_portaria = "Grade not specified by order"  ' If the date is later than the last entry in the order.
                        End If
                    End If
                End If
            End If
        End If
    
    Case 9003
' Only records 1 through 17 matter.
        For n = 5 To 22  ' The information begins in worksheet row 5.
            classe(n - 4) = Cells(n, 10)
           data_prog(n - 4) = Cells(n, 9)
        Next n
' Find the first populated record.
        n = 1
        While classe(n) = CStr(0) Or classe(n) = ""
            n = n + 1
        Wend
        data_prog1 = data_prog(n)  ' Date of the first progression.
' Fill gaps in the grade-and-step array.
        For o = n + 1 To 17  ' Until the end of the order period.
            If classe(o) = "" Or classe(o) = "0" Then classe(o) = classe(o - 1)
        Next o
        
        If classe(n) = "AII" Then  ' If the initial step is AII, return AI until the first progression date.
            If data < data_prog1 Then
                classe_portaria = "AI"
            Else
                p = n  ' p indexes the progression array.
                While data >= data_prog(p) And p < 17  ' Continue while the comparison date falls within the progression array and index bounds.
                    p = p + 1
                Wend
                If p < 17 Then  ' Adjust the boundary for orders that cover a longer period.
                    classe_portaria = classe(p - 1)
                Else
                    If data = data_prog(17) Then  ' If the date equals the last entry in the order.
                        classe_portaria = classe(p)
                    Else
                        If data < data_prog(17) Then
                            classe_portaria = classe(p - 1)
                        Else
                            classe_portaria = "Grade not specified by order"  ' If the date is later than the last entry in the order.
                        End If
                    End If
                End If
            End If
        End If
    
    Case 9004
' Only records 1 through 18 matter.
        For n = 5 To 22  ' The information begins in worksheet row 5.
            classe(n - 4) = Cells(n, 10)
           data_prog(n - 4) = Cells(n, 9)
        Next n
' Find the first populated record.
        n = 1
        While classe(n) = CStr(0) Or classe(n) = ""
            n = n + 1
        Wend
        data_prog1 = data_prog(n)  ' Date of the first progression.
' Fill gaps in the grade-and-step array.
        For o = n + 1 To 18  ' Until the end of the order period.
            If classe(o) = "" Or classe(o) = "0" Then classe(o) = classe(o - 1)
        Next o
        
        If classe(n) = "AII" Then  ' If the initial step is AII, return AI until the first progression date.
            If data < data_prog1 Then
                classe_portaria = "AI"
            Else
                p = n  ' p indexes the progression array.
                While data >= data_prog(p) And p < 18  ' Continue while the comparison date falls within the progression array and index bounds.
                    p = p + 1
                Wend
                If p < 18 Then  ' Adjust the boundary for orders that cover a longer period.
                    classe_portaria = classe(p - 1)
                Else
                    If data = data_prog(18) Then  ' If the date equals the last entry in the order.
                        classe_portaria = classe(p)
                    Else
                        If data < data_prog(18) Then
                            classe_portaria = classe(p - 1)
                        Else
                            classe_portaria = "Grade not specified by order"  ' If the date is later than the last entry in the order.
                        End If
                    End If
                End If
            End If
        End If

    Case 9005
' Only records 1 through 18 matter.
        For n = 5 To 22  ' The information begins in worksheet row 5.
            classe(n - 4) = Cells(n, 10)
           data_prog(n - 4) = Cells(n, 9)
        Next n
' Find the first populated record.
        n = 1
        While classe(n) = CStr(0) Or classe(n) = ""
            n = n + 1
        Wend
        data_prog1 = data_prog(n)  ' Date of the first progression.
' Fill gaps in the grade-and-step array.
        For o = n + 1 To 18  ' Until the end of the order period.
            If classe(o) = "" Or classe(o) = "0" Then classe(o) = classe(o - 1)
        Next o
        
        If classe(n) = "AII" Then  ' If the initial step is AII, return AI until the first progression date.
            If data < data_prog1 Then
                classe_portaria = "AI"
            Else
                p = n  ' p indexes the progression array.
                While data >= data_prog(p) And p < 18  ' Continue while the comparison date falls within the progression array and index bounds.
                    p = p + 1
                Wend
                If p < 18 Then  ' Adjust the boundary for orders that cover a longer period.
                    classe_portaria = classe(p - 1)
                Else
                    If data = data_prog(18) Then  ' If the date equals the last entry in the order.
                        classe_portaria = classe(p)
                    Else
                        If data < data_prog(18) Then
                            classe_portaria = classe(p - 1)
                        Else
                            classe_portaria = "Grade not specified by order"  ' If the date is later than the last entry in the order.
                        End If
                    End If
                End If
            End If
        End If
       
    Case Else
        classe_portaria = "Progression order not found"
End Select

End Function




