Attribute VB_Name = "basCalendario"
Public rstFeriados As ADODB.Recordset
Public m As Integer 'mes
Public d As Integer 'dia

Function fctFeriado(DATA) As Boolean

    rstFeriados.Find "DATA ='" & DATA & "'", , , 1
    If Not rstFeriados.EOF Then fctFeriado = True Else fctFeriado = False
    
End Function

Private Sub CalculaPascoa(ano As Integer)

a = ano
c = a \ 100
n = a - 19 * (a \ 19)
k = (c - 17) \ 25
i = c - c \ 4 - ((c - k) \ 3) + (19 * n) + 15
i = i - (30 * (i \ 30))
i = i - ((i \ 28) * (1 - (i \ 28)) * (29 \ (i + 1)) * ((21 - n) \ 11))
j = a + a \ 4 + i + 2 - c + c \ 4
j = j - (7 * (j \ 7))
l = i - j
m = 3 + ((l + 40) \ 44)
d = l + 28 - (31 * (m \ 4))

End Sub

Sub CriaListaFeriados(ano)
On Error GoTo Errado

Set rstFeriados = New ADODB.Recordset

    With rstFeriados
        Set .ActiveConnection = Nothing
        .CursorLocation = adUseClient
        .LockType = adLockBatchOptimistic
            With .Fields
            .Append "Feriado", adVarChar, 50
            .Append "Data", adDate
            End With
        .Open
        'coloca os feriados fixos
        .AddNew
        !feriado = "Confraternização Universal"
        !DATA = "1/1/" & ano
        .AddNew
        !feriado = "Aniversário de São Paulo"
        !DATA = "25/1/" & ano
        .AddNew
        !feriado = "Tiradentes"
        !DATA = "21/4/" & ano
        .AddNew
        !feriado = "Dia do Trabalho"
        !DATA = "1/5/" & ano
        .AddNew
        !feriado = "Idependencia do Brasil"
        !DATA = "7/9/" & ano
        .AddNew
        !feriado = "N. S. da Aparecida"
        !DATA = "12/10/" & ano
        .AddNew
        !feriado = "Finados"
        !DATA = "2/11/" & ano
        .AddNew
        !feriado = "Proclamação da Republica"
        !DATA = "15/11/" & ano
        .AddNew
        !feriado = "Natal"
        !DATA = "25/12/" & ano
        .AddNew
        !feriado = "Revolução de 1932"
        !DATA = "09/07/" & ano
        .AddNew
        !feriado = "Consciência Negra"
        !DATA = "20/11/" & ano
        .AddNew
        !feriado = "Aniversário de Cubatão"
        !DATA = "9/4/" & ano
        
        'calcula os feriados moveis
        CalculaPascoa (ano)
        .AddNew
        !feriado = "Pascoa"
        !DATA = d & "/" & m & "/" & ano
        .AddNew
        !feriado = "Paixão de Cristo"
        !DATA = DateAdd("d", -2, d & "/" & m & "/" & ano)
        .AddNew
        !feriado = "Corpus Christi"
        !DATA = DateAdd("d", 60, d & "/" & m & "/" & ano)
        .AddNew
        !feriado = "Carnaval"
        !DATA = DateAdd("d", -47, d & "/" & m & "/" & ano)
        .AddNew
        !feriado = "Domingo de Ramos"
        !DATA = DateAdd("d", -7, d & "/" & m & "/" & ano)
        
        .UpdateBatch adAffectCurrent
    End With

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Function PrimeiroDiaMes(ano As Integer, mes As Integer)
' Primeiro Dia do Mês:
  PrimeiroDiaMes = DateSerial(ano, mes, 1)
End Function
Function UltimoDiaMes(ano As Integer, mes As Integer)
' Último Dia do Mes:
  DATA = DateSerial(ano, mes + 1, 0)
End Function
Function DiasNoMes(ano As Integer, mes As Integer)
' Número de Dias no Mes
  DiasNoMes = DatePart("d", DateSerial(ano, mes + 1, 0))
End Function
