Attribute VB_Name = "modCalculos"
Public fApp As Excel.Application
Public fBook As Excel.Workbook
Public fSheet As Excel.Worksheet
Public fSheet1 As Excel.Worksheet
Public rstIndices As ADODB.Recordset
Public rstIndicesTemp As ADODB.Recordset
Public conexao As ADODB.Connection
Public strConexao As String
Public rstTotal As New ADODB.Recordset
Public rstArea As New ADODB.Recordset
Public rstTurma As New ADODB.Recordset
Public intMes As Integer
Public intAno As Integer
Public strInicioPeriodo As String
Public strFimPeriodo As String
Public strCondicaoManutencao As String
Public GravarMes As Boolean
Public strTipoManutencao As String
Public strTabela As String
Public strFiltroComum As String
Public strFiltro As String
Public CaminhoDestino As String
Public intAbertasMes As Integer
Public intPrevTotal As Integer
Public intIndisponivel As Integer
Public intExecutadas As Integer
Public X As Integer
Public Y As Integer

'Tratamento de erros
'On Error GoTo Errado
'
'
'Exit_SemErro:
'    Exit Sub
'Errado:
'    MsgBox Err.Description
'    Resume Exit_SemErro

Public Sub CalculaTotal()
On Error GoTo Errado

    'Carregar o Excel:
    Set fApp = CreateObject("Excel.Application")
    'abrir um WorkBook:
    Set fBook = fApp.Workbooks.Open(CaminhoDestino)
    'Define Planilha
    Set fSheet = fApp.ActiveWorkbook.Sheets("Dados")
    
    fSheet.Cells(3, 2) = UCase(MonthName(intMes)) & "/" & intAno
    
    strFiltroComum = "where (destaque <> 1 and peds <> 'TST' and peds <> 'TSH' and peds <> 'TS') and " & strCondicaoManutencao
    
    X = 8
    Y = 3
    
    fSheet.Cells(X, 1) = "Total TST"
    
    'calcula abertas no mes com previsão para o próprio mes(corretivas)
        rstTotal.Open "select count(ods) from ods " & strFiltroComum & _
        " and (pfech >='" & strInicioPeriodo & "' and pfech <='" & strFimPeriodo & _
        "' and pedd >='" & strInicioPeriodo & "' and pedd <='" & strFimPeriodo & _
        "')", cnn, adOpenStatic, adLockReadOnly
        fSheet.Cells(X, Y) = rstTotal(0)
        rstTotal.Close
        Y = Y + 1
    'calcula previsão total
        'normais
            rstTotal.Open "select count(ods) from ods " & strFiltroComum & _
            " and (pfech >='" & strInicioPeriodo & "' and pfech <='" & strFimPeriodo & _
            "')", cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = rstTotal(0)
            rstTotal.Close
        'alteradas
            rstTotal.Open "select distinct ods.ods FROM ODS INNER JOIN ODS_Alt ON ODS.ODS = ODS_Alt.ODS " & _
            strFiltroComum & " and campo= 'Previsão de término' and de >='" & strInicioPeriodo & _
            "' and de <='" & strFimPeriodo & "' and para >'" & strFimPeriodo & _
            "' and (data >'" & Format(DateAdd("d", 3, Format(strInicioPeriodo, "mm/dd/yyyy")), "mm/dd/yyyy") & _
            "')", cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = fSheet.Cells(X, Y) + rstTotal.RecordCount
            rstTotal.Close
            Y = Y + 1
    'calcula indisponiveis
        'normais
            rstTotal.Open "select count(ods) from ods " & strFiltroComum & " and indisponivel = 1" & _
                " and (pfech >='" & strInicioPeriodo & "' and pfech <='" & strFimPeriodo & _
                "')", cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = rstTotal(0)
            rstTotal.Close
        'alterados
            rstTotal.Open "select distinct ods.ods FROM ODS INNER JOIN ODS_Alt ON ODS.ODS = ODS_Alt.ODS " & _
            strFiltroComum & " and campo= 'Previsão de término' and de >='" & strInicioPeriodo & _
            "' and de <='" & strFimPeriodo & "' and para >'" & strFimPeriodo & _
            "' and (data >'" & Format(DateAdd("d", 3, Format(strInicioPeriodo, "mm/dd/yyyy")), "mm/dd/yyyy") & _
            "') and indisponivel = 1", cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = fSheet.Cells(X, Y) + rstTotal.RecordCount
            rstTotal.Close
            Y = Y + 2
        
    'calcula executados
        rstTotal.Open "select count(ods) from ods " & strFiltroComum & " and (FECHA is not null) " & _
            " and (pfech >='" & strInicioPeriodo & "' and pfech <='" & strFimPeriodo & _
            "')", cnn, adOpenStatic, adLockReadOnly
        fSheet.Cells(X, Y) = rstTotal(0)
        rstTotal.Close
        Y = Y + 4
        
    'calcula abertas no ano
        rstTotal.Open "select count(ods) from ods " & strFiltroComum & " and PEDD > '12/31/2010'", cnn, adOpenStatic, adLockReadOnly
        fSheet.Cells(X, Y) = fSheet.Cells(X, Y) + rstTotal(0)
        rstTotal.Close
        fSheet.Cells(6, Y) = Date
        Y = Y + 2
    'calcula indisponiveis no ano
        rstTotal.Open "select count(ods) from ods " & strFiltroComum & " and indisponivel = 1", cnn, adOpenStatic, adLockReadOnly
        fSheet.Cells(X, Y) = rstTotal(0)
        rstTotal.Close
        Y = Y + 2
       
    'calcula executadas no ano
        rstTotal.Open "select count(ods) from ods " & strFiltroComum & " and FECHA > '12/31/2010'", cnn, adOpenStatic, adLockReadOnly
        fSheet.Cells(X, Y) = fSheet.Cells(X, Y) + rstTotal(0)
        rstTotal.Close
    
    CalculaArea
    
    frmParametroIndicesNew.ProgressBar1.Value = frmParametroIndicesNew.ProgressBar1.Value + 1
        
    fApp.Visible = True
    fSheet.Visible = True
    fBook.Save


Exit_SemErro:
    If rstTotal.State = adStateOpen Then rstTotal.Close
    'Limpe as variáveis de Objeto:
    Set fSheet = Nothing
    Set fBook = Nothing
    Set fApp = Nothing
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Public Sub CalculaArea()
Dim strFiltroArea As String
Dim strFiltroTurma As String

    rstArea.Open "select distinct siglaArea from turmas order by siglaarea", cnn, adOpenStatic, adLockReadOnly
    Do While Not rstArea.EOF
    X = X + 1
    Y = 3
    fSheet.Cells(X, 1) = rstArea(0)
    strFiltroArea = " and (TURMASENVOLVIDAS LIKE '%" & rstArea(0) & "%' OR TURMASENVOLVIDAS LIKE '" & _
    rstArea(0) & "%' OR TURMASENVOLVIDAS LIKE '%" & rstArea(0) & "')"
    strFiltroTurma = " and (PlanejamentoOds.Turma like '" & rstArea(0) & "%')"
    
    'calcula abertas no mes com previsão para o próprio mes
        rstTotal.Open "select count(ods) from ods " & strFiltroComum & _
        " and (pfech >='" & strInicioPeriodo & "' and pfech <='" & strFimPeriodo & _
        "' and pedd >='" & strInicioPeriodo & "' and pedd <='" & strFimPeriodo & _
        "')" & strFiltroArea, cnn, adOpenStatic, adLockReadOnly
        fSheet.Cells(X, Y) = rstTotal(0)
        rstTotal.Close
        Y = Y + 1
    'calcula previsão total
        'normais
            rstTotal.Open "select count(ods) from ods " & strFiltroComum & _
            " and (pfech >='" & strInicioPeriodo & "' and pfech <='" & strFimPeriodo & _
            "')" & strFiltroArea, cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = rstTotal(0)
            rstTotal.Close
        'alteradas
            rstTotal.Open "select distinct ods.ods FROM ODS INNER JOIN ODS_Alt ON ODS.ODS = ODS_Alt.ODS " & _
            strFiltroComum & " and campo= 'Previsão de término' and de >='" & strInicioPeriodo & _
            "' and de <='" & strFimPeriodo & "' and para >'" & strFimPeriodo & _
            "' and (data >'" & Format(DateAdd("d", 3, Format(strInicioPeriodo, "mm/dd/yyyy")), "mm/dd/yyyy") & _
            "')" & strFiltroArea, cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = fSheet.Cells(X, Y) + rstTotal.RecordCount
            rstTotal.Close
            Y = Y + 1
'    'calcula indisponiveis
'        'normais
'            rstTotal.Open "select count(ods) from ods " & strFiltroComum & " and indisponivel = 1" & _
'                " and (pfech >='" & strInicioPeriodo & "' and pfech <='" & strFimPeriodo & _
'                "')" & strFiltroArea, cnn, adOpenStatic, adLockReadOnly
'            fSheet.Cells(X, Y) = rstTotal(0)
'            rstTotal.Close
'        'alterados
'            rstTotal.Open "select distinct ods.ods FROM ODS INNER JOIN ODS_Alt ON ODS.ODS = ODS_Alt.ODS " & _
'            strFiltroComum & " and campo= 'Previsão de término' and de >='" & strInicioPeriodo & _
'            "' and de <='" & strFimPeriodo & "' and para >='" & strFimPeriodo & _
'            "' and (data >'" & Format(DateAdd("d", 3, Format(strInicioPeriodo, "mm/dd/yyyy")), "mm/dd/yyyy") & _
'            "') and indisponivel = 1" & strFiltroArea, cnn, adOpenStatic, adLockReadOnly
'            fSheet.Cells(X, Y) = fSheet.Cells(X, Y) + rstTotal.RecordCount
'            rstTotal.Close
'            Y = Y + 2
    'calcula indisponiveis
        'normais
            rstTotal.Open "select count(ods) FROM ODS INNER JOIN PlanejamentoOds ON ODS.ODS = PlanejamentoOds.numODS " & strFiltroComum & " and IndisponivelTurma = 1" & _
                " and (Prev_Termino >='" & strInicioPeriodo & "' and Prev_Termino <='" & strFimPeriodo & _
                "')" & strFiltroTurma, cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = rstTotal(0)
            rstTotal.Close
        'alterados
            rstTotal.Open "select distinct ods.ods " & _
            "FROM (ODS INNER JOIN PlanejamentoOds ON ODS.ODS = PlanejamentoOds.numODS) INNER JOIN ODS_Alt ON ODS.ODS = ODS_Alt.ODS " & _
            strFiltroComum & " and campo= 'Previsão de término' and de >='" & strInicioPeriodo & _
            "' and de <='" & strFimPeriodo & "' and para >'" & strFimPeriodo & _
            "' and (ods_alt.data >'" & Format(DateAdd("d", 3, Format(strInicioPeriodo, "mm/dd/yyyy")), "mm/dd/yyyy") & _
            "') and IndisponivelTurma = 1" & strFiltroTurma, cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = fSheet.Cells(X, Y) + rstTotal.RecordCount
            rstTotal.Close
            Y = Y + 2

    'calcula executados
        rstTotal.Open "select count(ods) from ods " & strFiltroComum & " and (FECHA is not null) " & _
            " and (pfech >='" & strInicioPeriodo & "' and pfech <='" & strFimPeriodo & _
            "')" & strFiltroArea, cnn, adOpenStatic, adLockReadOnly
        fSheet.Cells(X, Y) = rstTotal(0)
        rstTotal.Close
        Y = Y + 4
        
    'calcula abertas no ano
        rstTotal.Open "select count(ods) from ods " & strFiltroComum & " and PEDD > '12/31/2010'" & strFiltroArea, cnn, adOpenStatic, adLockReadOnly
        fSheet.Cells(X, Y) = fSheet.Cells(X, Y) + rstTotal(0)
        rstTotal.Close
        fSheet.Cells(6, Y) = Date
        Y = Y + 2
        
    'calcula indisponiveis no ano
        rstTotal.Open "select count(ods) from ods " & strFiltroComum & " and indisponivel = 1 " & _
        strFiltroArea, cnn, adOpenStatic, adLockReadOnly
        fSheet.Cells(X, Y) = rstTotal(0)
        rstTotal.Close
        Y = Y + 2
        
    'calcula executadas no ano
        rstTotal.Open "select count(ods) from ods " & strFiltroComum & " and FECHA > '12/31/2010'" & strFiltroArea, cnn, adOpenStatic, adLockReadOnly
        fSheet.Cells(X, Y) = fSheet.Cells(X, Y) + rstTotal(0)
        rstTotal.Close
        
        If (rstArea(0) <> "ENG") Then CalculaTurma (rstArea(0))
        
        rstArea.MoveNext
        Loop
        
        frmParametroIndicesNew.ProgressBar1.Value = frmParametroIndicesNew.ProgressBar1.Value + 1
        
        rstArea.Close
End Sub
Public Sub CalculaTurma(area As String)
Dim strFiltroTurma As String
Dim strFiltroArea As String
    'Carregar o Excel:
    Set fApp = CreateObject("Excel.Application")
    'abrir um WorkBook:
    Set fBook = fApp.Workbooks.Open(CaminhoDestino)
    'Define Planilha
    Set fSheet = fApp.ActiveWorkbook.Sheets("Indice")
    
    fSheet.Cells(3, 2) = UCase(MonthName(intMes)) & "/" & intAno
    
    strFiltroComum = "where (destaque <> 1 and peds <> 'TST' and peds <> 'TSH' and peds <> 'TS') and " & strCondicaoManutencao

    rstTurma.Open "select distinct turma from turmas where siglaarea='" & area & "' order by turma", cnn, adOpenStatic, adLockReadOnly
    Do While Not rstTurma.EOF
    X = X + 1
    Y = 3
    fSheet.Cells(X, 1) = rstTurma(0)
    strFiltroArea = " and (TURMASENVOLVIDAS LIKE '%" & rstTurma(0) & "%' OR TURMASENVOLVIDAS LIKE '" & _
    rstTurma(0) & "%' OR TURMASENVOLVIDAS LIKE '%" & rstTurma(0) & "')"
    strFiltroTurma = " and (PlanejamentoOds.Turma='" & rstTurma(0) & "')"
    
    'calcula abertas no mes com previsão para o próprio mes
        rstTotal.Open "select count(ods) from ods " & strFiltroComum & _
        " and (pfech >='" & strInicioPeriodo & "' and pfech <='" & strFimPeriodo & _
        "' and pedd >='" & strInicioPeriodo & "' and pedd <='" & strFimPeriodo & _
        "')" & strFiltroArea, cnn, adOpenStatic, adLockReadOnly
        fSheet.Cells(X, Y) = rstTotal(0)
        rstTotal.Close
        Y = Y + 1
    'calcula previsão total
        'normais
            rstTotal.Open "select count(ods) from ods " & strFiltroComum & _
            " and (pfech >='" & strInicioPeriodo & "' and pfech <='" & strFimPeriodo & _
            "')" & strFiltroArea, cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = rstTotal(0)
            rstTotal.Close
        'alteradas
            rstTotal.Open "select distinct ods.ods FROM ODS INNER JOIN ODS_Alt ON ODS.ODS = ODS_Alt.ODS " & _
            strFiltroComum & " and campo= 'Previsão de término' and de >='" & strInicioPeriodo & _
            "' and de <='" & strFimPeriodo & "' and para >'" & strFimPeriodo & _
            "' and (data >'" & Format(DateAdd("d", 3, Format(strInicioPeriodo, "mm/dd/yyyy")), "mm/dd/yyyy") & _
            "')" & strFiltroArea, cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = fSheet.Cells(X, Y) + rstTotal.RecordCount
            rstTotal.Close
            Y = Y + 1
'    'calcula indisponiveis
'        'normais
'            rstTotal.Open "select count(ods) from ods " & strFiltroComum & " and indisponivel = 1" & _
'                " and (pfech >='" & strInicioPeriodo & "' and pfech <='" & strFimPeriodo & _
'                "')" & strFiltroArea, cnn, adOpenStatic, adLockReadOnly
'            fSheet.Cells(X, Y) = rstTotal(0)
'            rstTotal.Close
'        'alterados
'            rstTotal.Open "select distinct ods.ods FROM ODS INNER JOIN ODS_Alt ON ODS.ODS = ODS_Alt.ODS " & _
'            strFiltroComum & " and campo= 'Previsão de término' and de >='" & strInicioPeriodo & _
'            "' and de <='" & strFimPeriodo & "' and para >='" & strFimPeriodo & _
'            "' and (data >'" & Format(DateAdd("d", 3, Format(strInicioPeriodo, "mm/dd/yyyy")), "mm/dd/yyyy") & _
'            "') and indisponivel = 1" & strFiltroArea, cnn, adOpenStatic, adLockReadOnly
'            fSheet.Cells(X, Y) = fSheet.Cells(X, Y) + rstTotal.RecordCount
'            rstTotal.Close
'            Y = Y + 2
    'calcula indisponiveis
        'normais
            rstTotal.Open "select count(ods) FROM ODS INNER JOIN PlanejamentoOds ON ODS.ODS = PlanejamentoOds.numODS " & strFiltroComum & " and IndisponivelTurma = 1" & _
                " and (Prev_Termino >='" & strInicioPeriodo & "' and Prev_Termino <='" & strFimPeriodo & _
                "')" & strFiltroTurma, cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = rstTotal(0)
            rstTotal.Close
        'alterados
            rstTotal.Open "select distinct ods.ods " & _
            "FROM (ODS INNER JOIN PlanejamentoOds ON ODS.ODS = PlanejamentoOds.numODS) INNER JOIN ODS_Alt ON ODS.ODS = ODS_Alt.ODS " & _
            strFiltroComum & " and campo= 'Previsão de término' and de >='" & strInicioPeriodo & _
            "' and de <='" & strFimPeriodo & "' and para >'" & strFimPeriodo & _
            "' and (ods_alt.data >'" & Format(DateAdd("d", 3, Format(strInicioPeriodo, "mm/dd/yyyy")), "mm/dd/yyyy") & _
            "') and IndisponivelTurma = 1" & strFiltroTurma, cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = fSheet.Cells(X, Y) + rstTotal.RecordCount
            rstTotal.Close
            Y = Y + 2
    'calcula executados
        rstTotal.Open "select count(ods) from ods " & strFiltroComum & " and (FECHA is not null) " & _
            " and (pfech >='" & strInicioPeriodo & "' and pfech <='" & strFimPeriodo & _
            "')" & strFiltroArea, cnn, adOpenStatic, adLockReadOnly
        fSheet.Cells(X, Y) = rstTotal(0)
        rstTotal.Close
        Y = Y + 4
        
    'calcula abertas no ano
        rstTotal.Open "select count(ods) from ods " & strFiltroComum & " and PEDD > '12/31/2010'" & strFiltroArea, cnn, adOpenStatic, adLockReadOnly
        fSheet.Cells(X, Y) = fSheet.Cells(X, Y) + rstTotal(0)
        rstTotal.Close
        fSheet.Cells(6, Y) = Date
        Y = Y + 2
    'calcula indisponiveis no ano
    'calcula indisponiveis no ano
        rstTotal.Open "select count(ods) from ods " & strFiltroComum & " and indisponivel = 1 " & _
        strFiltroArea, cnn, adOpenStatic, adLockReadOnly
        fSheet.Cells(X, Y) = rstTotal(0)
        rstTotal.Close
        Y = Y + 2
    'calcula executadas no ano
        rstTotal.Open "select count(ods) from ods " & strFiltroComum & " and FECHA > '12/31/2010'" & strFiltroArea, cnn, adOpenStatic, adLockReadOnly
        fSheet.Cells(X, Y) = fSheet.Cells(X, Y) + rstTotal(0)
        rstTotal.Close
        
        rstTurma.MoveNext
        Loop
        
        rstTurma.Close
        
        frmParametroIndicesNew.ProgressBar1.Value = frmParametroIndicesNew.ProgressBar1.Value + 1

End Sub
Public Sub CalculaTurmaNew(area As String)
Dim strFiltroTurma As String

    rstTurma.Open "select distinct turma from turmas where siglaarea='" & area & "' order by turma", cnn, adOpenStatic, adLockReadOnly
    Do While Not rstTurma.EOF
    X = X + 1
    Y = 3
    fSheet.Cells(X, 1) = rstTurma(0)
    strTabela = "FROM ODS INNER JOIN PlanejamentoOds ON ODS.ODS = PlanejamentoOds.numODS "
    strFiltroTurma = " and (Turma='" & rstTurma(0) & "')"
    
    'calcula abertas no mes com previsão para o próprio mes
        rstTotal.Open "select count(ods) " & strTabela & strFiltroComum & _
        " and (Prev_Termino >='" & strInicioPeriodo & "' and Prev_Termino <='" & strFimPeriodo & _
        "' and PEDD >='" & strInicioPeriodo & "' and PEDD <='" & strFimPeriodo & _
        "')" & strFiltroTurma, cnn, adOpenStatic, adLockReadOnly
        fSheet.Cells(X, Y) = rstTotal(0)
        rstTotal.Close
        Y = Y + 1
    'calcula previsão total
        'normais
            rstTotal.Open "select count(ods) " & strTabela & strFiltroComum & _
            " and (Prev_Termino >='" & strInicioPeriodo & "' and Prev_Termino <='" & strFimPeriodo & _
            "')" & strFiltroTurma, cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = rstTotal(0)
            rstTotal.Close
        'alteradas
            rstTotal.Open "select distinct ods.ods " & _
            "FROM (ODS INNER JOIN PlanejamentoOds ON ODS.ODS = PlanejamentoOds.numODS) INNER JOIN ODS_Alt ON ODS.ODS = ODS_Alt.ODS " & _
            strFiltroComum & " and campo= 'Previsão de término' and de >='" & strInicioPeriodo & _
            "' and de <='" & strFimPeriodo & "' and para >'" & strFimPeriodo & _
            "' and (ods_alt.data >'" & Format(DateAdd("d", 3, Format(strInicioPeriodo, "mm/dd/yyyy")), "mm/dd/yyyy") & _
            "')" & strFiltroTurma, cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = fSheet.Cells(X, Y) + rstTotal.RecordCount
            rstTotal.Close
            Y = Y + 1
    'calcula indisponiveis
        'normais
            rstTotal.Open "select count(ods) " & strTabela & strFiltroComum & " and IndisponivelTurma = 1" & _
                " and (Prev_Termino >='" & strInicioPeriodo & "' and Prev_Termino <='" & strFimPeriodo & _
                "')" & strFiltroTurma, cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = rstTotal(0)
            rstTotal.Close
        'alterados
            rstTotal.Open "select distinct ods.ods " & _
            "FROM (ODS INNER JOIN PlanejamentoOds ON ODS.ODS = PlanejamentoOds.numODS) INNER JOIN ODS_Alt ON ODS.ODS = ODS_Alt.ODS " & _
            strFiltroComum & " and campo= 'Previsão de término' and de >='" & strInicioPeriodo & _
            "' and de <='" & strFimPeriodo & "' and para >'" & strFimPeriodo & _
            "' and (ods_alt.data >'" & Format(DateAdd("d", 3, Format(strInicioPeriodo, "mm/dd/yyyy")), "mm/dd/yyyy") & _
            "') and IndisponivelTurma = 1" & strFiltroTurma, cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = fSheet.Cells(X, Y) + rstTotal.RecordCount
            rstTotal.Close
            Y = Y + 2
    'calcula executados
        rstTotal.Open "select count(ods) " & strTabela & strFiltroComum & " and (Data_Conclusao is not null) " & _
            " and (Prev_Termino >='" & strInicioPeriodo & "' and Prev_Termino <='" & strFimPeriodo & _
            "')" & strFiltroTurma, cnn, adOpenStatic, adLockReadOnly
        fSheet.Cells(X, Y) = rstTotal(0)
        rstTotal.Close
        Y = Y + 4
        
    'calcula abertas no ano
        rstTotal.Open "select count(ods) " & strTabela & strFiltroComum & " and data > '12/31/2010'" & strFiltroTurma, cnn, adOpenStatic, adLockReadOnly
        fSheet.Cells(X, Y) = fSheet.Cells(X, Y) + rstTotal(0)
        rstTotal.Close
        fSheet.Cells(6, Y) = Date
        Y = Y + 2
    'calcula indisponiveis no ano
    'calcula indisponiveis no ano
        rstTotal.Open "select count(ods) " & strTabela & strFiltroComum & " and indisponivelturma = 1 " & _
        strFiltroTurma, cnn, adOpenStatic, adLockReadOnly
        fSheet.Cells(X, Y) = rstTotal(0)
        rstTotal.Close
        Y = Y + 2
    'calcula executadas no ano
        rstTotal.Open "select count(ods) " & strTabela & strFiltroComum & " and Data_Conclusao > '12/31/2010'" & strFiltroTurma, cnn, adOpenStatic, adLockReadOnly
        fSheet.Cells(X, Y) = fSheet.Cells(X, Y) + rstTotal(0)
        rstTotal.Close
        
        rstTurma.MoveNext
        Loop
        
        rstTurma.Close
        
        frmParametroIndicesNew.ProgressBar1.Value = frmParametroIndicesNew.ProgressBar1.Value + 1

End Sub

Public Sub CalculaTotalPreventivas()

    'Carregar o Excel:
    Set fApp = CreateObject("Excel.Application")
    'abrir um WorkBook:
    Set fBook = fApp.Workbooks.Open(CaminhoDestino)
    'Define Planilha
    Set fSheet = fApp.ActiveWorkbook.Sheets("Dados")
    
    fSheet.Range("C3") = UCase(MonthName(intMes)) & "/" & intAno

    strFiltroComum = "where (destaque <> 1 and peds <> 'TST' and peds <> 'TSH' and peds <> 'TS') and " & strCondicaoManutencao
    
    X = 6
    Y = 3
    
    fSheet.Cells(X, 1) = "Total TST"
    
    'calcula previsão total
        'normais
            rstTotal.Open "select count(ods) from ods " & strFiltroComum & _
            " and (pfech >='" & strInicioPeriodo & "' and pfech <='" & strFimPeriodo & _
            "')", cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = rstTotal(0)
            rstTotal.Close
        'alteradas
            rstTotal.Open "select distinct ods.ods FROM ODS INNER JOIN ODS_Alt ON ODS.ODS = ODS_Alt.ODS " & _
            strFiltroComum & " and campo= 'Previsão de término' and de >='" & strInicioPeriodo & _
            "' and de <='" & strFimPeriodo & "' and para >'" & strFimPeriodo & _
            "' and (data >'" & Format(DateAdd("d", 3, Format(strInicioPeriodo, "mm/dd/yyyy")), "mm/dd/yyyy") & _
            "')", cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = fSheet.Cells(X, Y) + rstTotal.RecordCount
            rstTotal.Close
            Y = Y + 1
    'calcula indisponiveis
        'normais
            rstTotal.Open "select count(ods) from ods " & strFiltroComum & " and indisponivel = 1" & _
                " and (pfech >='" & strInicioPeriodo & "' and pfech <='" & strFimPeriodo & _
                "')", cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = rstTotal(0)
            rstTotal.Close
        'alterados
            rstTotal.Open "select distinct ods.ods FROM ODS INNER JOIN ODS_Alt ON ODS.ODS = ODS_Alt.ODS " & _
            strFiltroComum & " and campo= 'Previsão de término' and de >='" & strInicioPeriodo & _
            "' and de <='" & strFimPeriodo & "' and para >'" & strFimPeriodo & _
            "' and (data >'" & Format(DateAdd("d", 3, Format(strInicioPeriodo, "mm/dd/yyyy")), "mm/dd/yyyy") & _
            "') and indisponivel = 1", cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = fSheet.Cells(X, Y) + rstTotal.RecordCount
            rstTotal.Close
            Y = Y + 2
        
    'calcula executados
        rstTotal.Open "select count(ods) from ods " & strFiltroComum & " and (FECHA is not null and FECHA <='" & strFimPeriodo & "')" & _
            " and (pfech >='" & strInicioPeriodo & "' and pfech <='" & strFimPeriodo & _
            "')", cnn, adOpenStatic, adLockReadOnly
        fSheet.Cells(X, Y) = rstTotal(0)
        rstTotal.Close
        Y = Y + 3
        
    'calcula executadas no ano
        rstTotal.Open "select count(ods) from ods " & strFiltroComum & " and FECHA >= '12/31/2010'", cnn, adOpenStatic, adLockReadOnly
        fSheet.Cells(X, Y) = fSheet.Cells(X, Y) + rstTotal(0)
        rstTotal.Close
    
    CalculaAreaPreventiva
    
        frmParametroIndicesNew.ProgressBar1.Value = frmParametroIndicesNew.ProgressBar1.Value + 1
    
    fApp.Visible = True
    fSheet.Visible = True
    fBook.Save

   'Limpe as variáveis de Objeto:
   Set fSheet = Nothing
   Set fBook = Nothing
   Set fApp = Nothing
End Sub

Public Sub CalculaAreaPreventiva()
Dim strFiltroArea As String

    rstArea.Open "select distinct siglaArea from turmas where siglaArea <> 'ENG' order by siglaarea", cnn, adOpenStatic, adLockReadOnly
    Do While Not rstArea.EOF
    X = X + 1
    Y = 3
    fSheet.Cells(X, 1) = rstArea(0)
    strFiltroArea = " and (TURMASENVOLVIDAS LIKE '%" & rstArea(0) & "%' OR TURMASENVOLVIDAS LIKE '" & _
    rstArea(0) & "%' OR TURMASENVOLVIDAS LIKE '%" & rstArea(0) & "')"
    
    'calcula previsão total
        'normais
            rstTotal.Open "select count(ods) from ods " & strFiltroComum & _
            " and (pfech >='" & strInicioPeriodo & "' and pfech <='" & strFimPeriodo & _
            "')" & strFiltroArea, cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = rstTotal(0)
            rstTotal.Close
        'alteradas
            rstTotal.Open "select distinct ods.ods FROM ODS INNER JOIN ODS_Alt ON ODS.ODS = ODS_Alt.ODS " & _
            strFiltroComum & " and campo= 'Previsão de término' and de >='" & strInicioPeriodo & _
            "' and de <='" & strFimPeriodo & "' and para >'" & strFimPeriodo & _
            "' and (data >'" & Format(DateAdd("d", 3, Format(strInicioPeriodo, "mm/dd/yyyy")), "mm/dd/yyyy") & _
            "')" & strFiltroArea, cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = fSheet.Cells(X, Y) + rstTotal.RecordCount
            rstTotal.Close
            Y = Y + 1
    'calcula indisponiveis
        'normais
            rstTotal.Open "select count(ods) from ods " & strFiltroComum & " and indisponivel = 1" & _
                " and (pfech >='" & strInicioPeriodo & "' and pfech <='" & strFimPeriodo & _
                "')" & strFiltroArea, cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = rstTotal(0)
            rstTotal.Close
        'alterados
            rstTotal.Open "select distinct ods.ods FROM ODS INNER JOIN ODS_Alt ON ODS.ODS = ODS_Alt.ODS " & _
            strFiltroComum & " and campo= 'Previsão de término' and de >='" & strInicioPeriodo & _
            "' and de <='" & strFimPeriodo & "' and para >'" & strFimPeriodo & _
            "' and (data >'" & Format(DateAdd("d", 3, Format(strInicioPeriodo, "mm/dd/yyyy")), "mm/dd/yyyy") & _
            "') and indisponivel = 1" & strFiltroArea, cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = fSheet.Cells(X, Y) + rstTotal.RecordCount
            rstTotal.Close
            Y = Y + 2

    'calcula executados
        rstTotal.Open "select count(ods) from ods " & strFiltroComum & " and (FECHA is not null and FECHA <='" & strFimPeriodo & "') " & _
            " and (pfech >='" & strInicioPeriodo & "' and pfech <='" & strFimPeriodo & _
            "')" & strFiltroArea, cnn, adOpenStatic, adLockReadOnly
        fSheet.Cells(X, Y) = rstTotal(0)
        rstTotal.Close
        Y = Y + 3
        
    'calcula executadas no ano
        rstTotal.Open "select count(ods) from ods " & strFiltroComum & " and FECHA >= '12/31/2010'" & strFiltroArea, cnn, adOpenStatic, adLockReadOnly
        fSheet.Cells(X, Y) = fSheet.Cells(X, Y) + rstTotal(0)
        rstTotal.Close
        
        If (rstArea(0) <> "ENG") Then CalculaTurmaPreventiva (rstArea(0))
        
        rstArea.MoveNext
        Loop
        
        rstArea.Close
        frmParametroIndicesNew.ProgressBar1.Value = frmParametroIndicesNew.ProgressBar1.Value + 1
End Sub
Public Sub CalculaTurmaPreventiva(area As String)
Dim strFiltroTurma As String

    rstTurma.Open "select distinct turma from turmas where siglaarea='" & area & _
    "' and turma <> 'MEC-Apoio' and turma <> 'MEC-Oficina' order by turma", cnn, adOpenStatic, adLockReadOnly
    
    Do While Not rstTurma.EOF
    X = X + 1
    Y = 3
    fSheet.Cells(X, 1) = rstTurma(0)
    strTabela = "FROM ODS INNER JOIN PlanejamentoOds ON ODS.ODS = PlanejamentoOds.numODS "
    strFiltroTurma = " and (PlanejamentoOds.Turma='" & rstTurma(0) & "')"
    
    'calcula previsão total
        'normais
            rstTotal.Open "select count(ods) " & strTabela & strFiltroComum & _
            " and (pfech >='" & strInicioPeriodo & "' and pfech <='" & strFimPeriodo & _
            "')" & strFiltroTurma, cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = rstTotal(0)
            rstTotal.Close
        'alteradas
            rstTotal.Open "select distinct ods.ods " & _
            "FROM (ODS INNER JOIN PlanejamentoOds ON ODS.ODS = PlanejamentoOds.numODS) INNER JOIN ODS_Alt ON ODS.ODS = ODS_Alt.ODS " & _
            strFiltroComum & " and campo= 'Previsão de término' and de >='" & strInicioPeriodo & _
            "' and de <='" & strFimPeriodo & "' and para >'" & strFimPeriodo & _
            "' and (ods_alt.data >'" & Format(DateAdd("d", 3, Format(strInicioPeriodo, "mm/dd/yyyy")), "mm/dd/yyyy") & _
            "')" & strFiltroTurma, cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = fSheet.Cells(X, Y) + rstTotal.RecordCount
            rstTotal.Close
            Y = Y + 1
    'calcula indisponiveis
        'normais
            rstTotal.Open "select count(ods) " & strTabela & strFiltroComum & " and indisponivel = 1" & _
                " and (pfech >='" & strInicioPeriodo & "' and pfech <='" & strFimPeriodo & _
                "')" & strFiltroTurma, cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = rstTotal(0)
            rstTotal.Close
        'alterados
            rstTotal.Open "select distinct ods.ods " & _
            "FROM (ODS INNER JOIN PlanejamentoOds ON ODS.ODS = PlanejamentoOds.numODS) INNER JOIN ODS_Alt ON ODS.ODS = ODS_Alt.ODS " & _
            strFiltroComum & " and campo= 'Previsão de término' and de >='" & strInicioPeriodo & _
            "' and de <='" & strFimPeriodo & "' and para >'" & strFimPeriodo & _
            "' and (ods_alt.data >'" & Format(DateAdd("d", 3, Format(strInicioPeriodo, "mm/dd/yyyy")), "mm/dd/yyyy") & _
            "') and indisponivel = 1" & strFiltroTurma, cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = fSheet.Cells(X, Y) + rstTotal.RecordCount
            rstTotal.Close
            Y = Y + 2
    'calcula executados
        rstTotal.Open "select count(ods) " & strTabela & strFiltroComum & " and (FECHA is not null and FECHA <='" & strFimPeriodo & "') " & _
            " and (pfech >='" & strInicioPeriodo & "' and pfech <='" & strFimPeriodo & _
            "')" & strFiltroTurma, cnn, adOpenStatic, adLockReadOnly
        fSheet.Cells(X, Y) = rstTotal(0)
        rstTotal.Close
        Y = Y + 3
        
    'calcula executadas no ano
        rstTotal.Open "select count(ods) " & strTabela & strFiltroComum & " and FECHA >= '12/31/2010'" & strFiltroTurma, cnn, adOpenStatic, adLockReadOnly
        fSheet.Cells(X, Y) = fSheet.Cells(X, Y) + rstTotal(0)
        rstTotal.Close
        
        rstTurma.MoveNext
        Loop
        
        rstTurma.Close
        
        frmParametroIndicesNew.ProgressBar1.Value = frmParametroIndicesNew.ProgressBar1.Value + 1

End Sub

