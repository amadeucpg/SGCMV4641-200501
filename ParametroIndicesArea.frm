VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmParametroIndicesArea 
   Caption         =   "Escolher parametros para os indices"
   ClientHeight    =   2850
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7125
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2850
   ScaleWidth      =   7125
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cboTurma 
      Height          =   315
      ItemData        =   "ParametroIndicesArea.frx":0000
      Left            =   4320
      List            =   "ParametroIndicesArea.frx":000D
      Style           =   2  'Dropdown List
      TabIndex        =   8
      Top             =   1080
      Width           =   2655
   End
   Begin MSComctlLib.ProgressBar ProgressBar1 
      Height          =   255
      Left            =   120
      TabIndex        =   7
      Top             =   2040
      Visible         =   0   'False
      Width           =   6975
      _ExtentX        =   12303
      _ExtentY        =   450
      _Version        =   393216
      Appearance      =   1
      Max             =   4
   End
   Begin VB.CommandButton btnVoltar 
      Caption         =   "Voltar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3675
      TabIndex        =   6
      Top             =   2400
      Width           =   975
   End
   Begin VB.ComboBox cboTipoManutencao 
      Height          =   315
      ItemData        =   "ParametroIndicesArea.frx":0020
      Left            =   4320
      List            =   "ParametroIndicesArea.frx":002D
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   540
      Width           =   2655
   End
   Begin VB.ComboBox cboPeriodo 
      Height          =   315
      Left            =   4320
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   60
      Width           =   2655
   End
   Begin VB.CommandButton btnOk 
      Caption         =   "OK"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2475
      TabIndex        =   0
      Top             =   2400
      Width           =   975
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Passo 3 - Escolha a turma desejada. ------------>"
      Height          =   195
      Index           =   1
      Left            =   120
      TabIndex        =   9
      Top             =   1140
      Width           =   3255
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Passo 4 - Click em ""OK"" para visualizar os indices ou em ""Voltar"" para retornar ao menu principal."
      Height          =   195
      Left            =   120
      TabIndex        =   5
      Top             =   1680
      Width           =   6885
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Passo 2 - Escolha tipo de manutenção desejado. ------------>"
      Height          =   195
      Index           =   0
      Left            =   120
      TabIndex        =   3
      Top             =   600
      Width           =   4140
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Passo 1 - Escolha o periodo desejado. ------------>"
      Height          =   195
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   3390
   End
End
Attribute VB_Name = "frmParametroIndicesArea"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim strSelectRel As String
Dim fApp As Excel.Application
Dim fBook As Excel.Workbook
Dim fSheet As Excel.Worksheet
Dim rstTotal As New ADODB.Recordset

Private Sub btnVoltar_Click()
On Error GoTo Errado

    Unload Me


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub btnOk_Click()
'On Error GoTo Errado
Dim rstVerifica As ADODB.Recordset
Dim booJaFechado As Boolean

    ProgressBar1.Visible = True
    ProgressBar1.Value = 0
    btnOk.Enabled = False
    btnVoltar.Enabled = False
    Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
    
    If cboPeriodo = "Mês corrente" Then
        intMes = DatePart("m", Date)
        intAno = DatePart("yyyy", Date)
    Else
        intMes = DatePart("m", CDate(cboPeriodo))
        intAno = DatePart("yyyy", CDate(cboPeriodo))
    End If
    
    strTipoManutencao = cboTipoManutencao
    
    strInicioPeriodo = DateSerial(intAno, intMes, 1)
    strFimPeriodo = DateSerial(intAno, intMes + 1, 0)
    strInicioPeriodo = Month(strInicioPeriodo) & "/" & Day(strInicioPeriodo) & "/" & Year(strInicioPeriodo)
    strFimPeriodo = Month(strFimPeriodo) & "/" & Day(strFimPeriodo) & "/" & Year(strFimPeriodo)
    
    CaminhoDestino = "C:\Documents and Settings\" & sUserID & "\Meus documentos\CEM"
    
    If Not ArquivoExiste(CaminhoDestino) Then
        MkDir CaminhoDestino
    End If
    
    CaminhoDestino = CaminhoDestino & "\PlanilhaIndiceTurma_" & Val(Timer) & ".xls"
    
    Select Case cboTipoManutencao
        Case Is = ""
            MsgBox "Voce não escolheu o tipo de manutenção."
            cboTipoManutencao.SetFocus
            SendKeys "{f4}"
            Exit Sub
        Case Is = "CORRETIVAS"
            strCondicaoManutencao = "([MANUTENÇÃO]<> 'PREVENTIVA' AND [MANUTENÇÃO]<> 'PLANEJADAS') "
            Call FileCopy(App.Path & "\ModelosCem\IndicesCorretivasTurma.xls", CaminhoDestino)
            CalculaAreaDetalhe (cboTurma)
        Case Is = "PREVENTIVAS"
            strCondicaoManutencao = "([MANUTENÇÃO]= 'PREVENTIVA') "
            Call FileCopy(App.Path & "\ModelosCem\IndicesCorretivasTurma.xls", CaminhoDestino)
            CalculaAreaDetalhe (cboTurma)
'        Case Is = "PLANEJADAS"
'            strCondicaoManutencao = "([MANUTENÇÃO]= 'PLANEJADAS') "
'            Call FileCopy(App.Path & "\ModelosCem\IndicesPlanejadas.xls", CaminhoDestino)
    End Select
 
    ProgressBar1.Value = 1
    
Exit_SemErro:

    ProgressBar1.Visible = False
    btnOk.Enabled = True
    btnVoltar.Enabled = True
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass

    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub Form_Load()
On Error GoTo Errado
Dim rst As ADODB.Recordset

    'carrega combo periodo
    cboPeriodo.AddItem "Mês corrente"
    
    For i = 1 To 1
        cboPeriodo.AddItem UCase(MonthName(DatePart("m", DateAdd("m", -i, Date)))) & "/" & _
                            DatePart("yyyy", DateAdd("m", -i, Date))
    Next
    
    cboPeriodo = "Mês corrente"

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
End Sub
Private Sub Form_Unload(Cancel As Integer)
On Error GoTo Errado


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Public Sub CalculaDetalheTurma(Turma As String)
Dim strFiltroTurma As String

    'Carregar o Excel:
    Set fApp = CreateObject("Excel.Application")
    'abrir um WorkBook:
    Set fBook = fApp.Workbooks.Open(CaminhoDestino)
    'Define Planilha
    Set fSheet = fApp.ActiveWorkbook.Sheets("Dados")
    
    fSheet.Cells(2, 1) = cboTipoManutencao
    
    fSheet.Cells(3, 2) = UCase(MonthName(intMes)) & "/" & intAno

    strFiltroComum = "where (destaque <> 1 and peds <> 'TST' and peds <> 'TSH' and peds <> 'TS') and " & strCondicaoManutencao

    X = 8
    Y = 3
    fSheet.Cells(X, 1) = Turma
    strTabela = "FROM ODS INNER JOIN PlanejamentoOds ON ODS.ODS = PlanejamentoOds.numODS "
    strFiltroTurma = " and (PlanejamentoOds.Turma='" & Turma & "')"
    
    'calcula abertas no mes com previsão para o próprio mes
        rstTotal.Open "select distinct ods " & strTabela & strFiltroComum & _
        " and (Prev_termino >='" & strInicioPeriodo & "' and Prev_termino <='" & strFimPeriodo & _
        "' and data >='" & strInicioPeriodo & "' and data <='" & strFimPeriodo & _
        "')" & strFiltroTurma, cnn, adOpenStatic, adLockReadOnly
        fSheet.Cells(X, Y) = rstTotal.RecordCount
        If Not rstTotal.EOF Then rstTotal.MoveFirst
        For i = 1 To rstTotal.RecordCount
            fSheet.Cells(X + i, Y) = rstTotal(0)
            rstTotal.MoveNext
        Next
        rstTotal.Close
        Y = Y + 1
    'calcula previsão total
        'normais
            rstTotal.Open "select distinct ods " & strTabela & strFiltroComum & _
            " and (Prev_termino >='" & strInicioPeriodo & "' and Prev_termino <='" & strFimPeriodo & _
            "')" & strFiltroTurma, cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = rstTotal.RecordCount
        If Not rstTotal.EOF Then rstTotal.MoveFirst
        xx = X
        For i = 1 To rstTotal.RecordCount
            xx = xx + 1
            fSheet.Cells(xx, Y) = rstTotal(0)
            rstTotal.MoveNext
        Next
            rstTotal.Close
        'alteradas
            rstTotal.Open "select distinct ods.ods " & _
            "FROM (ODS INNER JOIN PlanejamentoOds ON ODS.ODS = PlanejamentoOds.numODS) INNER JOIN ODS_Alt ON ODS.ODS = ODS_Alt.ODS " & _
            strFiltroComum & " and campo= 'Previsão de término' and de >='" & strInicioPeriodo & _
            "' and de <='" & strFimPeriodo & "' and para >='" & strFimPeriodo & _
            "' and (ods_alt.data >'" & Format(DateAdd("d", 3, Format(strInicioPeriodo, "mm/dd/yyyy")), "mm/dd/yyyy") & _
            "')" & strFiltroTurma, cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = fSheet.Cells(X, Y) + rstTotal.RecordCount
            If Not rstTotal.EOF Then rstTotal.MoveFirst
            xx = xx + 1
            fSheet.Cells(xx, Y) = "Alteradas"
            For i = 1 To rstTotal.RecordCount
                fSheet.Cells(xx + i, Y) = rstTotal(0)
                rstTotal.MoveNext
            Next
            rstTotal.Close
            Y = Y + 1
    'calcula indisponiveis
        'normais
            rstTotal.Open "select distinct ods " & strTabela & strFiltroComum & " and indisponivelturma = 1" & _
                " and (Prev_termino >='" & strInicioPeriodo & "' and Prev_termino <='" & strFimPeriodo & _
                "')" & strFiltroTurma, cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = rstTotal.RecordCount
        If Not rstTotal.EOF Then rstTotal.MoveFirst
            xx = X
        For i = 1 To rstTotal.RecordCount
            xx = xx + 1
            fSheet.Cells(xx, Y) = rstTotal(0)
            rstTotal.MoveNext
        Next
            rstTotal.Close
        'alterados
            rstTotal.Open "select distinct ods.ods " & _
            "FROM (ODS INNER JOIN PlanejamentoOds ON ODS.ODS = PlanejamentoOds.numODS) INNER JOIN ODS_Alt ON ODS.ODS = ODS_Alt.ODS " & _
            strFiltroComum & " and campo= 'Previsão de término' and de >='" & strInicioPeriodo & _
            "' and de <='" & strFimPeriodo & "' and para >='" & strFimPeriodo & _
            "' and (ods_alt.data >'" & Format(DateAdd("d", 3, Format(strInicioPeriodo, "mm/dd/yyyy")), "mm/dd/yyyy") & _
            "') and indisponivelturma = 1" & strFiltroTurma, cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = fSheet.Cells(X, Y) + rstTotal.RecordCount
        If Not rstTotal.EOF Then rstTotal.MoveFirst
        xx = xx + 1
        fSheet.Cells(xx, Y) = "Alteradas"
        For i = 1 To rstTotal.RecordCount
            fSheet.Cells(xx + i, Y) = rstTotal(0)
            rstTotal.MoveNext
        Next
            rstTotal.Close
            Y = Y + 2
    'calcula executados
        rstTotal.Open "select distinct ods " & strTabela & strFiltroComum & " and (Data_Conclusao is not null) " & _
            " and (Prev_termino >='" & strInicioPeriodo & "' and Prev_termino <='" & strFimPeriodo & _
            "')" & strFiltroTurma, cnn, adOpenStatic, adLockReadOnly
        fSheet.Cells(X, Y) = rstTotal.RecordCount
        If Not rstTotal.EOF Then rstTotal.MoveFirst
        For i = 1 To rstTotal.RecordCount
            fSheet.Cells(X + i, Y) = rstTotal(0)
            rstTotal.MoveNext
        Next
        rstTotal.Close
        
        'frmParametroIndicesNew.ProgressBar1.Value = frmParametroIndicesNew.ProgressBar1.Value + 1
        
        fApp.Visible = True
        fSheet.Visible = True
        fBook.Save
    
       'Limpe as variáveis de Objeto:
       Set fSheet = Nothing
       Set fBook = Nothing
       Set fApp = Nothing

End Sub
Public Sub CalculaAreaDetalhe(area As String)
Dim strFiltroArea As String
Dim strFiltroTurma As String

    'Carregar o Excel:
    Set fApp = CreateObject("Excel.Application")
    'abrir um WorkBook:
    Set fBook = fApp.Workbooks.Open(CaminhoDestino)
    'Define Planilha
    Set fSheet = fApp.ActiveWorkbook.Sheets("Dados")
    
    fSheet.Cells(2, 1) = cboTipoManutencao
    
    fSheet.Cells(3, 2) = UCase(MonthName(intMes)) & "/" & intAno
    
    strFiltroComum = "where (destaque <> 1 and peds <> 'TST' and peds <> 'TSH' and peds <> 'TS') and " & strCondicaoManutencao
    
    X = 8
    Y = 3
    fSheet.Cells(X, 1) = area
    strFiltroArea = " and (TURMASENVOLVIDAS LIKE '%" & area & "%' OR TURMASENVOLVIDAS LIKE '" & _
    area & "%' OR TURMASENVOLVIDAS LIKE '%" & area & "')"
    strFiltroTurma = " and (PlanejamentoOds.Turma like '" & area & "%')"
    
    'calcula abertas no mes com previsão para o próprio mes
        rstTotal.Open "select ods from ods " & strFiltroComum & _
        " and (pfech >='" & strInicioPeriodo & "' and pfech <='" & strFimPeriodo & _
        "' and pedd >='" & strInicioPeriodo & "' and pedd <='" & strFimPeriodo & _
        "')" & strFiltroArea, cnn, adOpenStatic, adLockReadOnly
        fSheet.Cells(X, Y) = rstTotal.RecordCount
        If Not rstTotal.EOF Then rstTotal.MoveFirst
        For i = 1 To rstTotal.RecordCount
            fSheet.Cells(X + i, Y) = rstTotal(0)
            rstTotal.MoveNext
        Next
        rstTotal.Close
        Y = Y + 1
    'calcula previsão total
        'normais
            rstTotal.Open "select ods from ods " & strFiltroComum & _
            " and (pfech >='" & strInicioPeriodo & "' and pfech <='" & strFimPeriodo & _
            "')" & strFiltroArea, cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = rstTotal.RecordCount
            If Not rstTotal.EOF Then rstTotal.MoveFirst
            xx = X
            For i = 1 To rstTotal.RecordCount
                xx = xx + 1
                fSheet.Cells(xx, Y) = rstTotal(0)
                rstTotal.MoveNext
            Next
            rstTotal.Close
        'alteradas
            rstTotal.Open "select distinct ods.ods FROM ODS INNER JOIN ODS_Alt ON ODS.ODS = ODS_Alt.ODS " & _
            strFiltroComum & " and campo= 'Previsão de término' and de >='" & strInicioPeriodo & _
            "' and de <='" & strFimPeriodo & "' and para >='" & strFimPeriodo & _
            "' and (data >'" & Format(DateAdd("d", 3, Format(strInicioPeriodo, "mm/dd/yyyy")), "mm/dd/yyyy") & _
            "')" & strFiltroArea, cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = fSheet.Cells(X, Y) + rstTotal.RecordCount
            If Not rstTotal.EOF Then rstTotal.MoveFirst
            xx = xx + 1
            fSheet.Cells(xx, Y) = "Alteradas"
            For i = 1 To rstTotal.RecordCount
                fSheet.Cells(xx + i, Y) = rstTotal(0)
                rstTotal.MoveNext
            Next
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
            rstTotal.Open "select ods FROM ODS INNER JOIN PlanejamentoOds ON ODS.ODS = PlanejamentoOds.numODS " & strFiltroComum & " and IndisponivelTurma = 1" & _
                " and (Prev_Termino >='" & strInicioPeriodo & "' and Prev_Termino <='" & strFimPeriodo & _
                "')" & strFiltroTurma, cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = rstTotal.RecordCount
            If Not rstTotal.EOF Then rstTotal.MoveFirst
            xx = X
            For i = 1 To rstTotal.RecordCount
                xx = xx + 1
                fSheet.Cells(xx, Y) = rstTotal(0)
                rstTotal.MoveNext
            Next
            rstTotal.Close
        'alterados
            rstTotal.Open "select distinct ods.ods " & _
            "FROM (ODS INNER JOIN PlanejamentoOds ON ODS.ODS = PlanejamentoOds.numODS) INNER JOIN ODS_Alt ON ODS.ODS = ODS_Alt.ODS " & _
            strFiltroComum & " and campo= 'Previsão de término' and de >='" & strInicioPeriodo & _
            "' and de <='" & strFimPeriodo & "' and para >='" & strFimPeriodo & _
            "' and (ods_alt.data >'" & Format(DateAdd("d", 3, Format(strInicioPeriodo, "mm/dd/yyyy")), "mm/dd/yyyy") & _
            "') and IndisponivelTurma = 1" & strFiltroTurma, cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = fSheet.Cells(X, Y) + rstTotal.RecordCount
            If Not rstTotal.EOF Then rstTotal.MoveFirst
            xx = xx + 1
            fSheet.Cells(xx, Y) = "Alteradas"
            For i = 1 To rstTotal.RecordCount
                fSheet.Cells(xx + i, Y) = rstTotal(0)
                rstTotal.MoveNext
            Next
            rstTotal.Close
            Y = Y + 2

    'calcula executados
        rstTotal.Open "select ods from ods " & strFiltroComum & " and (FECHA is not null) " & _
            " and (pfech >='" & strInicioPeriodo & "' and pfech <='" & strFimPeriodo & _
            "')" & strFiltroArea, cnn, adOpenStatic, adLockReadOnly
        fSheet.Cells(X, Y) = rstTotal.RecordCount
            If Not rstTotal.EOF Then rstTotal.MoveFirst
            For i = 1 To rstTotal.RecordCount
                fSheet.Cells(X + i, Y) = rstTotal(0)
                rstTotal.MoveNext
            Next
        rstTotal.Close
        
        fApp.Visible = True
        fSheet.Visible = True
        fBook.Save
    
       'Limpe as variáveis de Objeto:
       Set fSheet = Nothing
       Set fBook = Nothing
       Set fApp = Nothing

End Sub


