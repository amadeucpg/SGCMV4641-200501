VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmParametroIndicesNew 
   Caption         =   "Escolher parametros para os indices"
   ClientHeight    =   1905
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7125
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1905
   ScaleWidth      =   7125
   StartUpPosition =   2  'CenterScreen
   Begin MSComctlLib.ProgressBar ProgressBar1 
      Height          =   255
      Left            =   120
      TabIndex        =   7
      Top             =   1080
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
      Top             =   1440
      Width           =   975
   End
   Begin VB.ComboBox cboTipoManutencao 
      Height          =   315
      ItemData        =   "ParametroIndicesNew.frx":0000
      Left            =   4320
      List            =   "ParametroIndicesNew.frx":000D
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   540
      Visible         =   0   'False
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
      Top             =   1440
      Width           =   975
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Passo 2 - Click em ""OK"" para visualizar os indices ou em ""Voltar"" para retornar ao menu principal."
      Height          =   195
      Left            =   120
      TabIndex        =   5
      Top             =   600
      Width           =   6885
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Passo 2 - Escolha tipo de manutenção desejado. ------------>"
      Height          =   195
      Left            =   120
      TabIndex        =   3
      Top             =   600
      Visible         =   0   'False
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
Attribute VB_Name = "frmParametroIndicesNew"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim strSelectRel As String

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
On Error GoTo Errado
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
    
    strInicioPeriodo = DateSerial(intAno, intMes, 1)
    strFimPeriodo = DateSerial(intAno, intMes + 1, 0)
    strInicioPeriodo = Month(strInicioPeriodo) & "/" & Day(strInicioPeriodo) & "/" & Year(strInicioPeriodo)
    strFimPeriodo = Month(strFimPeriodo) & "/" & Day(strFimPeriodo) & "/" & Year(strFimPeriodo)
    
    CaminhoDestino = "C:\cem"
    
    If Not ArquivoExiste(CaminhoDestino) Then
        MkDir CaminhoDestino
    End If
    
    CaminhoDestino = CaminhoDestino & "\PlanilhaIndice_" & Val(Timer) & ".xlsx"
    
    Call FileCopy(App.Path & "\ModelosCem\Indice.xlsx", CaminhoDestino)
    
    Call CalculaIndiceNovo
 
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

    'carrega combo periodo
    cboPeriodo.AddItem "Mês corrente"
    
    For i = 1 To 2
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
Public Sub CalculaIndiceNovo()
On Error GoTo Errado
Dim vArea(3) As String
Dim vTurma(9) As String
Dim vClassificacao(3) As String
Dim valor1 As Integer

    vArea(0) = "ELE"
    vArea(1) = "MEC"
    vArea(2) = "ENG"
    vClassificacao(0) = "[MANUTENÇÃO] = 'PLANEJADAS' "
    vClassificacao(1) = "[MANUTENÇÃO] = 'PREVENTIVA' "
    vClassificacao(2) = "([MANUTENÇÃO] = 'CORRETIVA' OR [MANUTENÇÃO] = 'SERVIÇOS DIVERSOS' OR [MANUTENÇÃO] = 'RETRABALHO') "
    'Carregar o Excel:
    Set fApp = CreateObject("Excel.Application")
    'abrir um WorkBook:
    Set fBook = fApp.Workbooks.Open(CaminhoDestino)
    'Define Planilha
    Set fSheet = fApp.ActiveWorkbook.Sheets("Indice")
    Set fSheet1 = fApp.ActiveWorkbook.Sheets("DetalhePrevistas")
    
    fSheet.Cells(1, 1) = "Índices do mês de " & UCase(MonthName(intMes)) & "/" & intAno
    fSheet1.Cells(1, 1) = fSheet.Cells(1, 1)
    fSheet.Cells(4, 2) = UCase(MonthName(intMes)) & "/" & intAno
    ProgressBar1.Max = 60
    ProgressBar1.Value = 0
    X = 10
    u = 6
    For j = 0 To 2
        ProgressBar1.Value = ProgressBar1.Value + 1
        rstTurma.Open "select Turma from viewTurmasTST WHERE SiglaArea='" & vArea(j) & _
                        "' order by Turma", cnn, adOpenStatic, adLockReadOnly
        rstTurma.MoveFirst
        Do While Not rstTurma.EOF
            Y = 2 'volta ao começo da linha
            v = 2
            'calcula as previstas pj,p e c
            For i = 0 To 2
                ProgressBar1.Value = ProgressBar1.Value + 1
                'normais
                rstTotal.Open "select ods from viewOdsTurma where Turma like '" & Mid(rstTurma(0), 1, 10) & _
                               "%' and " & vClassificacao(i) & "and (PFECH>='" & strInicioPeriodo & _
                               "' and PFECH<='" & strFimPeriodo & "')", cnn, adOpenStatic, adLockReadOnly
                valor1 = rstTotal.RecordCount
                rstTotal.Close
                fSheet1.Cells(u, v) = valor1
                v = v + 1
                'alteradas
                rstTotal.Open "select * from viewOdsTurmaAlteradas where TURMA like '" & Mid(rstTurma(0), 1, 10) & _
                                "%' and " & vClassificacao(i) & " and DATA >'" & strInicioPeriodo & "' and DE >='" & strInicioPeriodo & _
                                "' and DE <='" & strFimPeriodo & "' and PARA > '" & strFimPeriodo & _
                                "'", cnn, adOpenStatic, adLockReadOnly
                fSheet.Cells(X, Y) = rstTotal.RecordCount + valor1
                fSheet1.Cells(u, v) = rstTotal.RecordCount
                rstTotal.Close
                v = v + 1
                Y = Y + 1 ' avança uma coluna
            Next
            'calcula os indisponiveis
            'normais
            rstTotal.Open "select * from viewOdsTurma where (Turma like '" & Mid(rstTurma(0), 1, 10) & _
                           "%' and PFECH>='" & strInicioPeriodo & _
                           "' and PFECH<='" & strFimPeriodo & "' and indisponivelturma=1)", cnn, adOpenStatic, adLockReadOnly
            valor1 = rstTotal.RecordCount
            fSheet1.Cells(u, v) = valor1
            rstTotal.Close
            v = v + 1
            'alteradas
            rstTotal.Open "select * from viewOdsTurmaAlteradas where (Turma like '" & Mid(rstTurma(0), 1, 10) & _
                           "%' and DATA >'" & strInicioPeriodo & "' and DE>='" & strInicioPeriodo & _
                           "' and DE<='" & strFimPeriodo & "' and PARA > '" & strFimPeriodo & _
                           "' and indisponivelturma=1)", cnn, adOpenStatic, adLockReadOnly
            fSheet.Cells(X, Y) = rstTotal.RecordCount + valor1
            fSheet1.Cells(u, v) = rstTotal.RecordCount
            rstTotal.Close
            u = u + 1
            Y = Y + 1 'avança uma coluna
            'calcula os executados previstos
                For i = 0 To 2
                    ProgressBar1.Value = ProgressBar1.Value + 1
                    rstTotal.Open "select ods from viewOdsTurma where (Turma like '" & Mid(rstTurma(0), 1, 10) & _
                                   "%') and " & vClassificacao(i) & "and (PFECH>='" & strInicioPeriodo & _
                                   "' and PFECH<='" & strFimPeriodo & _
                                   "' and FECHA is not null)", cnn, adOpenStatic, adLockReadOnly
                    fSheet.Cells(X, Y) = rstTotal.RecordCount
                    rstTotal.Close
                    Y = Y + 1 ' avança uma coluna
                Next
            'calcula executados atrasados
                rstTotal.Open "select ods from viewOdsTurma where Turma like '" & Mid(rstTurma(0), 1, 10) & _
                               "%' and (PFECH<'" & strInicioPeriodo & _
                               "' and FECHA>='" & strInicioPeriodo & _
                               "' and FECHA<='" & strFimPeriodo & "')", cnn, adOpenStatic, adLockReadOnly
                fSheet.Cells(X, Y) = rstTotal.RecordCount
                rstTotal.Close
                Y = Y + 1 ' avança uma coluna
            'calcula os NP's
                rstTotal.Open "select ods from viewOdsTurma where Turma like '" & Mid(rstTurma(0), 1, 10) & _
                               "%' and (PFECH >'" & strFimPeriodo & "' and FECHA>='" & strInicioPeriodo & _
                               "' and FECHA<='" & strFimPeriodo & "')", cnn, adOpenStatic, adLockReadOnly
                
                valor1 = rstTotal.RecordCount
                rstTotal.Close
                rstTotal.Open "select ods from viewOdsTurma where Turma like '" & Mid(rstTurma(0), 1, 10) & _
                               "%' and (PFECH>='" & strInicioPeriodo & _
                               "' and PFECH<='" & strFimPeriodo & "' and FECHA>='" & strInicioPeriodo & _
                               "' and FECHA<='" & strFimPeriodo & "' and PEDD >='" & strInicioPeriodo & _
                               "')", cnn, adOpenStatic, adLockReadOnly
                fSheet.Cells(X, Y) = rstTotal.RecordCount + valor1
                rstTotal.Close
                Y = Y + 3 ' avança tres colunas para calcular o anual
            'calcula as abertas para ano até a data
                rstTotal.Open "select ods from viewOdsTurma where Turma like '" & Mid(rstTurma(0), 1, 10) & _
                               "%' and (PFECH >= '01/01/2012' and PFECH <= '12/31/2012' and PEDD <='" & strFimPeriodo & "')", cnn, adOpenStatic, adLockReadOnly
                fSheet.Cells(X, Y) = rstTotal.RecordCount
                rstTotal.Close
                Y = Y + 1 ' avança uma coluna
            'calcula previstas ate periodo
                Dim strData As String
                strData = Month(strFimPeriodo) & "/" & Day(strFimPeriodo) & "/" & Year(strFimPeriodo)
                strData = DateAdd("d", 10, strData)
                strData = Month(strData) & "/" & Day(strData) & "/" & Year(strData)
                rstTotal.Open "select ods from viewOdsTurma where Turma like '" & Mid(rstTurma(0), 1, 10) & _
                               "%' and (PFECH >= '01/01/2012' and PFECH <='" & strFimPeriodo & _
                               "' and PEDD <='" & strData & "')", cnn, adOpenStatic, adLockReadOnly
                fSheet.Cells(X, Y) = rstTotal.RecordCount
                rstTotal.Close
                Y = Y + 1 ' avança uma coluna
            'calcula concluidas ate periodo
                rstTotal.Open "select ods from viewOdsTurma where (Turma like '" & Mid(rstTurma(0), 1, 10) & _
                               "%' and FECHA >= '01/01/2012' and FECHA <='" & strFimPeriodo & "')", cnn, adOpenStatic, adLockReadOnly
                fSheet.Cells(X, Y) = rstTotal.RecordCount
                rstTotal.Close
                Y = Y + 4 ' avança quatro colunas para finalizar
            'calcula as que faltam fazer até o fim do ano
                rstTotal.Open "select ods from viewOdsTurma where Turma like '" & Mid(rstTurma(0), 1, 10) & _
                               "%' and (PFECH >= '01/01/2012' and PFECH <= '12/31/2012' and PEDD <='" & strData & _
                               "' and FECHA is null)", cnn, adOpenStatic, adLockReadOnly
                fSheet.Cells(X, Y) = rstTotal.RecordCount
                rstTotal.Close
                    
        X = X + 1 ' muda de linha
        rstTurma.MoveNext
        Loop
        rstTurma.Close
        'pula uma linha entre a mecanica e a elétrica
        If j <> 1 Then X = X + 1
        If j <> 1 Then u = u + 1
    Next
    'mostra a planilha
    fApp.Visible = True
    fSheet.Visible = True
    fBook.Save
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub


