VERSION 5.00
Begin VB.Form frmParametroIndices 
   Caption         =   "Escolher parametros para os indices"
   ClientHeight    =   2235
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7125
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2235
   ScaleWidth      =   7125
   StartUpPosition =   2  'CenterScreen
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
      Top             =   1680
      Width           =   975
   End
   Begin VB.ComboBox cboTipoManutencao 
      Height          =   315
      ItemData        =   "ParametroIndices.frx":0000
      Left            =   4320
      List            =   "ParametroIndices.frx":000D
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
      Top             =   1680
      Width           =   975
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Passo 3 - Click em ""OK"" para visualizar os indices ou em ""Voltar"" para retornar ao menu principal."
      Height          =   195
      Left            =   120
      TabIndex        =   5
      Top             =   1200
      Width           =   6885
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Passo 2 - Escolha tipo de manutenção desejado. ------------>"
      Height          =   195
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
Attribute VB_Name = "frmParametroIndices"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim strSelectRel As String
Dim CaminhoDestino As String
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

    strConexao = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\Indices.mdb;Persist Security Info=False"
    Set conexao = New ADODB.Connection
    conexao.Open strConexao

    booJaFechado = False

    If cboPeriodo = "Mês corrente" Then
        intMes = DatePart("m", Date)
        intAno = DatePart("yyyy", Date)
    Else
        intMes = DatePart("m", CDate(cboPeriodo))
        intAno = DatePart("yyyy", CDate(cboPeriodo))
    End If
    
    strTipoManutencao = cboTipoManutencao
    
    'Veririfca se já existe fechamento deste periodo
    Set rstVerifica = New ADODB.Recordset
    With rstVerifica
        .CursorLocation = adUseClient
        .Open "select * from tbindices where mes=" & intMes & " and ano=" & intAno & " and tipomanutencao='" & Trim(strTipoManutencao) & "'", conexao, adOpenStatic, adLockReadOnly
        If .RecordCount > 0 Then
            booJaFechado = True
        End If
        .Close
        Set rstVerifica = Nothing
    End With
    
    If booJaFechado Then 'se já existir fechamento faz isto
            'atribui o recordset shepe gerado ao datareport e define alguns dados ao rodapé do relatório
           
            strSelectRel = ""
            strSelectRel = "SELECT Mes, Ano, Setor, Turma, PrevInicial, AbertasMes, Prorrogado, TotalPrevisto, Indisponivel, PrevPossivel, RealizadoQuant, RealizadoAntecipado, RealizadoPorcent "
            strSelectRel = strSelectRel & "FROM tbIndices "
            strSelectRel = strSelectRel & "where mes=" & intMes & " and ano=" & intAno & " and tipomanutencao='" & Trim(strTipoManutencao) & "'"
            rstExcel.Open strSelectRel & " order by setor,turma", conexao, adOpenStatic, adLockReadOnly
            
            strSelectRel = "SELECT tbIndices.Turma, Sum(PrevPossivel) AS SomaDePrevPossivel, Sum(RealizadoQuant) AS SomaDeRealizadoQuant "
            strSelectRel = strSelectRel & "From tbIndices "
            strSelectRel = strSelectRel & "where mes<=" & intMes & " and mes>=1 and ano=" & intAno & " and tipomanutencao='" & Trim(strTipoManutencao) & "' "
            strSelectRel = strSelectRel & "GROUP BY Turma"
            rsRelat.Open strSelectRel, conexao, adOpenStatic, adLockReadOnly
            
            CaminhoDestino = "C:\Documents and Settings\" & sUserID & "\Meus documentos\CEM"
            
            If Not ArquivoExiste(CaminhoDestino) Then
                MkDir CaminhoDestino
            End If
            
            CaminhoDestino = CaminhoDestino & "\AcompPrazos1.xls"
            
            If strTipoManutencao = "PREVENTIVAS" Then
                Call FileCopy(App.Path & "\ModelosCem\AcompPrazosPrev.xls", CaminhoDestino)
            Else
                Call FileCopy(App.Path & "\ModelosCem\AcompPrazos.xls", CaminhoDestino)
            End If
            
            Call CriaPlanilha(rstExcel, rsRelat)
            
            rstExcel.Close
            rsRelat.Close
            
    Else ' se não existir fechamento, calcula
        strInicioPeriodo = DateSerial(intAno, intMes, 1)
        strFimPeriodo = DateSerial(intAno, intMes + 1, 0)
        strInicioPeriodo = Month(strInicioPeriodo) & "/" & Day(strInicioPeriodo) & "/" & Year(strInicioPeriodo)
        strFimPeriodo = Month(strFimPeriodo) & "/" & Day(strFimPeriodo) & "/" & Year(strFimPeriodo)
        
        Select Case cboTipoManutencao
            Case Is = ""
                MsgBox "Voce não escolheu o tipo de manutenção."
                cboTipoManutencao.SetFocus
                SendKeys "{f4}"
                Exit Sub
            Case Is = "CORRETIVAS"
                strCondicaoManutencao = "([MANUTENÇÃO]<> 'PREVENTIVA' AND [MANUTENÇÃO]<> 'PLANEJADAS') "
            Case Is = "PREVENTIVAS"
                strCondicaoManutencao = "([MANUTENÇÃO]= 'PREVENTIVA') "
            Case Is = "PLANEJADAS"
                strCondicaoManutencao = "([MANUTENÇÃO]= 'PLANEJADAS') "
        End Select
        
        frmIndices.Show vbModal, Me

    End If
    
    conexao.Close
    Set conexao = Nothing

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub Form_Load()
On Error GoTo Errado

    'carrega combo periodo
    cboPeriodo.AddItem "Mês corrente"
    
    For i = 1 To 11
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
Sub CriaPlanilha(rst As ADODB.Recordset, rstSoma As ADODB.Recordset)
   Dim fApp As Excel.Application
   Dim fBook As Excel.Workbook
   Dim fSheet As Excel.Worksheet

    'Carregar o Excel:
    Set fApp = CreateObject("Excel.Application")
    'Crie um WorkBook:
    Set fBook = fApp.Workbooks.Open(CaminhoDestino)
    'Defina Uma nova Planilha
    Set fSheet = fApp.ActiveWorkbook.Sheets("Dados")
    rst.MoveFirst
    fSheet.Cells(2, 7) = cboTipoManutencao
    fSheet.Cells(3, 7) = UCase(MonthName(rst!mes)) & "/" & rst!ano
    X = 5
    'baixar tabelas
    Do While Not rst.EOF
        For Y = 1 To rst.Fields.Count
            fSheet.Cells(X, Y) = rst(Y - 1)
        Next Y
        rstSoma.Find "Turma='" & rst!Turma & "'", , , 1
        If strTipoManutencao <> "PREVENTIVAS" Then fSheet.Cells(X, Y) = rstSoma(1)
        Y = Y + 1
        fSheet.Cells(X, Y) = rstSoma(2)
        X = X + 1
        rst.MoveNext
    Loop

    fApp.Visible = True
    fSheet.Visible = True
    fBook.Save

   'Limpe as variáveis de Objeto:
   Set fSheet = Nothing
   Set fBook = Nothing
   Set fApp = Nothing
End Sub

