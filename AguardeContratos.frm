VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.ocx"
Begin VB.Form frmAguardeContratos 
   Caption         =   "Aguarde"
   ClientHeight    =   1545
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5145
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   1545
   ScaleWidth      =   5145
   StartUpPosition =   2  'CenterScreen
   Begin MSComctlLib.ProgressBar ProgressBar1 
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   840
      Width           =   4935
      _ExtentX        =   8705
      _ExtentY        =   450
      _Version        =   393216
      Appearance      =   1
   End
   Begin VB.Label Label1 
      Caption         =   "Aguarde. Exportação em andamento."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   4695
   End
End
Attribute VB_Name = "frmAguardeContratos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim CaminhoDestino As String
Private Sub Form_Activate()
On Error GoTo Errado
Dim rstExcel As New ADODB.Recordset
    rstExcel.CursorLocation = adUseClient
    strSQL = "select"
    rstExcel.Open "Select PROCESSO, CONTRATOS.ODS, GESTOR, USINA AS ESTRUTURA, OBJETO AS DESCRIÇÃO, DataLimEnvioDoc AS [PREV.DOC.], DataEnvioDoc AS GESTO, " & _
                      "DataEmissaoDoc AS [COORD.],DataEnvioPJ as GERÊNCIA, DatarETORNOPJ AS PJ, DataEnvioDiretoria AS DIRETORIA, DataEnvioAS AS SUPRIM, DataInclusaoGpl AS [INICIO GPL]," & _
                      "DataConclusaoLicitacao As [TERM GPL], [AUTORIZAÇÃO DE INÍCIO] As [AUTOR INICIO], [PREVISÃO DE CONCLUSÃO] As [PREV CONCLUSÃO], [CONCLUSÃO], [REQUISIÇÃO], [REQUISIÇÃO DATA], PEDIDO, " & _
                      "[PEDIDO DATA], [IF], [CARTA DE AUTORIZAÇÃO]" & _
    "FROM CONTRATOS LEFT JOIN ODS ON CONTRATOS.ODS = ODS.ODS " & _
    contratosFiltro & contratosOrdem, cnn, adOpenStatic, adLockReadOnly
    ProgressBar1.Max = rstExcel.RecordCount
    rstExcel.Sort = frmContratosListaGerencia.Adodc1.Recordset.Sort
    
    CaminhoDestino = "C:\Users\" & sUserID & "\Documents\CEM"
    
    If Not ArquivoExiste(CaminhoDestino) Then
        MkDir CaminhoDestino
    End If

On Error GoTo ErroArquivoOrigem
    Call FileCopy("\\172.16.4.186\Manutencao\ModelosCem\CONTRATOS.xls", CaminhoDestino & "\CONTRATOS1.xls")

    Call CriaPlanilha(rstExcel)
    
    rstExcel.Close
    
Exit_SemErro:
    Unload Me
    Exit Sub
Errado:
        MsgBox Err.Description & " - Erro nº " & Err.Number
        Resume Exit_SemErro
ErroArquivoOrigem:
        MsgBox "Não é possivel executar a tarefa solicitada. Provavelmente a pasta " & vbCrLf & _
               "ModelosCem foi removida ou renomeada idevidamente. Entre em contato" & vbCrLf & _
               "com o administrador do sistema."
        Resume Exit_SemErro

End Sub

Private Sub Form_Load()

    Screen.MousePointer = vbHourglass

End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)

    Screen.MousePointer = vbDefault

End Sub
Function CriaPlanilha(rst As ADODB.Recordset)
On Error GoTo Errado

   Dim fApp As Excel.Application
   Dim fBook As Excel.Workbook
   Dim fSheet As Excel.Worksheet

   'Carregar o Excel:
   Set fApp = CreateObject("Excel.Application")
   'Crie um WorkBook:
   Set fBook = fApp.Workbooks.Open(CaminhoDestino & "\CONTRATOS1.xls")
   'Defina Uma nova Planilha
   Set fSheet = fApp.ActiveWorkbook.Sheets("Dados")
   
   With rst
    X = 4
    ' começa a baixar os dados da tabela
    ProgressBar1.Value = 0
    fSheet.Cells(1, 5) = strTitulo & "   Data: " & Date
    fSheet.Cells(2, 1) = "Total de " & .RecordCount & " ODS's"
    
    .MoveFirst
    Do While Not .EOF
        For Y = 1 To .Fields.Count
              fSheet.Cells(X, Y) = .Fields(Y - 1).Value
        Next Y
        
        X = X + 1
        
        ProgressBar1.Value = ProgressBar1.Value + 1
        
        .MoveNext
    Loop
    X = X + 1
    .MoveLast
    End With
    
    fApp.Visible = True
    fSheet.Visible = True
    fBook.Save

   'Limpe as variáveis de Objeto:
   Set fSheet = Nothing
   Set fBook = Nothing
   Set fApp = Nothing

Exit_SemErro:
    Exit Function
Errado:
    MsgBox "Erro durante a exportação dos dados para o Excel. " & vbCrLf & Err.Description
    Resume Exit_SemErro
End Function


