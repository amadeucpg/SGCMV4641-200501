VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.ocx"
Begin VB.Form frmAguarde 
   Caption         =   "Aguarde"
   ClientHeight    =   1545
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5145
   ControlBox      =   0   'False
   Icon            =   "Aguarde.frx":0000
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
Attribute VB_Name = "frmAguarde"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim CaminhoDestino As String
Dim booFom As Boolean
Private Sub Form_Activate()
On Error GoTo Errado
Dim rstExcel As New ADODB.Recordset
    
    booFom = IsLoaded("frmFomLista")
    
    rstExcel.CursorLocation = adUseClient
    strSQL = "select"
    
    If booFom Then
        rstExcel.Open "Select n_fom,data,funcionario,Area,dt_fim,concluido,Local_Eqpto,Equipamento,textdescricao_ev,textdisposicao,Area_1,Area_2,Area_3,Area_4 " & fomTabela & fomFiltro & fomOrdem, cnnFom, adOpenStatic, adLockReadOnly
        ProgressBar1.Max = rstExcel.RecordCount
        rstExcel.Sort = rstFom.Sort
    Else
        rstExcel.Open "Select ods,arquivo,pedn,pedd,pfech,fecha,usina,unidade,desc1,[SITUAÇÃO],[MANUTENÇÃO] " & odsTabela & odsFiltro & odsOrdem, cnn, adOpenStatic, adLockReadOnly
        ProgressBar1.Max = rstExcel.RecordCount
        rstExcel.Sort = rstOds.Sort
    End If
    
    CaminhoDestino = "C:\CEM"
    
    If Not ArquivoExiste(CaminhoDestino) Then
        MkDir CaminhoDestino
    End If

On Error GoTo ErroArquivoOrigem
    If booFom Then
        Call FileCopy("\\172.16.4.186\manutencao\ModelosCem\fom.xlsx", CaminhoDestino & "\fom1.xlsx")
    Else
        Call FileCopy("\\172.16.4.186\manutencao\ModelosCem\ODS.xls", CaminhoDestino & "\ODS1.xls")
    End If
    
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
   If booFom Then
    Set fBook = fApp.Workbooks.Open(CaminhoDestino & "\fom1.xlsx")
   Else
    Set fBook = fApp.Workbooks.Open(CaminhoDestino & "\ODS1.xls")
   End If
   'Defina Uma nova Planilha
   Set fSheet = fApp.ActiveWorkbook.Sheets("Dados")
   
   With rst
    X = 4
    ' começa a baixar os dados da tabela
    frmAguarde.ProgressBar1.Value = 0
    fSheet.Cells(1, 5) = strTitulo & "   Data: " & Date
    fSheet.Cells(2, 1) = "Total de " & .RecordCount & " ODS's"
'    For Y = 1 To .Fields.Count
'        fSheet.Cells(X, Y) = .Fields(Y - 1).Name
'    Next Y
'    X = 5
    .MoveFirst
    Do While Not .EOF
        For Y = 1 To .Fields.Count
            fSheet.Cells(X, Y) = .Fields(Y - 1).Value
        Next Y
        
        X = X + 1
        
        frmAguarde.ProgressBar1.Value = frmAguarde.ProgressBar1.Value + 1
        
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



