VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmAguardeGrafCem 
   Caption         =   "Aguarde"
   ClientHeight    =   2250
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7110
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   2250
   ScaleWidth      =   7110
   StartUpPosition =   2  'CenterScreen
   Begin MSComctlLib.ProgressBar ProgressBar1 
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   960
      Width           =   6855
      _ExtentX        =   12091
      _ExtentY        =   450
      _Version        =   393216
      Appearance      =   1
   End
   Begin VB.Label lblTipoManutencao 
      Alignment       =   2  'Center
      Caption         =   "Aguarde. Calculando valores do gráfico."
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
      Left            =   968
      TabIndex        =   2
      Top             =   1560
      Width           =   5175
   End
   Begin VB.Label Label1 
      Caption         =   "Aguarde. Calculando valores do gráfico."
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
      Left            =   968
      TabIndex        =   0
      Top             =   240
      Width           =   5175
   End
End
Attribute VB_Name = "frmAguardeGrafCem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim CaminhoOrigem As String
Dim CaminhoDestino As String
Private Sub Form_Activate()
On Error GoTo Errado
Dim rstExcel As New ADODB.Recordset

    Screen.MousePointer = vbHourglass
    ProgressBar1.Max = 31
    ProgressBar1.Value = 0
    CaminhoDestino = "C:\Documents and Settings\" & sUserID & "\Meus documentos\CEM"
    
    If Not ArquivoExiste(CaminhoDestino) Then
        MkDir CaminhoDestino
    End If

On Error GoTo ErroArquivoOrigem
    Call FileCopy(App.Path & "\ModelosCem\GraficoCem.xls", CaminhoDestino & "\GrafCem.xls")
ProgressBar1.Value = ProgressBar1.Value + 1
On Error GoTo Errado
    Call CriaPlanilha
ProgressBar1.Value = ProgressBar1.Value + 1
Exit_SemErro:
    Screen.MousePointer = vbDefault
    Unload Me
    Exit Sub
Errado:
        MsgBox Err.Description & " - Erro nº " & Err.Number
        Resume Exit_SemErro
ErroArquivoOrigem:
        MsgBox "Não é possivel executar a tarefa solicitada. Provavelmente a pasta ModelosSGCM" & vbCrLf & _
               "ou um dos seus componentes foi removido ou renomeado idevidamente." & vbCrLf & _
               "Entre em contato com um dos administradores do sistema.", vbCritical, "Erro ao criar o arquivo Excel."
        Resume Exit_SemErro
End Sub

Private Sub Form_Load()

    Screen.MousePointer = vbHourglass

End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)

    Screen.MousePointer = vbDefault

End Sub
Function CriaPlanilha()
On Error GoTo Errado
Dim rstArea As New ADODB.Recordset
Dim rst As New ADODB.Recordset
Dim area() As String
Dim fApp As Excel.Application
Dim fBook As Excel.Workbook
Dim fSheet As Excel.Worksheet
Dim periodo As String
    'Carregar o Excel:
    Set fApp = CreateObject("Excel.Application")
    'Define um WorkBook:
ProgressBar1.Value = ProgressBar1.Value + 1
    Set fBook = fApp.Workbooks.Open(CaminhoDestino & "\GrafCem.xls")
    'Defina Planilha
ProgressBar1.Value = ProgressBar1.Value + 1
    Set fSheet = fApp.ActiveWorkbook.Sheets("GraficoCem")
    tempo1! = Timer
ProgressBar1.Value = ProgressBar1.Value + 1
    strConexao = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\Indices.mdb;Persist Security Info=False"
    Set conexao = New ADODB.Connection
    conexao.Open strConexao
ProgressBar1.Value = ProgressBar1.Value + 1
    'Preenche tipo manutenção
    fSheet.Cells(1, 1) = "Gráfico dos indices de cumprimento de prazos das manutenções - " & lblTipoManutencao & " - Data " & Date
    periodo = Format(Date, "mmmm/yy")
    Y = 4
    For i = 12 To 1 Step -1
        X = 70
        strSQL$ = "SELECT * From tbIndices "
        strSQL = strSQL & " Where ((tbIndices.TipoManutencao) = '" & strTipoManutencao & "') "
        strSQL = strSQL & "and mes=" & Month(DateAdd("m", i * -1, periodo)) & " and ano=" & Year(DateAdd("m", i * -1, periodo))
        strSQL = strSQL & " ORDER BY tbIndices.Mes, tbIndices.Setor"
        rst.CursorLocation = adUseClient
        rst.Open strSQL, conexao, adOpenStatic, adLockReadOnly
ProgressBar1.Value = ProgressBar1.Value + 1
        fSheet.Cells(X, Y) = Format(MonthName(Month(DateAdd("m", i * -1, periodo))) & "/" & Year(DateAdd("m", i * -1, periodo)), "mmm/yyyy")
        If Not rst.EOF Then rst.MoveFirst
        X = X + 1
        Do While Not rst.EOF
            fSheet.Cells(X, 3) = rst!Turma
            fSheet.Cells(X, Y) = rst!realizadoporcent
            fSheet.Cells(X, Y + 1) = rst!prevpossivel
            fSheet.Cells(X, Y + 2) = rst!realizadoquant
            fSheet.Cells(X, Y + 3) = rst!realizadoantecipado
            
            rst.MoveNext
            X = X + 1
        Loop
ProgressBar1.Value = ProgressBar1.Value + 1
        Y = Y + 4
        rst.Close
    Next
ProgressBar1.Value = ProgressBar1.Value + 1
    
    fApp.Visible = True
    fBook.Save
conexao.Close
    
Exit_SemErro:
    'Limpe as variáveis de Objeto:
    Set fSheet = Nothing
    Set fBook = Nothing
    Set fApp = Nothing
    Exit Function
Errado:
    MsgBox "Erro durante a exportação dos dados para o Excel. " & vbCrLf & Err.Description
    Resume Exit_SemErro
End Function
