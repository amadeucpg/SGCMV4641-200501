VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form frmAguardeGrafPedidos 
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
Attribute VB_Name = "frmAguardeGrafPedidos"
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
    ProgressBar1.Max = 33
    ProgressBar1.Value = 0
    CaminhoDestino = "C:\Documents and Settings\" & sUserID & "\Meus documentos\CEM"
    
    If Not ArquivoExiste(CaminhoDestino) Then
        MkDir CaminhoDestino
    End If

On Error GoTo ErroArquivoOrigem
    Call FileCopy(App.Path & "\ModelosCem\GraficoPedidos.xls", CaminhoDestino & "\GraficoPedidos1.xls")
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
Dim rst As New ADODB.Recordset
Dim Area(3) As String
Dim fApp As Excel.Application
Dim fBook As Excel.Workbook
Dim fSheet As Excel.Worksheet
Dim periodo As String
    'Carregar o Excel:
    Set fApp = CreateObject("Excel.Application")
    'Define um WorkBook:
ProgressBar1.Value = ProgressBar1.Value + 1
    Set fBook = fApp.Workbooks.Open(CaminhoDestino & "\GraficoPedidos1.xls")
    'Defina Planilha
ProgressBar1.Value = ProgressBar1.Value + 1
    Set fSheet = fApp.ActiveWorkbook.Sheets("Dados")
    tempo1! = Timer
ProgressBar1.Value = ProgressBar1.Value + 1
ProgressBar1.Value = ProgressBar1.Value + 1
    'Preenche tipo manutenção
    fSheet.Cells(1, 1) = "Gráfico dos indices de atendimentos aos serviços solicitados pelos clientes   -   Data " & Date
    periodo = Format(Date, "mmmm/yy")
        Y = 2
    For i = 12 To 0 Step -1
        Y = Y + 1
        X = 29
        strSQL$ = "SELECT Count(PEDIDO) AS abertas "
        If cTermica Then
            strSQL = strSQL & "From Pedidostermo "
        Else
            strSQL = strSQL & "From PedidosLt "
        End If
        strSQL = strSQL & "Where month(emissao)='" & Month(DateAdd("m", -i, periodo)) & "' and year(emissao)='" & Year(DateAdd("m", -i, periodo)) & "'"
        
        rst.Open strSQL, cnn, adOpenStatic, adLockReadOnly
ProgressBar1.Value = ProgressBar1.Value + 1
        fSheet.Cells(X, Y) = Month(DateAdd("m", -i, periodo)) & "/" & Year(DateAdd("m", -i, periodo))
        X = X + 1
        fSheet.Cells(X, Y) = rst!abertas
        rst.Close
        
        strSQL$ = "SELECT Count(PEDIDO) AS fechadas "
        
        If cTermica Then
            strSQL = strSQL & "From Pedidostermo "
        Else
            strSQL = strSQL & "From PedidosLt "
        End If
        
        strSQL = strSQL & "Where month(datarr)='" & Month(DateAdd("m", -i, periodo)) & "' and year(datarr)='" & Year(DateAdd("m", -i, periodo)) & "'"
        
        rst.Open strSQL, cnn, adOpenStatic, adLockReadOnly
        fSheet.Cells(X + 1, Y) = rst!fechadas
ProgressBar1.Value = ProgressBar1.Value + 1
        rst.Close
    Next
    
        strSQL$ = "SELECT Count(PEDIDO) AS saldo "
        If cTermica Then
            strSQL = strSQL & "From Pedidostermo "
        Else
            strSQL = strSQL & "From PedidosLt "
        End If
        strSQL = strSQL & "Where datarr is null"
        
        rst.Open strSQL, cnn, adOpenStatic, adLockReadOnly
        fSheet.Cells(X + 2, Y) = rst!saldo
        rst.Close
        
ProgressBar1.Value = ProgressBar1.Value + 1

    fApp.Visible = True
    fBook.Save
    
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
