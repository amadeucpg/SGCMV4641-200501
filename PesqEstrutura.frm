VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmPesqEstrutura 
   Caption         =   "Pesquisar Estruturas"
   ClientHeight    =   6210
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6345
   LinkTopic       =   "Form1"
   ScaleHeight     =   6210
   ScaleWidth      =   6345
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnOk 
      Height          =   600
      Left            =   2572
      Picture         =   "PesqEstrutura.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Sai salvando"
      Top             =   5520
      Width           =   600
   End
   Begin VB.CommandButton btnSair 
      Height          =   600
      Left            =   3172
      Picture         =   "PesqEstrutura.frx":0102
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Cancela"
      Top             =   5520
      Width           =   600
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   4815
      Left            =   105
      TabIndex        =   0
      ToolTipText     =   "Escolha a estrutura desejada e click no botão verde ou de um duplo-click sobre a estrutura desejada."
      Top             =   120
      Width           =   6135
      _ExtentX        =   10821
      _ExtentY        =   8493
      _Version        =   393216
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "usina"
         Caption         =   "SIGLA"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "usina1"
         Caption         =   "DESCRIÇÃO"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   4995,213
         EndProperty
      EndProperty
   End
   Begin VB.Label Label1 
      Caption         =   "Escolha a estrutura desejada e click no botão verde ou de um duplo-click sobre a estrutura de sejada."
      Height          =   375
      Left            =   105
      TabIndex        =   3
      Top             =   5040
      Width           =   6135
   End
End
Attribute VB_Name = "frmPesqEstrutura"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim rst As New ADODB.Recordset

Private Sub DataGrid1_DblClick()
On Error GoTo Errado

    btnOk_Click

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Form_Load()
On Error GoTo Errado

    rst.CursorLocation = adUseClient
    rst.Open "Select usina, usina1 from usina order by usina", cnn, adOpenStatic, adLockReadOnly
    Set DataGrid1.DataSource = rst
    
    If IsLoaded("frmPedidosAlterar") Then rst.Find "usina='" & frmPedidosAlterar.cmbEstrutura & "'"
           
    'End If
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub
Private Sub btnOk_Click()
On Error GoTo Errado

    If IsLoaded("frmPedidosIncluir") Then
        frmPedidosIncluir.cmbEstrutura.Text = rst!usina
    End If
    
    If IsLoaded("frmPedidosAlterar") Then
        frmPedidosAlterar.cmbEstrutura.Text = rst!usina
        frmPedidosAlterar.btnOk.Enabled = True
    End If
    
    If IsLoaded("frmPreventivasCadastro") Then
        frmPreventivasCadastro.txtEstrutura.Text = rst!usina
        frmPreventivasCadastro.txtNomeEstrutura.Text = rst!usina1
    End If
    
    Unload Me

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
End Sub

Private Sub btnSair_Click()
On Error GoTo Errado

    Unload Me

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo Errado

    rst.Close
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
