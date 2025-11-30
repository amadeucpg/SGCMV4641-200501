VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmLista 
   Caption         =   "Lista"
   ClientHeight    =   7275
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8160
   Icon            =   "Lista.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7275
   ScaleWidth      =   8160
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnOk 
      Height          =   375
      Left            =   5160
      Picture         =   "Lista.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Sai salvando"
      Top             =   6840
      Width           =   375
   End
   Begin VB.CommandButton btnVisualizar 
      Height          =   495
      Left            =   6480
      Picture         =   "Lista.frx":09CC
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Visualizar pedido"
      Top             =   6240
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.CommandButton btnSair 
      Height          =   375
      Left            =   7035
      Picture         =   "Lista.frx":0B3E
      Style           =   1  'Graphical
      TabIndex        =   5
      Tag             =   "1"
      ToolTipText     =   "Cancela"
      Top             =   6840
      Width           =   375
   End
   Begin VB.CommandButton btnPrimeiroReg 
      Height          =   375
      Left            =   5535
      Picture         =   "Lista.frx":0C40
      Style           =   1  'Graphical
      TabIndex        =   4
      Tag             =   "1"
      ToolTipText     =   "Primeiro registro"
      Top             =   6840
      Width           =   375
   End
   Begin VB.CommandButton btnVoltaReg 
      Height          =   375
      Left            =   5910
      Picture         =   "Lista.frx":0D42
      Style           =   1  'Graphical
      TabIndex        =   3
      Tag             =   "1"
      ToolTipText     =   "Volta um registro"
      Top             =   6840
      Width           =   375
   End
   Begin VB.CommandButton btnAvancaReg 
      Height          =   375
      Left            =   6285
      Picture         =   "Lista.frx":0EB4
      Style           =   1  'Graphical
      TabIndex        =   2
      Tag             =   "1"
      ToolTipText     =   "Avança registro"
      Top             =   6840
      Width           =   375
   End
   Begin VB.CommandButton btnUltimoReg 
      Height          =   375
      Left            =   6660
      Picture         =   "Lista.frx":1026
      Style           =   1  'Graphical
      TabIndex        =   1
      Tag             =   "1"
      ToolTipText     =   "Último registro"
      Top             =   6840
      Width           =   375
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Left            =   0
      TabIndex        =   0
      Top             =   6885
      Width           =   4695
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   6135
      Left            =   0
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   0
      Width           =   8055
      _ExtentX        =   14208
      _ExtentY        =   10821
      _Version        =   393216
      AllowUpdate     =   0   'False
      HeadLines       =   1
      RowHeight       =   15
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
         DataField       =   ""
         Caption         =   ""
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
         DataField       =   ""
         Caption         =   ""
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
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Obs.: Listado em ordem alfabética pelo nome."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   0
      TabIndex        =   9
      Top             =   6240
      Width           =   4785
   End
   Begin VB.Label Label1 
      Caption         =   "Pesquisar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   0
      TabIndex        =   7
      Top             =   6555
      Width           =   2295
   End
End
Attribute VB_Name = "frmLista"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim rstUsusarios As New ADODB.Recordset
Dim rstLista As New ADODB.Recordset

Private Sub btnOk_Click()
On Error GoTo Errado

    If IsLoaded("frmPeqComprasVisual") Or IsLoaded("frmPeqComprasItem") Then
        If strTipoLista = "EmpresaContratada" Then
            frmPeqComprasVisual.txtEmpresaContratada.Text = rstLista!Nome_Fornecedor
            frmPeqComprasVisual.TXTcODIGOsAP.Text = rstLista!Codigo_Sap
        End If
        If strTipoLista = "Materiais" Then
            frmPeqComprasItem.cboCodigo.Text = rstLista!cod_sap
            frmPeqComprasItem.txtDescricao.Text = rstLista!descricao
            frmPeqComprasItem.txtUnidade.Text = rstLista!unidade
        End If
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

Private Sub btnVoltaReg_Click()
On Error GoTo Errado

    rstUsusarios.MovePrevious

    If rstUsusarios.BOF Then
        rstUsusarios.MoveFirst
        btnVoltaReg.Enabled = False
    End If
    
    btnAvancaReg.Enabled = True

   
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnAvancaReg_Click()
On Error GoTo Errado

    rstUsusarios.MoveNext

    If rstUsusarios.EOF Then
        rstUsusarios.MoveLast
        btnAvancaReg.Enabled = False
    End If
    
    btnVoltaReg.Enabled = True

   
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnUltimoReg_Click()
On Error GoTo Errado

    rstUsusarios.MoveLast
    btnAvancaReg.Enabled = False
    btnVoltaReg.Enabled = True

   
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub btnPrimeiroReg_Click()
On Error GoTo Errado

    rstUsusarios.MoveFirst
    btnAvancaReg.Enabled = True
    btnVoltaReg.Enabled = False
   
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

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
Dim strString As String
    
    If strTipoLista = "EmpresaContratada" Then
    cnnAccess.CursorLocation = adUseClient
    cnnAccess.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\Indices.mdb;Persist Security Info=False"
    rstLista.Open "SELECT Nome_Fornecedor, Codigo_Sap FROM Lista_Fornecedores order by Nome_Fornecedor", cnnAccess, adOpenStatic, adLockReadOnly
    End If

    If strTipoLista = "Materiais" Then
    cnnAccess.CursorLocation = adUseClient
    cnnAccess.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\Indices.mdb;Persist Security Info=False"
    rstLista.Open "select * from materiais order by descricao", cnnAccess, adOpenStatic, adLockReadOnly
    End If
    
    Set DataGrid1.DataSource = rstLista
    
    If strTipoLista = "EmpresaContratada" Then
        DataGrid1.Columns(0).Width = 4000
        DataGrid1.Columns(1).Width = 1000
        DataGrid1.Columns(1).Alignment = dbgCenter
    End If
    
    If strTipoLista = "Materiais" Then
        DataGrid1.Columns(1).Width = 4000
    End If
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo Errado

    If rstLista.State = adStateOpen Then rstLista.Close
    
    If cnnAccess.State = adStateOpen Then cnnAccess.Close
   

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub Text1_Change()
On Error GoTo Errado

    If Text1 <> "" Then
    If strTipoLista = "EmpresaContratada" Then rstLista.Find "Nome_Fornecedor like '" & Text1 & "*'", , , 1
    If strTipoLista = "Materiais" Then rstLista.Find "descricao like '" & Text1 & "*'", , , 1
    End If
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
End Sub


