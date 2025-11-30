VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmUsuariosFomLista 
   Caption         =   "Usuários do Sistema FOM"
   ClientHeight    =   7635
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10695
   LinkTopic       =   "Form1"
   ScaleHeight     =   7635
   ScaleMode       =   0  'User
   ScaleWidth      =   11257.89
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnUltimoReg 
      Height          =   615
      Left            =   5633
      Picture         =   "UsuariosFomLista.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Último registro"
      Top             =   6945
      Width           =   615
   End
   Begin VB.CommandButton btnAvancaReg 
      Height          =   615
      Left            =   5018
      Picture         =   "UsuariosFomLista.frx":0102
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Avança um registro"
      Top             =   6945
      Width           =   615
   End
   Begin VB.CommandButton btnVoltaReg 
      Height          =   615
      Left            =   4403
      Picture         =   "UsuariosFomLista.frx":0274
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Volta um registro"
      Top             =   6945
      Width           =   615
   End
   Begin VB.CommandButton btnPrimeiroReg 
      Height          =   615
      Left            =   3788
      Picture         =   "UsuariosFomLista.frx":03E6
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Primeiro registro"
      Top             =   6945
      Width           =   615
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "UsuariosFomLista.frx":04E8
      Height          =   6735
      Left            =   0
      TabIndex        =   2
      Top             =   105
      Width           =   10695
      _ExtentX        =   18865
      _ExtentY        =   11880
      _Version        =   393216
      AllowUpdate     =   0   'False
      Enabled         =   -1  'True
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
      ColumnCount     =   4
      BeginProperty Column00 
         DataField       =   "id"
         Caption         =   "Sequencial"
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
         DataField       =   "nome"
         Caption         =   "Nome do Usuário"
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
      BeginProperty Column02 
         DataField       =   "login"
         Caption         =   "Login do Usuário"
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
      BeginProperty Column03 
         DataField       =   "email"
         Caption         =   "E-Mail do usuário"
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
            Alignment       =   2
            Object.Visible         =   0   'False
            ColumnWidth     =   947,666
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   4500,222
         EndProperty
         BeginProperty Column02 
            Alignment       =   2
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   4500,222
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton btnNovoReg 
      Height          =   615
      Left            =   6248
      Picture         =   "UsuariosFomLista.frx":04FD
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Incluir novo usuário"
      Top             =   6945
      Width           =   615
   End
   Begin VB.CommandButton btnSair 
      Height          =   615
      Left            =   8093
      Picture         =   "UsuariosFomLista.frx":05FF
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Sair"
      Top             =   6945
      Width           =   615
   End
   Begin VB.CommandButton btnExcluir 
      Height          =   615
      Left            =   7478
      Picture         =   "UsuariosFomLista.frx":0701
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Excluir usuário"
      Top             =   6945
      Width           =   615
   End
   Begin VB.CommandButton btnAlterar 
      Height          =   615
      Left            =   6863
      Picture         =   "UsuariosFomLista.frx":0873
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Alterar dados de usuário"
      Top             =   6945
      Width           =   615
   End
   Begin VB.CommandButton btnLocalizar 
      Height          =   615
      Left            =   3173
      Picture         =   "UsuariosFomLista.frx":0975
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Pesquisa registro"
      Top             =   6945
      Width           =   615
   End
   Begin VB.TextBox edProcura 
      Height          =   285
      Left            =   2400
      TabIndex        =   0
      Text            =   "1"
      Top             =   7185
      Width           =   735
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   345
      Left            =   8730
      Top             =   7260
      Visible         =   0   'False
      Width           =   1905
      _ExtentX        =   3360
      _ExtentY        =   609
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin VB.Label Label1 
      Caption         =   "Registro"
      Height          =   255
      Left            =   1635
      TabIndex        =   1
      Top             =   7200
      Width           =   795
   End
End
Attribute VB_Name = "frmUsuariosFomLista"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Tratamento de erros
'On Error GoTo Errado
'
'
'Exit_SemErro:
'    Exit Sub
'Errado:
'    MsgBox Err.Description
'    Resume Exit_SemErro

Private Sub btnAlterar_Click()
On Error GoTo Errado

    strFomOperacao = "Alterar"
    frmUsusarioFomVisual.Show vbModal, Me


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
End Sub

Private Sub btnexcluir_Click()
On Error GoTo Errado

        If MsgBox("Você deseja realmente excluir o login " & Adodc1.Recordset!login & "?" & vbCrLf & _
        "Esta ação não poderá ser desfeita posteriormente.", vbYesNo, "Atenção!") = vbYes Then
            Adodc1.Recordset.Delete 1
        End If

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnLocalizar_Click()
On Error GoTo Err_btnLocalizarReg_Click
    Dim cPesq As String
    
    If IsNull(edProcura) Then
        MsgBox "Desculpe-me, mas você não digitou o número do Registro p/ eu procurar"
        edProcura.SetFocus
    Else
        If edProcura.Text < 1000 Then
            cPesq = "g00" & edProcura.Text
        Else
            cPesq = "g0" & edProcura.Text
        End If
        
        Adodc1.Recordset.Find "login ='" & cPesq & "'", , , 1
        DataGrid1.SelBookmarks.Add Adodc1.Recordset.Bookmark
        
        If Adodc1.Recordset.EOF Then
            MsgBox "Desculpe-me, mas não pude localizar o Registro " & edProcura.Text
            
            Adodc1.Recordset.MoveFirst
        End If
    End If
Exit_btnLocalizarReg_Click:
    Exit Sub

Err_btnLocalizarReg_Click:
    MsgBox Err.Description
    Resume Exit_btnLocalizarReg_Click

End Sub

Private Sub btnNovoReg_Click()
On Error GoTo Errado

    strFomOperacao = "Incluir"
    frmUsusarioFomVisual.Show vbModal, Me

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
End Sub

Private Sub btnPrimeiroReg_Click()
On Error GoTo Errado

    Adodc1.Recordset.MoveFirst
    btnAvancaReg.Enabled = True
    btnVoltaReg.Enabled = False

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub btnVoltaReg_Click()
On Error GoTo Errado
    If Adodc1.Recordset.AbsolutePosition <> 1 Then
        Adodc1.Recordset.MovePrevious
        btnAvancaReg.Enabled = True
    Else
        btnVoltaReg.Enabled = False
    End If

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnAvancaReg_Click()
On Error GoTo Errado
    If Adodc1.Recordset.AbsolutePosition <> Adodc1.Recordset.RecordCount Then
        Adodc1.Recordset.MoveNext
        btnVoltaReg.Enabled = True
    Else
        btnAvancaReg.Enabled = False
    End If

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnUltimoReg_Click()
On Error GoTo Errado
    Adodc1.Recordset.MoveLast
    btnAvancaReg.Enabled = False
    btnVoltaReg.Enabled = True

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
Private Sub DataGrid1_Click()
On Error GoTo Errado
    'Tentei verificar a posição do registro, mas os eventos não respondem de forma
    'satisfatória, por isso controlo nos botões
    btnAvancaReg.Enabled = True
    btnVoltaReg.Enabled = True

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub DataGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    On Error GoTo Err_DataGrid1_RowColChange
    
    edProcura.Text = Val(Mid(DataGrid1.Columns(2), 2, 5))
    
Exit_DataGrid1_RowColChange:
    Exit Sub

Err_DataGrid1_RowColChange:
    Resume Exit_DataGrid1_RowColChange
    
End Sub

Private Sub edProcura_KeyPress(KeyAscii As Integer)
On Error GoTo Errado
    Select Case KeyAscii
        Case vbKeyReturn
            btnLocalizar_Click
    End Select

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub Form_Load()
On Error GoTo Errado

    Adodc1.ConnectionString = strConnectFom

    Select Case strTipoLista
    Case Is = "UsuariosOs"
        Me.Caption = "Usuários - OS"
        Adodc1.RecordSource = "select id_usuario as id, nome_usuario as nome, login_usuario as login, email_usuario as email, senha_usuario as senha from TAB_USUARIOS order by nome_usuario"
        Adodc1.Refresh
    Case Is = "UsuariosFacp"
        Me.Caption = "Usuários - FACP"
        Adodc1.RecordSource = "select id_usuario_facp as id, nome_usuario_facp as nome, login_usuario_facp as login, senha_usuario_facp as senha, email_usuario_facp as email from TAB_USUARIOS_FACP order by nome_usuario_facp"
        Adodc1.Refresh
    
    End Select
    
    edProcura.Text = Val(Mid(DataGrid1.Columns(2), 2, 5))

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
