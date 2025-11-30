VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form frmUsuario 
   Caption         =   "Dados do usuário"
   ClientHeight    =   2775
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6660
   Icon            =   "Usuario.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2775
   ScaleWidth      =   6660
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnOk 
      Height          =   600
      Left            =   2655
      Picture         =   "Usuario.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   12
      ToolTipText     =   "Sai salvando"
      Top             =   2160
      Visible         =   0   'False
      Width           =   600
   End
   Begin VB.CommandButton btnAlterar 
      Height          =   600
      Left            =   2760
      Picture         =   "Usuario.frx":09CC
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Altera registro"
      Top             =   2160
      Width           =   600
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   240
      Top             =   2280
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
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
   Begin VB.CommandButton btnSair 
      Height          =   600
      Left            =   3330
      Picture         =   "Usuario.frx":0ACE
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Sair"
      Top             =   2160
      Width           =   600
   End
   Begin VB.TextBox txtRamal 
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      DataField       =   "ramal"
      DataSource      =   "Adodc1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   1680
      Locked          =   -1  'True
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   1680
      Width           =   2055
   End
   Begin VB.TextBox txtTelefone 
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      DataField       =   "telefone"
      DataSource      =   "Adodc1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   1680
      Locked          =   -1  'True
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   1320
      Width           =   2055
   End
   Begin VB.TextBox txtNivel 
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      DataField       =   "nivel"
      DataSource      =   "Adodc1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   1680
      Locked          =   -1  'True
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   960
      Width           =   2055
   End
   Begin VB.TextBox txtNome 
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      DataField       =   "nome"
      DataSource      =   "Adodc1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   1680
      Locked          =   -1  'True
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   600
      Width           =   4815
   End
   Begin VB.TextBox txtRegistro 
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      DataField       =   "registro"
      DataSource      =   "Adodc1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   1680
      Locked          =   -1  'True
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   240
      Width           =   2055
   End
   Begin VB.Label Label9 
      Caption         =   "Ramal"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   120
      TabIndex        =   10
      Top             =   1680
      Width           =   1095
   End
   Begin VB.Label Label7 
      Caption         =   "Telefone"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   120
      TabIndex        =   9
      Top             =   1320
      Width           =   1095
   End
   Begin VB.Label Label5 
      Caption         =   "Nivel de acesso"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   120
      TabIndex        =   8
      Top             =   960
      Width           =   1455
   End
   Begin VB.Label Label3 
      Caption         =   "Nome"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   120
      TabIndex        =   7
      Top             =   600
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "Registro"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   1095
   End
End
Attribute VB_Name = "frmUsuario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnAlterar_Click()
On Error GoTo Errado

    btnOk.Visible = True
    btnAlterar.Visible = False
    txtRegistro.Locked = False
    txtNome.Locked = False
    txtTelefone.Locked = False
    txtRamal.Locked = False
    txtRegistro.BackColor = vbWhite
    txtNome.BackColor = vbWhite
    txtTelefone.BackColor = vbWhite
    txtRamal.BackColor = vbWhite

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
End Sub

Private Sub btnOk_Click()
On Error GoTo Errado


    If MsgBox("Deseja realmente salvar as alterações?", vbDefaultButton2 + vbYesNo, "Pergunta") = vbYes Then
        Adodc1.Recordset.UpdateBatch adAffectCurrent
        MsgBox "Registro alterado com sucesso."
        Unload Me
    Else
        Exit Sub
    End If

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnSair_Click()
On Error GoTo Errado
    
    If Not (btnOk.Visible) Then
        Unload Me
    Else
        If MsgBox("Deseja realmente sair sem salvar as alterações?", vbDefaultButton2 + vbYesNo, "Pergunta") = vbYes Then
            Adodc1.Recordset.CancelBatch adAffectCurrent
            Unload Me
        Else
            Exit Sub
        End If
    End If
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub Form_Load()
On Error GoTo Errado
Dim SqlSaida As String

    If cUsuarioExterno Then
        SqlSaida = "select * from UsuariosExternos"
        SqlSaida = SqlSaida & " Where UsuariosExternos.Senha = '" & cSenha & "'"
        SqlSaida = SqlSaida & " and UsuariosExternos.registro =" & cReg
    Else
        SqlSaida = "select * from pessoal"
        SqlSaida = SqlSaida & " Where pessoal.Senha = '" & cSenha & "'"
        SqlSaida = SqlSaida & " and pessoal.registro =" & cReg
    End If
    
    Adodc1.ConnectionString = cStringConnect
    Adodc1.RecordSource = SqlSaida
    Adodc1.Refresh

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
End Sub
