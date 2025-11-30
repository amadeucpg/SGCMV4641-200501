VERSION 5.00
Begin VB.Form frmAlterarSenha 
   Caption         =   "Alterar senha"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   Icon            =   "AlterarSenha.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   3195
   ScaleWidth      =   4680
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnSair 
      Height          =   615
      Left            =   2340
      Picture         =   "AlterarSenha.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   9
      Tag             =   "5"
      ToolTipText     =   "Cancela"
      Top             =   2520
      Width           =   615
   End
   Begin VB.CommandButton btnOk 
      Enabled         =   0   'False
      Height          =   615
      Left            =   1725
      Picture         =   "AlterarSenha.frx":09CC
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Ok"
      Top             =   2520
      Width           =   615
   End
   Begin VB.TextBox txtConfirmaSenha 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      IMEMode         =   3  'DISABLE
      Left            =   1800
      PasswordChar    =   "*"
      TabIndex        =   6
      Top             =   2040
      Width           =   2295
   End
   Begin VB.TextBox txtNovaSenha 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      IMEMode         =   3  'DISABLE
      Left            =   1800
      PasswordChar    =   "*"
      TabIndex        =   4
      Top             =   1440
      Width           =   2295
   End
   Begin VB.TextBox txtSenhaAtual 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      IMEMode         =   3  'DISABLE
      Left            =   1800
      PasswordChar    =   "*"
      TabIndex        =   2
      Top             =   960
      Width           =   2295
   End
   Begin VB.Label lblConfirmaSenha 
      Caption         =   "Repita a nova senha"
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
      Left            =   120
      TabIndex        =   7
      Top             =   1920
      Width           =   1215
   End
   Begin VB.Label lblNovaSenha 
      Caption         =   "Nova senha"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   1440
      Width           =   1215
   End
   Begin VB.Label lblSenhaAtual 
      Caption         =   "Senha atual"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   960
      Width           =   1215
   End
   Begin VB.Label Label2 
      Caption         =   "Usuário"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   1215
   End
   Begin VB.Label lblUsuario 
      AutoSize        =   -1  'True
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
      Top             =   480
      Width           =   75
   End
End
Attribute VB_Name = "frmAlterarSenha"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnOk_Click()
On Error GoTo Errado

Dim rst As New ADODB.Recordset
Dim msg As String

    msg = "Voce não preencheu o campo "
    If txtSenhaAtual = "" Then
        MsgBox msg & lblSenhaAtual.Caption
        txtSenhaAtual.SetFocus
        Exit Sub
    End If
    If txtNovaSenha = "" Then
        MsgBox msg & lblNovaSenha.Caption
        txtNovaSenha.SetFocus
        Exit Sub
    End If
    If txtConfirmaSenha = "" Then
        MsgBox msg & lblConfirmaSenha.Caption
        txtConfirmaSenha.SetFocus
        Exit Sub
    End If
    If txtSenhaAtual <> cSenha Then
        MsgBox "A senha digitada não confere com sua senha atual."
        txtSenhaAtual.SetFocus
        Exit Sub
    End If
    If txtNovaSenha <> txtConfirmaSenha Then
        MsgBox "A nova senha digitada não confere com a senha digitada" & vbCrLf & _
                "no campo de confirmação da nova senha."
        txtConfirmaSenha.SetFocus
        Exit Sub
    End If
    
    With rst
        .CursorLocation = adUseClient
        .Open "select * from pessoal where registro=" & Val(RegUsusario) & " and senha='" & cSenha & "'", cnn, adOpenKeyset, adLockOptimistic
        !senha = txtNovaSenha
        .Update
        .Close
        
        .Open "select * from UsuariosExternos where registro=" & Val(RegUsusario) & " and senha='" & cSenha & "'", cnn, adOpenKeyset, adLockOptimistic
        If .RecordCount > 0 Then
        !senha = txtNovaSenha
        .Update
        End If
        .Close
       
    End With
    
    MsgBox "Senha alterada com sucesso."
    cSenha = txtNovaSenha
    Unload Me

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
End Sub

Private Sub btnSair_Click()
On Error GoTo Errado

    If btnOk.Enabled Then
        If MsgBox("Deseja realmente sair sem alterar a senha?", vbYesNo + vbDefaultButton2, "Pergunta") = vbNo Then
            Exit Sub
        Else
            Unload Me
        End If
    End If
    
    Unload Me

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
On Error GoTo Errado

    btnOk.Enabled = True

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Form_Load()
On Error GoTo Errado

    lblUsuario = cNomeUsuario

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
