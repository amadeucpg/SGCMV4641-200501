VERSION 5.00
Begin VB.Form frmUsusarioFomVisual 
   Caption         =   "Usuário do Sistema do FOM"
   ClientHeight    =   1485
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   9360
   Icon            =   "UsusarioFomVisual.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   1485
   ScaleWidth      =   9360
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnRestauraSenha 
      Caption         =   "Restaurar Senha"
      Height          =   495
      Left            =   2520
      TabIndex        =   9
      Top             =   840
      Width           =   1455
   End
   Begin VB.TextBox txtId 
      Height          =   375
      Left            =   240
      Locked          =   -1  'True
      TabIndex        =   8
      Top             =   840
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.CommandButton btnSair 
      Height          =   495
      Left            =   4733
      Picture         =   "UsusarioFomVisual.frx":1CCA
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Cancela"
      Top             =   840
      Width           =   495
   End
   Begin VB.CommandButton btnOk 
      Height          =   495
      Left            =   4133
      Picture         =   "UsusarioFomVisual.frx":1DCC
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Sai salvando"
      Top             =   840
      Width           =   495
   End
   Begin VB.TextBox txtEmail 
      Height          =   285
      Left            =   5160
      TabIndex        =   2
      Top             =   360
      Width           =   4095
   End
   Begin VB.TextBox txtNome 
      Height          =   285
      Left            =   960
      TabIndex        =   1
      Top             =   360
      Width           =   4095
   End
   Begin VB.TextBox txtRegistro 
      Height          =   285
      Left            =   120
      TabIndex        =   0
      Top             =   360
      Width           =   735
   End
   Begin VB.Label Label2 
      Caption         =   "E-Mail do Usuário"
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
      Left            =   5160
      TabIndex        =   5
      Top             =   120
      Width           =   1575
   End
   Begin VB.Label Label1 
      Caption         =   "Nome do Usuário"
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
      Left            =   960
      TabIndex        =   4
      Top             =   120
      Width           =   1575
   End
   Begin VB.Label lblRegistro 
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
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   1095
   End
End
Attribute VB_Name = "frmUsusarioFomVisual"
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

Private Sub btnOk_Click()
On Error GoTo Errado
Dim rst As New ADODB.Recordset
Dim strLogin As String
Dim intSequencial As Integer
        'tratar o campo registro
        If txtRegistro = "" Then 'não pode ser em branco
            txtRegistro.BackColor = vbYellow
            MsgBox "O campo registro não pode ficar em branco."
            Exit Sub
        ElseIf Not IsNumeric(txtRegistro) Then 'tem que ser numerico
            txtRegistro.BackColor = vbYellow
            MsgBox "Campo registro tem que ser numero."
            Exit Sub
        Else
            txtRegistro.BackColor = vbWhite
        End If
        'trata o campo nome
        If txtNome = "" Then 'não pode ser em branco
            txtNome.BackColor = vbYellow
            MsgBox "O campo nome não pode ficar em branco."
            Exit Sub
        Else
            txtNome.BackColor = vbWhite
        End If
        
        If strFomOperacao = "Alterar" Then
            With frmUsuariosFomLista.Adodc1.Recordset
                !NOME = txtNome.Text
                !Email = txtEmail.Text
                .UpdateBatch adAffectCurrent
                .Requery
                .Find "id =" & txtId
            End With
        End If
        
        If strFomOperacao = "Incluir" Then
            If txtRegistro <= 999 Then strLogin = "g00" & txtRegistro Else strLogin = "g0" & txtRegistro
            If cnnFom.State = adStateClosed Then cnnFom.Open
            rst.Open "select * from TAB_USUARIOS where login_usuario='" & strLogin & "'", cnnFom, adOpenStatic, adLockReadOnly
            If rst.RecordCount > 0 Then
                MsgBox "Este registro já existe na lista de usuários."
                Exit Sub
            End If
            
            rst.Close
            rst.Open "select max(id_usuario) from TAB_USUARIOS"
            intSequencial = rst(0)
            rst.Close
            
            With frmUsuariosFomLista.Adodc1.Recordset
                .AddNew
                !ID = intSequencial + 1
                !login = strLogin
                !NOME = txtNome
                !Email = txtEmail
                .UpdateBatch adAffectCurrent
                .Requery
                .MoveLast
            End With
        End If
        
        Unload Me
        
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
        
        
End Sub

Private Sub btnRestauraSenha_Click()
On Error GoTo Errado
Dim rst As New ADODB.Recordset

    If MsgBox("Deseja realmente restaurar a senha do registro " & txtRegistro & "?", vbYesNo) = vbYes Then
        With frmUsuariosFomLista.Adodc1.Recordset
            !senha = "1234"
            .UpdateBatch
        End With
        MsgBox "A senha do usuário de registro numero " & txtRegistro & " voltou a ser a inicial ""1234"""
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

    If strFomOperacao = "Incluir" Then
        If (txtRegistro = "" And txtNome = "" And txtEmail = "") Then
            Unload Me
        Else
            If MsgBox("Deseja realmente sair sem salvar a inclusão realizada?", vbYesNo) = vbYes Then
                Unload Me
            Else
                Exit Sub
            End If
        End If
    ElseIf strFomOperacao = "Alterar" Then
        If MsgBox("Deseja realmente sair sem salvar as alterações realizadas", vbYesNo) = vbYes Then Unload Me Else Exit Sub
    End If

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Form_Load()
On Error GoTo Errado
    
    If strFomOperacao = "Alterar" Then
        Me.Caption = Me.Caption & " - Modo de Edição"
        txtId = frmUsuariosFomLista.Adodc1.Recordset!ID
        txtRegistro = Val(Mid(frmUsuariosFomLista.Adodc1.Recordset!login, 2, 5))
        txtRegistro.Enabled = False
        txtNome = frmUsuariosFomLista.Adodc1.Recordset!NOME
        If Not IsNull(frmUsuariosFomLista.Adodc1.Recordset!Email) Then txtEmail = frmUsuariosFomLista.Adodc1.Recordset!Email Else txtEmail = ""
    End If

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
End Sub
