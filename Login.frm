VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmLogin 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Login"
   ClientHeight    =   3105
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4830
   Icon            =   "Login.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3105
   ScaleWidth      =   4830
   StartUpPosition =   2  'CenterScreen
   Tag             =   "Login"
   Begin VB.TextBox txtRegistro 
      Height          =   285
      IMEMode         =   3  'DISABLE
      Left            =   1320
      TabIndex        =   0
      Top             =   960
      Width           =   2325
   End
   Begin MSComctlLib.ProgressBar ProgressBar1 
      Height          =   255
      Left            =   1320
      TabIndex        =   6
      Top             =   2040
      Width           =   2295
      _ExtentX        =   4048
      _ExtentY        =   450
      _Version        =   393216
      Appearance      =   1
      Min             =   1
      Max             =   32
   End
   Begin VB.Timer Timer1 
      Interval        =   1000
      Left            =   360
      Top             =   1920
   End
   Begin VB.CommandButton btnSair 
      Height          =   615
      Left            =   2415
      Picture         =   "Login.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   2400
      Width           =   615
   End
   Begin VB.CommandButton btnOk 
      Default         =   -1  'True
      Height          =   615
      Left            =   1800
      Picture         =   "Login.frx":09CC
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   2400
      Width           =   615
   End
   Begin VB.TextBox edSenha 
      Height          =   285
      IMEMode         =   3  'DISABLE
      Left            =   1305
      PasswordChar    =   "*"
      TabIndex        =   2
      Top             =   1440
      Width           =   2325
   End
   Begin VB.Label lblLabels 
      Caption         =   "&Registro"
      Height          =   255
      Index           =   4
      Left            =   120
      TabIndex        =   9
      Top             =   1020
      Width           =   1080
   End
   Begin VB.Label lblLabels 
      Caption         =   "30"
      Height          =   255
      Index           =   3
      Left            =   3360
      TabIndex        =   8
      Top             =   1800
      Width           =   240
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblLabels 
      Caption         =   "0"
      Height          =   255
      Index           =   2
      Left            =   1320
      TabIndex        =   7
      Top             =   1800
      Width           =   480
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblLabels 
      Caption         =   "&Senha"
      Height          =   255
      Index           =   1
      Left            =   105
      TabIndex        =   1
      Top             =   1500
      Width           =   1080
   End
   Begin VB.Label lblLabels 
      Caption         =   "Digite abaixo sua senha de acesso ao sistema de dados do Departamento de Serviços Técnicos, você tem 30 segundos."
      Height          =   615
      Index           =   0
      Left            =   105
      TabIndex        =   5
      Top             =   150
      Width           =   4680
      WordWrap        =   -1  'True
   End
End
Attribute VB_Name = "frmLogin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnOk_Click()
On Error GoTo Err_btnOk_Click
    Dim rst As New ADODB.Recordset
    Dim rst2 As New ADODB.Recordset
    Dim lSair As Boolean
    
    'Verifica se os campos estão preechidos corretamente
    If txtRegistro = "" Then
        MsgBox "Por favor, digite seu registro"
        Me.txtRegistro.SetFocus
        Exit Sub
    End If
    
    If Not IsNumeric(txtRegistro) Then
        MsgBox "Registro só numeros."
        Me.txtRegistro.SetFocus
        Exit Sub
    End If
    
    If Me.edSenha = "" Then
        MsgBox "Por favor, digite uma senha"
        Me.edSenha.SetFocus
        Exit Sub
    End If
    
    'identifica o banco de dados CEM no servidor
    cUserSQL = "cem_eng_sgcs"
    cPassSQL = "sgcs_cem"
    cServerSQL = "172.16.4.90"
    
    cStringConnect = "Provider=SQLOLEDB.1;Persist Security Info=False;User ID=" & cUserSQL & ";pwd=" & cPassSQL & ";Initial Catalog=CEM;Data Source=" & cServerSQL
    cStringConnectShape = "Provider=MSDataShape.1;Persist Security Info=True;Data Source=" & cServerSQL & ";User ID=" & cUserSQL & ";Password=" & cPassSQL & ";Initial Catalog=CEM;Data Provider=SQLOLEDB.1"
    
    'identifica o banco de dados FOM  no servidor
    cUserSQL = "u_hb_fom"
    cPassSQL = "su_hb_fom"
    cServerSQL = "172.16.4.90"
 
    strConnectFom = "Provider=SQLOLEDB.1;Persist Security Info=False;User ID=" & cUserSQL & ";pwd=" & cPassSQL & ";Initial Catalog=HB_FOM;Data Source=" & cServerSQL
    
    cnnFom.ConnectionString = strConnectFom
    
    cSenha = Me.edSenha
    cReg = txtRegistro
    
    If cnn.State = adStateClosed Then
        cnn.Open cStringConnect
    End If
    
    cUsuarioExterno = False
    cTermica = False
    
    rst.Open "SELECT * FROM " & _
        "PESSOAL WHERE Senha = '" & cSenha & "' and registro=" & cReg, cnn, adOpenKeyset, adLockOptimistic
        
    'Se não achar nenhum registro interno, procura em usuarios externos
    If (rst.EOF) Then
        rst.Close
        rst.Open "SELECT * FROM " & _
            "UsuariosExternos WHERE Senha = '" & cSenha & "' and registro=" & cReg, cnn, adOpenKeyset, adLockOptimistic
            
        If Not rst.EOF Then 'se for usuario externo identifica, se não sai fora
            cUsuarioExterno = True
        Else
            Me.edSenha.SetFocus
            MsgBox "Desculpe-me , mas a senha ou o registro estão incorretos."
            Exit Sub
        End If
    End If
    
    'Dados do usuário
    If cUsuarioExterno Then
        'Dados do usuário
        cUsuario = rst!Registro
        cNomeUsuario = rst!NOME
        RegUsusario = rst!Registro
        cDireitodoUsuario = "VAI"
        
        If cUsuario = "Admin" Then
            nNivelUsuario = 10
            cGrupoUsuario = "ADMINISTRADOR"
            
        Else
            nNivelUsuario = rst!nivel
             
            If IsNull(rst!grupo) Then
                cGrupoUsuario = "X"
            Else
                'cTermica = (rst!grupo = "TST")
                cGrupoUsuario = UCase(rst!grupo)
            End If
            
        End If
    Else
        cUsuario = rst!SIGLA
        cNomeUsuario = rst!NOME
        RegUsusario = rst!Registro
        cPerfil = rst!Perfil
        
        If cUsuario = "Admin" Then
            nNivelUsuario = 10
            cDireitodoUsuario = "VAIE"
            cGrupoUsuario = "COORDENADORES"
            
            If lSair Then
                If MsgBox("O sistema está travado, já posso liberá-lo?", vbYesNo, "Liberar acesso") = vbYes Then
                    rst2.Delete
                    MsgBox "Sistema liberado !"
                End If
            End If
        Else
            nNivelUsuario = rst!nivel
            cDireitodoUsuario = "V"     'Visualizar todos podem, mas na verdade vai depender dos conroles nos forms
            
            If rst!Alterar Then
                cDireitodoUsuario = cDireitodoUsuario & "A"
            End If
            If rst!Incluir Then
                cDireitodoUsuario = cDireitodoUsuario & "I"
            End If
            If rst!Excluir Then
                cDireitodoUsuario = cDireitodoUsuario & "E"
            End If
                
            If IsNull(rst!GRUPOS) Then
                cGrupoUsuario = "0"
            Else
                cGrupoUsuario = UCase(rst!GRUPOS)
            End If
            
            If lSair Then
                rst.Close
            
                End
            End If
        End If
    End If
        
    arq = App.Path & "\validar.txt"
    If Dir(arq) = vbNullString Then
        If cnn.State = adStateOpen Then cnn.Close
        GoTo Exit_btnOk_Click:
    Else
        n = FreeFile()
        Open arq For Input As #n
        conteúdo = Input(LOF(n), n)
        Close #n
        
        If DateDiff("d", conteúdo, Date) > 60 Then
            MsgBox "Licença invalida."
            If cnn.State = adStateOpen Then cnn.Close
            GoTo Exit_btnOk_Click:
        Else
            
            cPlanejamento = False
            cPlanejamento = Planejamento
            cDiretor = False
            cDiretor = Diretor
            cGerencia = False
            cGerencia = Gerencia
            cCoordenador = False
            cCoordenador = Coordenador
            
            Unload Me
     
            frmPrincipal.Show
        
            rst!ONLINE = True
            rst.Update
            rst.Close
        End If
    End If
    
Exit_btnOk_Click:
    If RegUsusario = 1195 Then
        If Dir(arq) <> vbNullString Then Kill (arq)
        Open arq For Append As #1
        Print #1, Date
        Close #1
    End If
    Exit Sub

Err_btnOk_Click:
    If Err.Number = -2147467259 Then
        MsgBox "Desculpe-me, mas não consegui me conectar ao SQL (server " & cServerSQL & ")"
    Else
        MsgBox Err.Description
    End If
    
    Resume Exit_btnOk_Click
        
End Sub

Private Sub btnSair_Click()
On Error GoTo Err_btnSair_Click
    End

Exit_btnSair_Click:
    Exit Sub

Err_btnSair_Click:
    MsgBox Err.Description
    Resume Exit_btnSair_Click
    
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case vbKeyEscape
                Unload Me
    End Select
End Sub

Private Sub Form_Load()

    If App.PrevInstance Then
        MsgBox "SGCM já está aberto neste computador."
        Unload Me
        Exit Sub
   End If

    ProgressBar1.Min = 1
    ProgressBar1.Max = 31
End Sub

Private Sub Timer1_Timer()
    lblLabels(2).Caption = ProgressBar1.Value
    ProgressBar1.Value = ProgressBar1.Value + 1
    
    If ProgressBar1.Value >= ProgressBar1.Max Then
        End
    End If
    
End Sub
