VERSION 5.00
Begin VB.Form frmRecusaPedido 
   Caption         =   "Formulário para Recusa de Pedido de Serviço"
   ClientHeight    =   3570
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8775
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   3570
   ScaleWidth      =   8775
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtMotivo 
      Height          =   2175
      Left            =   120
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   2
      Top             =   720
      Width           =   8535
   End
   Begin VB.CommandButton btnCancelar 
      Caption         =   "Cancelar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   4560
      TabIndex        =   1
      Top             =   3000
      Width           =   975
   End
   Begin VB.CommandButton btnOk 
      Caption         =   "OK"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   3240
      TabIndex        =   0
      Top             =   3000
      Width           =   1095
   End
   Begin VB.Label lblResposavel 
      AutoSize        =   -1  'True
      Caption         =   "Responsável pela recusa:-"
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
      Left            =   120
      TabIndex        =   4
      Top             =   120
      Width           =   2820
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Motivo da recusa."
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
      Left            =   120
      TabIndex        =   3
      Top             =   480
      Width           =   1860
   End
End
Attribute VB_Name = "frmRecusaPedido"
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

Private Sub btnCancelar_Click()
On Error GoTo Errado

    Unload Me


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnOk_Click()
On Error GoTo Errado
Dim rstRecusa As New ADODB.Recordset

    If (txtMotivo = "") Or (Len(Trim(txtMotivo)) < 10) Then
        MsgBox "Escreva um motivo válido."
        txtMotivo.BackColor = vbYellow
        Exit Sub
    End If
    
    If MsgBox("Deseja realmente recusar este pedido?", vbYesNo) = vbYes Then
    
        With rstRecusa
            .Open "select * from RecusaPedido", cnn, adOpenKeyset, adLockOptimistic
            .AddNew
            !DATA = Date
            !PedidoRecusado = rstPedidos!pedido
            !DeptoSolicitanteRec = rstPedidos!DEPTOSOLICITANTE
            !Motivo = Trim(txtMotivo.Text)
            !NOME = cNomeUsuario
            .Update
            .Close
        End With
        'envia mensagem pelo banco de dados
        With rstMensagem
            .Open "select * from Mensagens", cnn, adOpenKeyset, adLockOptimistic
            
            strMensagem = "O pedido de serviço nº " & rstPedidos!pedido & " foi analizado criticamente e sua execução foi considerada inviável" & _
                        " pelo motivo: " & UCase(Trim(txtMotivo.Text))
            .AddNew
            !DATA = Date
            !de = cNomeUsuario
            !De_Reg = RegUsusario
            !para = rstPedidos!LiberadoPor
            !Assunto = "Recusa de pedido de serviço"
            !Mensagem = strMensagem
            !Lida = False
            !pedido = rstPedidos!pedido
            .UpdateBatch adAffectCurrent
            .Close
        End With

        
        rstPedidos!recusado = True
        rstPedidos.UpdateBatch adAffectCurrent
        
        If MsgBox("Pedido recusado com sucesso." & vbCrLf & "O solicitante será avisado por mensagem através do SGCM." & vbCrLf & _
                "Deseja tambem enviar e-mail?", vbYesNo) = vbYes Then
            ShellExecute hwnd, "open", "mailto:" & rstPedidos!LiberadoPor & "?subject=Recusa de Pedido&body=" & UCase(Trim(txtMotivo.Text)), vbNullString, vbNullString, 5
        End If
        
        Unload Me
        
    End If


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
    
End Sub

Private Sub Form_Load()
On Error GoTo Errado

    lblResposavel.Caption = lblResposavel.Caption & " " & cNomeUsuario


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
