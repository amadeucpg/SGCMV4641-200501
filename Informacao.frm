VERSION 5.00
Begin VB.Form frmInformacao 
   Caption         =   "Informações sobre ODS"
   ClientHeight    =   5205
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8895
   Icon            =   "Informacao.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5205
   ScaleWidth      =   8895
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtOds 
      Alignment       =   2  'Center
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      DataField       =   "ODS"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   6840
      Locked          =   -1  'True
      TabIndex        =   6
      Text            =   "txt"
      Top             =   4560
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.TextBox txtResponsavel 
      Alignment       =   2  'Center
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      DataField       =   "RESP_PN"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   2640
      Locked          =   -1  'True
      TabIndex        =   5
      Text            =   "txt"
      Top             =   120
      Width           =   6135
   End
   Begin VB.CommandButton btnCancelar 
      Caption         =   "Cancelar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   4800
      TabIndex        =   4
      Top             =   4560
      Width           =   1335
   End
   Begin VB.CommandButton btnSalvar 
      Caption         =   "Salvar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   2760
      TabIndex        =   3
      Top             =   4560
      Width           =   1335
   End
   Begin VB.TextBox txtData 
      Alignment       =   2  'Center
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      DataField       =   "CONCLUIDO"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   840
      Locked          =   -1  'True
      TabIndex        =   2
      Text            =   "txt"
      Top             =   120
      Width           =   1575
   End
   Begin VB.TextBox txtInformacao 
      DataField       =   "DESCR_DIARIO"
      Height          =   3615
      Left            =   120
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   0
      Top             =   720
      Width           =   8775
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Data:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   720
   End
End
Attribute VB_Name = "frmInformacao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnCancelar_Click()
On Error GoTo Errado

    If rstInformacao.State = adStateOpen Then rstInformacao.CancelUpdate
    Unload Me


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnSalvar_Click()
On Error GoTo Errado

    If strOperacaoInformacao = "Alterar" Then
        If txtInformacao = "" Then
            MsgBox "Não é permitido incluir informações em branco"
            txtInformacao.BackColor = vbYellow
            txtInformacao.SetFocus
            Exit Sub
        Else
            txtInformacao.BackColor = vbWhite
        End If
        
        rstInformacao.UpdateBatch adAffectCurrent
        Unload Me
        
    ElseIf strOperacaoInformacao = "Incluir" Then
        If txtInformacao = "" Then
            MsgBox "Não é permitido incluir informações em branco"
            txtInformacao.BackColor = vbYellow
            txtInformacao.SetFocus
            Exit Sub
        Else
            txtInformacao.BackColor = vbWhite
        End If
        With rstInformacao
            .Open "ODS_Diario", cnn, adOpenKeyset, adLockOptimistic
            .AddNew
            !CONCLUIDO = txtData.Text
            !ODS = txtOds.Text
            !RESP_PN = txtResponsavel.Text
            !DESCR_DIARIO = txtInformacao.Text
            .Update
            .Close
        End With
        MsgBox "Informação salva com sucesso."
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

    Select Case strOperacaoInformacao
    
        Case Is = "Incluir"
            btnSalvar.Visible = True
            btnCancelar.Caption = "Cancelar"
            txtInformacao.Locked = False
            txtOds.Text = frmOdsVisual.Cod
            txtResponsavel.Text = cNomeUsuario
            txtData.Text = Date
            
        Case Is = "Visualizar"
            txtInformacao.Locked = True
            btnCancelar.Caption = "Sair"
            btnSalvar.Visible = False
            Set txtOds.DataSource = rstInformacao
            Set txtData.DataSource = rstInformacao
            Set txtResponsavel.DataSource = rstInformacao
            Set txtInformacao.DataSource = rstInformacao
            
        Case Is = "Alterar"
            txtInformacao.Locked = False
            btnCancelar.Caption = "Cancelar"
            btnSalvar.Visible = True
            Set txtOds.DataSource = rstInformacao
            Set txtData.DataSource = rstInformacao
            Set txtResponsavel.DataSource = rstInformacao
            Set txtInformacao.DataSource = rstInformacao
       
    End Select

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
On Error GoTo Errado

    If rstInformacao.State = adStateOpen Then rstInformacao.Close


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
