VERSION 5.00
Begin VB.Form frmParametrosGrafico 
   Caption         =   "Parametros para elaboração de gráficos."
   ClientHeight    =   2250
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7110
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2250
   ScaleWidth      =   7110
   StartUpPosition =   2  'CenterScreen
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
      Height          =   375
      Left            =   2475
      TabIndex        =   2
      Top             =   1500
      Width           =   975
   End
   Begin VB.ComboBox cboTipoManutencao 
      Height          =   315
      ItemData        =   "ParametrosGrafico.frx":0000
      Left            =   4320
      List            =   "ParametrosGrafico.frx":000D
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   360
      Width           =   2655
   End
   Begin VB.CommandButton btnVoltar 
      Caption         =   "Voltar"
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
      Left            =   3675
      TabIndex        =   0
      Top             =   1500
      Width           =   975
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Passo 1 - Escolha tipo de manutenção desejado. ------------>"
      Height          =   195
      Left            =   120
      TabIndex        =   4
      Top             =   420
      Width           =   4140
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Passo 2 - Click em ""OK"" para visualizar os indices ou em ""Voltar"" para retornar ao menu principal."
      Height          =   195
      Left            =   120
      TabIndex        =   3
      Top             =   1020
      Width           =   6885
   End
End
Attribute VB_Name = "frmParametrosGrafico"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnVoltar_Click()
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
    
    Select Case cboTipoManutencao
        Case Is = ""
            MsgBox "Voce não escolheu o tipo de manutenção."
            cboTipoManutencao.SetFocus
            SendKeys "{f4}"
            Exit Sub
        Case Is = "CORRETIVAS"
            strCondicaoManutencao = "([MANUTENÇÃO]<> 'PREVENTIVA' AND [MANUTENÇÃO]<> 'PLANEJADAS') "
        Case Is = "PREVENTIVAS"
            strCondicaoManutencao = "([MANUTENÇÃO]= 'PREVENTIVA') "
        Case Is = "PLANEJADAS"
            strCondicaoManutencao = "([MANUTENÇÃO]= 'PLANEJADAS') "
    End Select
    
    strTipoManutencao = cboTipoManutencao
    frmAguardeGrafCem.lblTipoManutencao.Caption = strTipoManutencao
    frmAguardeGrafCem.Show vbModal, Me


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub Form_Load()
On Error GoTo Errado


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
End Sub


