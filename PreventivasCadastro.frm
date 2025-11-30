VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmPreventivasCadastro 
   Caption         =   "Cadastro de Preventivas"
   ClientHeight    =   3210
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11100
   LinkTopic       =   "Form1"
   ScaleHeight     =   3210
   ScaleWidth      =   11100
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "Ver Escopo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   9360
      TabIndex        =   26
      Top             =   1680
      Width           =   1215
   End
   Begin VB.TextBox txtNomeEstrutura 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      DataField       =   "ESTRUTURA"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   120
      Locked          =   -1  'True
      TabIndex        =   25
      TabStop         =   0   'False
      Top             =   120
      Width           =   4695
   End
   Begin MSComCtl2.MonthView MonthView1 
      Height          =   2370
      Left            =   5280
      TabIndex        =   24
      Top             =   600
      Visible         =   0   'False
      Width           =   2490
      _ExtentX        =   4392
      _ExtentY        =   4180
      _Version        =   393216
      ForeColor       =   -2147483630
      BackColor       =   -2147483633
      Appearance      =   1
      StartOfWeek     =   61472769
      CurrentDate     =   39854
   End
   Begin VB.CommandButton btnSair 
      Height          =   735
      Left            =   5535
      Picture         =   "PreventivasCadastro.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   23
      ToolTipText     =   "Cancela"
      Top             =   2400
      Width           =   735
   End
   Begin VB.CommandButton btnOk 
      Height          =   735
      Left            =   4800
      Picture         =   "PreventivasCadastro.frx":0102
      Style           =   1  'Graphical
      TabIndex        =   22
      ToolTipText     =   "Sai salvando"
      Top             =   2400
      Width           =   735
   End
   Begin VB.TextBox txtOds 
      DataField       =   "ods"
      Height          =   315
      Left            =   7680
      TabIndex        =   20
      Top             =   1680
      Width           =   1455
   End
   Begin VB.TextBox txtConclusao 
      DataField       =   "conclusao"
      Height          =   315
      Left            =   6000
      TabIndex        =   15
      Top             =   1680
      Width           =   1455
   End
   Begin VB.TextBox txtPrevTermino 
      DataField       =   "PrevisaoTermino"
      Height          =   315
      Left            =   4440
      TabIndex        =   14
      Top             =   1680
      Width           =   1335
   End
   Begin VB.TextBox txtPrevInicio 
      DataField       =   "PrevisaoInicio"
      Height          =   315
      Left            =   2880
      TabIndex        =   13
      Top             =   1680
      Width           =   1335
   End
   Begin VB.TextBox txtDuracao 
      DataField       =   "Duracao"
      Height          =   315
      Left            =   1440
      TabIndex        =   12
      Top             =   1680
      Width           =   1215
   End
   Begin VB.CommandButton btnPesqEquip 
      Caption         =   "..."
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
      Left            =   4979
      TabIndex        =   6
      Top             =   720
      Width           =   495
   End
   Begin VB.TextBox txtCodEquip 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      DataField       =   "CodEquip"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   2909
      Locked          =   -1  'True
      TabIndex        =   5
      TabStop         =   0   'False
      Tag             =   "1"
      Top             =   720
      Width           =   2055
   End
   Begin VB.TextBox txtEquipamento 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      DataField       =   "Equipamento"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   555
      Left            =   5520
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   4
      TabStop         =   0   'False
      Tag             =   "1"
      Top             =   720
      Width           =   5295
   End
   Begin VB.TextBox txtUnidade 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      DataField       =   "unidade"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   1814
      Locked          =   -1  'True
      TabIndex        =   3
      Top             =   720
      Width           =   975
   End
   Begin VB.TextBox txtEstrutura 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      DataField       =   "ESTRUTURA"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   120
      Locked          =   -1  'True
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   720
      Width           =   1095
   End
   Begin VB.CommandButton btnEstrutura 
      Caption         =   "..."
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
      Left            =   1275
      TabIndex        =   1
      Top             =   720
      Width           =   495
   End
   Begin VB.ComboBox cmbNivel 
      DataField       =   "NIVEL"
      Height          =   315
      ItemData        =   "PreventivasCadastro.frx":0204
      Left            =   120
      List            =   "PreventivasCadastro.frx":0211
      TabIndex        =   0
      Top             =   1680
      Width           =   975
   End
   Begin VB.Label Label6 
      Caption         =   "Ods"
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
      Left            =   7680
      TabIndex        =   21
      Top             =   1440
      Width           =   1215
   End
   Begin VB.Label Label5 
      Caption         =   "Conclusão"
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
      Left            =   6000
      TabIndex        =   19
      Top             =   1440
      Width           =   1215
   End
   Begin VB.Label Label4 
      Caption         =   "Prev.Termino"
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
      Left            =   4440
      TabIndex        =   18
      Top             =   1440
      Width           =   1215
   End
   Begin VB.Label Label3 
      Caption         =   "Prev.Inicio"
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
      Left            =   2880
      TabIndex        =   17
      Top             =   1440
      Width           =   1095
   End
   Begin VB.Label Label2 
      Caption         =   "Duração"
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
      Left            =   1440
      TabIndex        =   16
      Top             =   1440
      Width           =   855
   End
   Begin VB.Label Label1 
      Caption         =   "Nivel"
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
      TabIndex        =   11
      Top             =   1440
      Width           =   495
   End
   Begin VB.Label Label9 
      Caption         =   "Cod.Equip."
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
      Left            =   2910
      TabIndex        =   10
      Top             =   480
      Width           =   1335
   End
   Begin VB.Label Label10 
      Caption         =   "Equipamento"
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
      Left            =   5520
      TabIndex        =   9
      Top             =   480
      Width           =   1335
   End
   Begin VB.Label Label11 
      Caption         =   "Unidade"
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
      Left            =   1800
      TabIndex        =   8
      Top             =   480
      Width           =   975
   End
   Begin VB.Label Label12 
      Caption         =   "Estrutura"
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
      TabIndex        =   7
      Top             =   480
      Width           =   1455
   End
End
Attribute VB_Name = "frmPreventivasCadastro"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim strData As String

Private Sub btnEstrutura_Click()
On Error GoTo Errado

    frmPesqEstrutura.Show vbModal, Me


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnOk_Click()
On Error GoTo Errado

    If booInclui Then IncluirPrev
    If booAltera Then AtualizaTabela
    rstPreventivas.Requery
    rstPreventivas.MoveLast
    
    Unload Me


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
    
End Sub

Private Sub btnPesqEquip_Click()
On Error GoTo Errado

    frmPesqEquipamento.Show vbModal, frmPreventivasLista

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

Private Sub Command1_Click()

    frmPreventivasEscopos.Show vbModal, Me

End Sub

Private Sub Form_Load()
On Error GoTo Errado

        If booAltera Then AtualizaFormulario


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Function IncluirPrev()

    With rstPreventivas
        .AddNew
        !estrutura = Trim(txtEstrutura)
        !nomeestrutura = Trim(txtNomeEstrutura)
        !unidade = Trim(txtUnidade)
        !codequip = Trim(txtCodEquip)
        !equipamento = Trim(txtEquipamento)
        !nivel = Trim(cmbNivel)
        !duracao = Trim(txtDuracao)
        
        If txtPrevInicio <> "" Then
            If IsDate(txtPrevInicio) Then !previsaoInicio = txtPrevInicio
        End If
        
        If txtPrevTermino <> "" Then
        If IsDate(txtPrevTermino) Then !previsaoTermino = txtPrevTermino
        End If
        
        If txtConclusao <> "" Then
        If IsDate(txtConclusao) Then !conclusao = txtConclusao
        End If
        If txtOds <> "" Then !ods = txtOds
        .Update
    End With

End Function

Function AtualizaFormulario()

    With rstPreventivas
        If Not IsNull(!estrutura) Then txtEstrutura = !estrutura
        If Not IsNull(!nomeestrutura) Then txtNomeEstrutura = !nomeestrutura
        If Not IsNull(!unidade) Then txtUnidade = !unidade
        If Not IsNull(!codequip) Then txtCodEquip = !codequip
        If Not IsNull(!equipamento) Then txtEquipamento = !equipamento
        If Not IsNull(!nivel) Then cmbNivel = !nivel
        If Not IsNull(!duracao) Then txtDuracao = !duracao
        If Not IsNull(!previsaoInicio) Then txtPrevInicio = !previsaoInicio
        If Not IsNull(!previsaoTermino) Then txtPrevTermino = !previsaoTermino
        If Not IsNull(!conclusao) Then txtConclusao = !conclusao
        If Not IsNull(!ods) Then txtOds = !ods
    End With

End Function

Function AtualizaTabela()

    With rstPreventivas
        !estrutura = Trim(txtEstrutura)
        !nomeestrutura = Trim(txtNomeEstrutura)
        !unidade = Trim(txtUnidade)
        !codequip = Trim(txtCodEquip)
        !equipamento = Trim(txtEquipamento)
        !nivel = Trim(cmbNivel)
        !duracao = RTrim(txtDuracao)
        
        If txtPrevInicio <> "" Then
            If IsDate(txtPrevInicio) Then !previsaoInicio = txtPrevInicio
        End If
        
        If txtPrevTermino <> "" Then
        If IsDate(txtPrevTermino) Then !previsaoTermino = txtPrevTermino
        End If
        
        If txtConclusao <> "" Then
        If IsDate(txtConclusao) Then !conclusao = txtConclusao
        End If
        
        If txtOds <> "" Then !ods = txtOds
        .Update
    End With

End Function

Private Sub MonthView1_DateClick(ByVal DateClicked As Date)
On Error GoTo Errado

    Select Case strData
        Case Is = "PrevInicio"
            txtPrevInicio = MonthView1
        Case Is = "PrevTermino"
            txtPrevTermino = MonthView1
        Case Is = "Conclusao"
            txtConclusao = MonthView1
    End Select
    
    MonthView1.Visible = False


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
End Sub

Private Sub txtConclusao_DblClick()
On Error GoTo Errado

    strData = "Conclusao"
    MonthView1.Visible = Not MonthView1.Visible
    MonthView1.Left = txtConclusao.Left + txtConclusao.Width



Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub txtPrevInicio_DblClick()

    strData = "PrevInicio"
    MonthView1.Visible = Not MonthView1.Visible
    MonthView1.Left = txtPrevInicio.Left + txtPrevInicio.Width
    
End Sub

Private Sub txtPrevTermino_DblClick()
On Error GoTo Errado

    strData = "PrevTermino"
    MonthView1.Visible = Not MonthView1.Visible
    MonthView1.Left = txtPrevTermino.Left + txtPrevTermino.Width


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
