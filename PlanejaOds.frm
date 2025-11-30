VERSION 5.00
Begin VB.Form frmPlanejaOds 
   Caption         =   "Planejamento de ODS"
   ClientHeight    =   2250
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7830
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   2250
   ScaleWidth      =   7830
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkIndisponivel 
      Caption         =   "Indisponivel"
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
      TabIndex        =   15
      Top             =   1320
      Width           =   1575
   End
   Begin VB.ComboBox cmbTurma 
      Height          =   315
      ItemData        =   "PlanejaOds.frx":0000
      Left            =   120
      List            =   "PlanejaOds.frx":0002
      Sorted          =   -1  'True
      TabIndex        =   14
      Top             =   840
      Width           =   2055
   End
   Begin VB.CommandButton btnSalvar 
      Caption         =   "Salvar"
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
      Left            =   2423
      TabIndex        =   12
      Top             =   1800
      Width           =   1335
   End
   Begin VB.TextBox txtDataCOnclusao 
      Height          =   315
      Left            =   6375
      TabIndex        =   6
      Top             =   840
      Width           =   1335
   End
   Begin VB.TextBox txtHHReal 
      Height          =   315
      Left            =   5160
      TabIndex        =   5
      Top             =   840
      Width           =   1095
   End
   Begin VB.TextBox txtHHPlanejado 
      Height          =   315
      Left            =   3705
      TabIndex        =   4
      Top             =   840
      Width           =   1335
   End
   Begin VB.TextBox txtPrevConclusao 
      Height          =   315
      Left            =   2250
      TabIndex        =   3
      Top             =   840
      Width           =   1335
   End
   Begin VB.TextBox txtOds 
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   1320
      TabIndex        =   2
      Text            =   "Text1"
      Top             =   120
      Width           =   735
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
      Height          =   375
      Left            =   4073
      TabIndex        =   0
      Top             =   1800
      Width           =   1335
   End
   Begin VB.Label lblOperacao 
      AutoSize        =   -1  'True
      Caption         =   "ODS nº:-"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   4440
      TabIndex        =   13
      Top             =   120
      Width           =   1080
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      Caption         =   "Data Conclusão"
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
      Left            =   6375
      TabIndex        =   11
      Top             =   600
      Width           =   1365
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      Caption         =   "HH Real"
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
      Left            =   5160
      TabIndex        =   10
      Top             =   600
      Width           =   735
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "HH Planejado"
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
      Left            =   3705
      TabIndex        =   9
      Top             =   600
      Width           =   1185
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Prev.Conclusão"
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
      Left            =   2250
      TabIndex        =   8
      Top             =   600
      Width           =   1350
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Turma"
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
      Width           =   540
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "ODS nº:-"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   1080
   End
End
Attribute VB_Name = "frmPlanejaOds"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnCancelar_Click()
On Error GoTo Errado

    Unload Me


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnSalvar_Click()
On Error GoTo Errado
    Dim rstVerifica As ADODB.Recordset

    If VerificaObrigatorio Then Exit Sub
    If VerificaTipoDados Then Exit Sub
    
    If strOperacaoPlanejamento = "Editar" Then
        If strPFecha <> Format(Me.txtPrevConclusao, "######") Then
        MsgBox "Voce alterou a data de Previsão de término do serviço." & vbCrLf & _
                "É necessário justificativa."
        With frmODSAlt
        .Cod = rstPlanejamentoOds!numOds
        .txtTurma = rstPlanejamentoOds!Turma
        .txtData = Date
        .txtResponsavel = cNomeUsuario
        .txtCampo = "Previsão de término"
        .txtDe = Format(strPFecha, "dd/mm/yyyy")
        .txtPara = txtPrevConclusao
        .Show vbModal, Me
        End With
        End If
        AtualizaTabela
        Unload Me
    End If
    
    If strOperacaoPlanejamento = "Acrescentar" Then
        'verifica se a turma já existe
        Set rstVerifica = New ADODB.Recordset
        With rstVerifica
            .Open "select turma from PlanejamentoOds where numods=" & txtOds & " and turma='" & cmbTurma & "'", cnn, adOpenStatic, adLockReadOnly
            If .RecordCount > 0 Then
                MsgBox "Esta turma ja esta no planejamento."
                cmbTurma.BackColor = vbYellow
                cmbTurma.SetFocus
                Exit Sub
            End If
            .Close
        End With
        Set rstVerifica = Nothing

        IncluirRegistro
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
Dim rstCombo As ADODB.Recordset

    lblOperacao.Caption = "Operação:- " & strOperacaoPlanejamento
    txtOds.Text = frmOdsVisual.Cod.Text
    
    'carrega combo das turmas
    Set rstCombo = New ADODB.Recordset
    With rstCombo
        .Open "select turma from Turmas order by turma", cnn, adOpenStatic, adLockReadOnly
        .MoveFirst
        Do While Not .EOF
            cmbTurma.AddItem !Turma
            .MoveNext
        Loop
    End With
    
    If strOperacaoPlanejamento = "Acrescentar" Then
        LimparCampos
    End If
    
    If strOperacaoPlanejamento = "Editar" Then
        rstPlanejamentoOds.Open "Select * from planejamentoods where id=" & frmOdsVisual.adodcPlanejamento.Recordset!ID, cnn, adOpenKeyset, adLockOptimistic
        strPFecha = Format(rstPlanejamentoOds!Prev_Termino, "######")
        LimparCampos
        AtualizaFormulario
    End If


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub LimparCampos()
On Error GoTo Errado

    cmbTurma = ""
    txtPrevConclusao = ""
    txtHHPlanejado = ""
    txtHHReal = ""
    txtDataCOnclusao = ""
    chkIndisponivel.Value = Unchecked


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub AtualizaFormulario()
On Error GoTo Errado

    With rstPlanejamentoOds
        cmbTurma = !Turma
        txtPrevConclusao = !Prev_Termino
        txtHHPlanejado = !HH_Planejado
        If Not IsNull(!HH_Utilizado) Then txtHHReal = !HH_Utilizado
        If Not IsNull(!Data_Conclusao) Then txtDataCOnclusao = !Data_Conclusao
        If Not IsNull(!indisponivelturma) Then If !indisponivelturma Then chkIndisponivel = 1 Else chkIndisponivel = 0
    End With


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub AtualizaTabela()
On Error GoTo Errado

    With rstPlanejamentoOds
        !Turma = cmbTurma
        !Prev_Termino = txtPrevConclusao
        !HH_Planejado = txtHHPlanejado
        If txtHHReal.Text <> "" Then !HH_Utilizado = txtHHReal Else !HH_Utilizado = Null
        If txtDataCOnclusao <> "" Then !Data_Conclusao = txtDataCOnclusao Else !Data_Conclusao = Null
        !indisponivelturma = chkIndisponivel.Value
        .UpdateBatch adAffectCurrent
    End With


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
End Sub
Private Sub IncluirRegistro()
On Error GoTo Errado

    With rstPlanejamentoOds
        .Open "PlanejamentoOds", cnn, adOpenDynamic, adLockOptimistic
        .AddNew
            !DATA = Date
            !numOds = txtOds
            !Turma = cmbTurma
            !Prev_Termino = txtPrevConclusao
            !HH_Planejado = txtHHPlanejado
            If txtHHReal.Text <> "" Then !HH_Utilizado = txtHHReal
            If txtDataCOnclusao <> "" Then !Data_Conclusao = txtDataCOnclusao
            !indisponivelturma = chkIndisponivel.Value
        .UpdateBatch adAffectCurrent
        .Close
    End With


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
On Error GoTo Errado

    If rstPlanejamentoOds.State = adStateOpen Then rstPlanejamentoOds.Close


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Function VerificaObrigatorio() As Boolean
Dim msg As String

VerificaObrigatorio = False

msg = ""
    If cmbTurma = "" Then
        cmbTurma.BackColor = vbYellow
        msg = "Turma,"
    Else
        cmbTurma.BackColor = vbWhite
    End If
    
    If txtPrevConclusao = "" Then
        txtPrevConclusao.BackColor = vbYellow
        msg = msg & "PrevConclusão,"
    Else
        txtPrevConclusao.BackColor = vbWhite
    End If
    
    If txtHHPlanejado = "" Then
        txtHHPlanejado.BackColor = vbYellow
        msg = msg & "HH Planejado,"
    Else
        txtHHPlanejado.BackColor = vbWhite
    End If
    
    If msg <> "" Then
        MsgBox "O(s) campo(s) " & msg & " esta(ão) em braco."
        VerificaObrigatorio = True
    End If
    
End Function

Function VerificaTipoDados() As Boolean

msg = ""
VerificaTipoDados = False
    If Not IsDate(txtPrevConclusao) Then
        msg = msg & "Previsão de conclusão tem que ser uma data válida,"
        txtPrevConclusao.BackColor = vbYellow
    Else
        txtPrevConclusao.BackColor = vbWhite
    End If
    
    If Not IsNumeric(txtHHPlanejado) Then
        msg = msg & "HH Planejado tem que ser um numero,"
        txtHHPlanejado.BackColor = vbYellow
    Else
        txtHHPlanejado.BackColor = vbWhite
    End If
    
    If (txtDataCOnclusao <> "" And Not IsDate(txtDataCOnclusao)) Then
        msg = msg & "A data da conclusão tem que ser uma data válida,"
        txtDataCOnclusao.BackColor = vbYellow
    Else
        txtDataCOnclusao.BackColor = vbWhite
    End If
    
    If (txtHHReal <> "" And Not IsNumeric(txtHHReal)) Then
        msg = msg & "HH Real tem que ser um numero."
        txtHHReal.BackColor = vbYellow
    Else
        txtHHReal.BackColor = vbWhite
    End If
    
    If msg <> "" Then
        MsgBox msg
        VerificaTipoDados = True
    End If
    
End Function
