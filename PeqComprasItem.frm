VERSION 5.00
Begin VB.Form frmPeqComprasItem 
   Caption         =   "Item Pequenas Compras"
   ClientHeight    =   1440
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   9960
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   1440
   ScaleWidth      =   9960
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkServico 
      Caption         =   "Serviço"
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
      TabIndex        =   13
      Top             =   840
      Width           =   1095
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
      Left            =   8775
      TabIndex        =   12
      Top             =   840
      Width           =   975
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
      Left            =   7680
      TabIndex        =   11
      Top             =   840
      Width           =   975
   End
   Begin VB.CommandButton btnPesquisaDescricao 
      Caption         =   "Pesquisar por Descrição"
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
      Left            =   6240
      TabIndex        =   10
      Top             =   720
      Width           =   1335
   End
   Begin VB.TextBox txtValorUnit 
      Alignment       =   2  'Center
      Height          =   285
      Left            =   8400
      TabIndex        =   9
      Top             =   240
      Width           =   1335
   End
   Begin VB.TextBox txtQuantidade 
      Alignment       =   2  'Center
      Height          =   285
      Left            =   7320
      TabIndex        =   7
      Top             =   240
      Width           =   975
   End
   Begin VB.TextBox txtUnidade 
      Alignment       =   2  'Center
      Height          =   285
      Left            =   6360
      TabIndex        =   5
      Top             =   240
      Width           =   855
   End
   Begin VB.ComboBox cboCodigo 
      Height          =   315
      Left            =   120
      TabIndex        =   3
      Tag             =   "1"
      Top             =   240
      Width           =   1695
   End
   Begin VB.TextBox txtDescricao 
      Height          =   1005
      Left            =   1800
      MultiLine       =   -1  'True
      TabIndex        =   1
      Top             =   240
      Width           =   4335
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      Caption         =   "Valor do item:"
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
      Left            =   8400
      TabIndex        =   8
      Top             =   45
      Width           =   1185
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "Quantidade:"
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
      Left            =   7320
      TabIndex        =   6
      Top             =   45
      Width           =   1050
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Unidade:"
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
      Left            =   6360
      TabIndex        =   4
      Top             =   45
      Width           =   780
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Codigo:"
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
      TabIndex        =   2
      Top             =   45
      Width           =   660
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Descrição:"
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
      Left            =   1920
      TabIndex        =   0
      Top             =   45
      Width           =   915
   End
End
Attribute VB_Name = "frmPeqComprasItem"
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

Private Sub btnPesquisaDescricao_Click()
On Error GoTo Errado

    strTipoLista = "Materiais"
    frmLista.Show vbModal, Me

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnSalvar_Click()
On Error GoTo Errado
Dim objObjeto As Object
Dim erro As Boolean
    
    erro = False
    For Each objObjeto In Me.Controls
        If TypeOf objObjeto Is TextBox Or TypeOf objObjeto Is ComboBox Then
            If chkServico.Value = vbUnchecked Then
                If objObjeto.Text = "" Then
                    objObjeto.BackColor = vbYellow
                    erro = True
                Else
                    objObjeto.BackColor = vbWhite
                End If
            Else
                If objObjeto.Tag <> 1 Then
                    If objObjeto.Text = "" Then
                        objObjeto.BackColor = vbYellow
                        erro = True
                    Else
                        objObjeto.BackColor = vbWhite
                    End If
                End If
           End If
        End If
    Next
    
    If erro Then
        MsgBox "Existem campos sem preenchimento."
        Exit Sub
    End If
    
    Select Case strOperacaoItens
        Case Is = "Acrescentar"
            With rstPeqComprasItens
                .AddNew
                !id_peqcompras = rstPeqCompras!IDPeqCompras
                !CodigoMaterial = cboCodigo
                !descricao = txtDescricao
                !unidade = txtUnidade
                !quantidade = txtQuantidade
                !ValorUnitario = txtValorUnit
                !servico = chkServico.Value
                .Update
                .Requery
            End With
            Unload Me
        Case Is = "Editar"
            With rstPeqComprasItens
                !CodigoMaterial = cboCodigo
                !descricao = txtDescricao
                !unidade = txtUnidade
                !quantidade = txtQuantidade
                !ValorUnitario = txtValorUnit
                !servico = chkServico.Value
                .Update
            End With
            Unload Me
        
    End Select


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    

End Sub

Private Sub cboCodigo_Click()
Dim rst As New ADODB.Recordset
On Error GoTo Errado

    cnnAccess.CursorLocation = adUseClient
    cnnAccess.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\Indices.mdb;Persist Security Info=False"
    rst.Open "select * from materiais where Cod_SAP=" & cboCodigo, cnnAccess, adOpenStatic, adLockReadOnly
    txtDescricao = rst!descricao
    txtUnidade = rst!unidade
    rst.Close
    cnnAccess.Close


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub cboCodigo_DropDown()
On Error GoTo Errado
Dim rstCombo As New ADODB.Recordset

    'preencher combo codigo
    cnnAccess.CursorLocation = adUseClient
    cnnAccess.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\Indices.mdb;Persist Security Info=False"
    rstCombo.Open "select distinct Cod_SAP from materiais order by Cod_SAP", cnnAccess, adOpenStatic, adLockReadOnly
    rstCombo.MoveFirst
    Do While Not rstCombo.EOF
        cboCodigo.AddItem rstCombo(0)
        rstCombo.MoveNext
    Loop
    rstCombo.Close
    cnnAccess.Close

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Form_Load()
On Error GoTo Errado
    
    If strOperacaoItens = "Editar" Then CarregaFormulario


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Sub CarregaFormulario()
On Error GoTo Errado

    With rstPeqComprasItens
        cboCodigo = !CodigoMaterial
        txtDescricao = !descricao
        txtUnidade = !unidade
        txtQuantidade = !quantidade
        txtValorUnit = !ValorUnitario
        If !servico Then chkServico.Value = 1 Else chkServico.Value = 0
    End With


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
End Sub
