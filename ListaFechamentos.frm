VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmListaFechamentos 
   Caption         =   "Listagem dos fechamentos do Fundo Rotativo de Caixa"
   ClientHeight    =   5175
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8265
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5175
   ScaleWidth      =   8265
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnSair 
      Height          =   495
      Left            =   5055
      Picture         =   "ListaFechamentos.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Sai"
      Top             =   4680
      Width           =   615
   End
   Begin VB.CommandButton btnPrimeiroReg 
      Height          =   495
      Left            =   2595
      Picture         =   "ListaFechamentos.frx":0102
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Primeiro registro"
      Top             =   4680
      Width           =   615
   End
   Begin VB.CommandButton btnVoltaReg 
      Height          =   495
      Left            =   3210
      Picture         =   "ListaFechamentos.frx":0204
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Volta um registro"
      Top             =   4680
      Width           =   615
   End
   Begin VB.CommandButton btnAvancaReg 
      Height          =   495
      Left            =   3825
      Picture         =   "ListaFechamentos.frx":0376
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Avança um registro"
      Top             =   4680
      Width           =   615
   End
   Begin VB.CommandButton btnUltimoReg 
      Height          =   495
      Left            =   4440
      Picture         =   "ListaFechamentos.frx":04E8
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Último registro"
      Top             =   4680
      Width           =   615
   End
   Begin VB.CommandButton btnVisualizar 
      Caption         =   "Visualizar planejamento"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   682
      TabIndex        =   4
      Top             =   4200
      Width           =   2535
   End
   Begin VB.CommandButton btnAlterar 
      Caption         =   "Alterar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   3217
      TabIndex        =   3
      Top             =   4200
      Width           =   1455
   End
   Begin VB.CommandButton btnExcluir 
      Caption         =   "Excluir"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   6127
      TabIndex        =   2
      Top             =   4200
      Width           =   1455
   End
   Begin VB.CommandButton btnIncluir 
      Caption         =   "Incluir"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   4672
      TabIndex        =   1
      Top             =   4200
      Width           =   1455
   End
   Begin MSDataGridLib.DataGrid dtgListaFechamentos 
      Height          =   3975
      Left            =   165
      TabIndex        =   0
      Top             =   120
      Width           =   7935
      _ExtentX        =   13996
      _ExtentY        =   7011
      _Version        =   393216
      AllowUpdate     =   0   'False
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   5
      BeginProperty Column00 
         DataField       =   "Data"
         Caption         =   "Data"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "ValorDisponivel"
         Caption         =   "ValorDisponivel"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   """R$ ""#.##0,00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   2
         EndProperty
      EndProperty
      BeginProperty Column02 
         DataField       =   "Fechamento"
         Caption         =   "Tipo"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column03 
         DataField       =   "Aprovado"
         Caption         =   "Aprovado"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   5
            Format          =   ""
            HaveTrueFalseNull=   1
            TrueValue       =   "Sim"
            FalseValue      =   "Não"
            NullValue       =   ""
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   7
         EndProperty
      EndProperty
      BeginProperty Column04 
         DataField       =   "AprovadoPor"
         Caption         =   "Aprovador"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column01 
            Alignment       =   1
            ColumnWidth     =   1739,906
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1140,095
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   764,787
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   2849,953
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmListaFechamentos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnAlterar_Click()
On Error GoTo Errado
    
    If rstFechamentos!aprovado Then
        MsgBox "Este data já foi aprovada. Não pode ser alterada.", vbCritical, "Fundo Fixo"
        Exit Sub
    Else
        strOperacao = "Alterar"
        frmFechamentos.Caption = frmFechamentos.Caption & "  -  " & strOperacao
        frmFechamentos.Show vbModal, Me
    End If

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnExcluir_Click()
On Error GoTo Errado

    If rstFechamentos!aprovado Then
        MsgBox "Este data já foi aprovada. Não pode ser excluida.", vbCritical, "Fundo Fixo"
        Exit Sub
    Else
        If MsgBox("Deseja realmente excluir o fechamento do dia " & rstFechamentos!DATA & "?", vbYesNo, "Fundo Fixo") = vbYes Then
            rstFechamentos.Delete adAffectCurrent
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

Private Sub btnIncluir_Click()
On Error GoTo Errado

    strOperacao = "Incluir"
    frmFechamentos.Caption = frmFechamentos.Caption & "  -  " & strOperacao
    rstFechamentos.AddNew
    rstFechamentos!DATA = Date
    rstFechamentos!aprovado = False
    frmFechamentos.Show vbModal, Me
    rstFechamentos.Requery
    rstFechamentos.MoveLast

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

Private Sub btnVisualizar_Click()
On Error GoTo Errado

    strOperacao = "Visualizar"
    frmFundoFixo.Show vbModal, Me

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub dtgListaFechamentos_DblClick()
On Error GoTo Errado

    frmFundoFixo.Show vbModal, Me

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Form_Load()
On Error GoTo Errado
    
    rstFechamentos.CursorLocation = adUseClient
    rstFechamentos.Open "select * from valordisponivel order by data desc", cnn, adOpenKeyset, adLockOptimistic
    Set dtgListaFechamentos.DataSource = rstFechamentos

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo Errado

    rstFechamentos.Close

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnVoltaReg_Click()
On Error GoTo Errado
    rstFechamentos.MovePrevious

    If rstFechamentos.BOF Then
        rstFechamentos.MoveFirst
        btnPrimeiroReg.Enabled = False
        btnVoltaReg.Enabled = False
    End If
    
    btnAvancaReg.Enabled = True
    btnUltimoReg.Enabled = True
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnAvancaReg_Click()
On Error GoTo Errado
    rstFechamentos.MoveNext

    If rstFechamentos.EOF Then
        rstFechamentos.MoveLast
        btnUltimoReg.Enabled = False
        btnAvancaReg.Enabled = False
    End If
    
    btnVoltaReg.Enabled = True
    btnPrimeiroReg.Enabled = True
 
   
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnUltimoReg_Click()
On Error GoTo Errado

    rstFechamentos.MoveLast
        
    btnAvancaReg.Enabled = False
    btnVoltaReg.Enabled = True
    btnPrimeiroReg.Enabled = True
    btnUltimoReg.Enabled = False
    
   
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub btnPrimeiroReg_Click()
On Error GoTo Errado

    rstFechamentos.MoveFirst
    
    btnAvancaReg.Enabled = True
    btnVoltaReg.Enabled = False
    btnUltimoReg.Enabled = True
    btnPrimeiroReg.Enabled = False
   
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

