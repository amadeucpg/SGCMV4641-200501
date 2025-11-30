VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmListaRecibos 
   Caption         =   "Lista Recibos de adiantamento Fundo Fixo"
   ClientHeight    =   6195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12075
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   6195
   ScaleWidth      =   12075
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnImprimirRecibo 
      Caption         =   "Imprimir recibo"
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
      Left            =   2647
      TabIndex        =   9
      Top             =   5040
      Width           =   1935
   End
   Begin VB.CommandButton btnVisualizar 
      Caption         =   "Visualizar controle"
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
      Left            =   4582
      TabIndex        =   8
      Top             =   5040
      Width           =   1935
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
      Left            =   6517
      TabIndex        =   7
      Top             =   5040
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
      Left            =   7972
      TabIndex        =   6
      Top             =   5040
      Width           =   1455
   End
   Begin VB.CommandButton btnUltimoReg 
      Height          =   615
      Left            =   6345
      Picture         =   "ListaRecibos.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Último registro"
      Top             =   5520
      Width           =   615
   End
   Begin VB.CommandButton btnAvancaReg 
      Height          =   615
      Left            =   5730
      Picture         =   "ListaRecibos.frx":0102
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Avança um registro"
      Top             =   5520
      Width           =   615
   End
   Begin VB.CommandButton btnVoltaReg 
      Height          =   615
      Left            =   5115
      Picture         =   "ListaRecibos.frx":0274
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Volta um registro"
      Top             =   5520
      Width           =   615
   End
   Begin VB.CommandButton btnPrimeiroReg 
      Height          =   615
      Left            =   4500
      Picture         =   "ListaRecibos.frx":03E6
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Primeiro registro"
      Top             =   5520
      Width           =   615
   End
   Begin VB.CommandButton btnSair 
      Height          =   615
      Left            =   6960
      Picture         =   "ListaRecibos.frx":04E8
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Sai"
      Top             =   5520
      Width           =   615
   End
   Begin MSDataGridLib.DataGrid dtgListaRecibos 
      Bindings        =   "ListaRecibos.frx":05EA
      Height          =   4815
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   11775
      _ExtentX        =   20770
      _ExtentY        =   8493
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
      ColumnCount     =   7
      BeginProperty Column00 
         DataField       =   "ID"
         Caption         =   "Recibo n°"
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
      BeginProperty Column02 
         DataField       =   "Area"
         Caption         =   "Area"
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
         DataField       =   "Motivo"
         Caption         =   "Motivo"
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
      BeginProperty Column04 
         DataField       =   "Responsavel"
         Caption         =   "Responsavel"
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
      BeginProperty Column05 
         DataField       =   "Valor"
         Caption         =   "Valor"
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
      BeginProperty Column06 
         DataField       =   "EmitidoPor"
         Caption         =   "EmitidoPor"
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
            ColumnWidth     =   915,024
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   1739,906
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1739,906
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1739,906
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   1739,906
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   1200,189
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   1739,906
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmListaRecibos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub btnImprimirRecibo_Click()
On Error GoTo Errado

    rsRelat.Open "select * from RecidoAdiantamentoFR where id=" & rstReciboAdiantamento!id, cnn, adOpenStatic, adLockReadOnly
    Set rptReciboAdiantamento.DataSource = rsRelat
    rptReciboAdiantamento.Show vbModal, Me
    rsRelat.Close
    

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnAlterar_Click()
On Error GoTo Errado

        strOperacao = "Alterar"
        frmReciboAdiantamento.Caption = frmReciboAdiantamento.Caption & "  -  " & strOperacao
        frmReciboAdiantamento.Show vbModal, Me


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnIncluir_Click()
On Error GoTo Errado

    strOperacao = "Incluir"
    frmReciboAdiantamento.Caption = frmReciboAdiantamento.Caption & "  -  " & strOperacao
    rstReciboAdiantamento.AddNew
    rstReciboAdiantamento!DATA = Date
    rstReciboAdiantamento!Aprovado = False
    frmReciboAdiantamento.Show vbModal, Me
    rstReciboAdiantamento.Requery
    rstReciboAdiantamento.MoveLast

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnVisualizar_Click()
On Error GoTo Errado

    dtgListaRecibos_DblClick

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub dtgListaRecibos_DblClick()
On Error GoTo Errado

    frmControleAdiantamento.Show vbModal, Me

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Form_Load()
On Error GoTo Errado
    
    rstReciboAdiantamento.CursorLocation = adUseClient
    rstReciboAdiantamento.Open "select * from RecidoAdiantamentoFR order by id", cnn, adOpenKeyset, adLockOptimistic
    Set dtgListaRecibos.DataSource = rstReciboAdiantamento
    rstReciboAdiantamento.MoveLast
    

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo Errado

    rstReciboAdiantamento.Close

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

Private Sub btnVoltaReg_Click()
On Error GoTo Errado
    rstReciboAdiantamento.MovePrevious

    If rstReciboAdiantamento.BOF Then
        rstReciboAdiantamento.MoveFirst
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
    rstReciboAdiantamento.MoveNext

    If rstReciboAdiantamento.EOF Then
        rstReciboAdiantamento.MoveLast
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

    rstReciboAdiantamento.MoveLast
        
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

    rstReciboAdiantamento.MoveFirst
    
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

