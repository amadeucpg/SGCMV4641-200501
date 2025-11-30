VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmPeqComprasListaCompara 
   AutoRedraw      =   -1  'True
   Caption         =   "Histórico de preços(Pequenas Compras)"
   ClientHeight    =   6735
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   12510
   Icon            =   "PeqComprasListaCompara.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6735
   ScaleWidth      =   12510
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Filtros"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   120
      TabIndex        =   9
      Top             =   4920
      Width           =   12255
      Begin VB.CommandButton btnLimparFiltros 
         Caption         =   "Limpar filtros"
         Height          =   495
         Left            =   10920
         TabIndex        =   17
         Top             =   360
         Width           =   1215
      End
      Begin VB.CommandButton btnAplicarFiltros 
         Caption         =   "Aplicar filtros"
         Height          =   375
         Left            =   10080
         TabIndex        =   16
         Top             =   120
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.Frame Frame3 
         Caption         =   "Código"
         Height          =   615
         Left            =   7845
         TabIndex        =   14
         Top             =   240
         Width           =   3015
         Begin VB.ComboBox cboNumero 
            Height          =   315
            ItemData        =   "PeqComprasListaCompara.frx":08CA
            Left            =   120
            List            =   "PeqComprasListaCompara.frx":08CC
            TabIndex        =   15
            Text            =   "Todos"
            Top             =   240
            Width           =   2775
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Fornecedor"
         Height          =   615
         Left            =   4110
         TabIndex        =   12
         Top             =   240
         Width           =   3735
         Begin VB.ComboBox cboFornecedor 
            Height          =   315
            ItemData        =   "PeqComprasListaCompara.frx":08CE
            Left            =   120
            List            =   "PeqComprasListaCompara.frx":08D0
            TabIndex        =   13
            Text            =   "Todos"
            Top             =   240
            Width           =   3495
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "Comprador"
         Height          =   615
         Left            =   135
         TabIndex        =   10
         Top             =   240
         Width           =   3975
         Begin VB.ComboBox cboComprador 
            Height          =   315
            ItemData        =   "PeqComprasListaCompara.frx":08D2
            Left            =   120
            List            =   "PeqComprasListaCompara.frx":08D4
            Sorted          =   -1  'True
            TabIndex        =   11
            Text            =   "Todos"
            Top             =   240
            Width           =   3735
         End
      End
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   240
      Top             =   6120
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   2
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "Provider=SQLOLEDB.1;Password=sgcs_cem;Persist Security Info=True;User ID=cem_eng_sgcs;Initial Catalog=CEM;Data Source=sisnet"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sgcs_cem;Persist Security Info=True;User ID=cem_eng_sgcs;Initial Catalog=CEM;Data Source=sisnet"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "viewPeqComprasItens"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin VB.CommandButton btnUltimoReg 
      Height          =   495
      Left            =   6750
      Picture         =   "PeqComprasListaCompara.frx":08D6
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Último registro"
      Top             =   6135
      Width           =   495
   End
   Begin VB.CommandButton btnAvancaReg 
      Height          =   495
      Left            =   6255
      Picture         =   "PeqComprasListaCompara.frx":09D8
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Avança um registro"
      Top             =   6135
      Width           =   495
   End
   Begin VB.CommandButton btnVoltaReg 
      Height          =   495
      Left            =   5760
      Picture         =   "PeqComprasListaCompara.frx":0B4A
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Volta um registro"
      Top             =   6135
      Width           =   495
   End
   Begin VB.CommandButton btnPrimeiroReg 
      Height          =   495
      Left            =   5265
      Picture         =   "PeqComprasListaCompara.frx":0CBC
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Primeiro registro"
      Top             =   6135
      Width           =   495
   End
   Begin VB.CommandButton btnSair 
      Height          =   495
      Left            =   7245
      Picture         =   "PeqComprasListaCompara.frx":0DBE
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Sai"
      Top             =   6135
      Width           =   495
   End
   Begin VB.CommandButton btnVisualizar 
      Height          =   495
      Left            =   4770
      Picture         =   "PeqComprasListaCompara.frx":0EC0
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Visualiza"
      Top             =   6135
      Width           =   495
   End
   Begin VB.TextBox txtContar 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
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
      Left            =   11400
      TabIndex        =   0
      Top             =   6390
      Width           =   615
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "PeqComprasListaCompara.frx":1032
      Height          =   4695
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   12240
      _ExtentX        =   21590
      _ExtentY        =   8281
      _Version        =   393216
      AllowUpdate     =   0   'False
      Enabled         =   -1  'True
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
      ColumnCount     =   17
      BeginProperty Column00 
         DataField       =   "IDPeqCompras"
         Caption         =   "IDPeqCompras"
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
         DataField       =   "Descricao"
         Caption         =   "Descrição"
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
         DataField       =   "CodigoMaterial"
         Caption         =   "Código"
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
         DataField       =   "Data"
         Caption         =   "Data"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd/MM/yyyy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   3
         EndProperty
      EndProperty
      BeginProperty Column04 
         DataField       =   "Quantidade"
         Caption         =   "Quant."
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
         DataField       =   "Unitario"
         Caption         =   "Preço"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   """R$"" #.##0,00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   2
         EndProperty
      EndProperty
      BeginProperty Column06 
         DataField       =   "EmpContratadaNome"
         Caption         =   "Fornecedor"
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
      BeginProperty Column07 
         DataField       =   "EmpresaConsultada1Nome"
         Caption         =   "Consulta 1"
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
      BeginProperty Column08 
         DataField       =   "EmpresaConsultada1Telefone"
         Caption         =   "Telefone"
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
      BeginProperty Column09 
         DataField       =   "EmpresaConsultada1Contato"
         Caption         =   "Contato"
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
      BeginProperty Column10 
         DataField       =   "EmpresaConsultada2Nome"
         Caption         =   "Consulta 2"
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
      BeginProperty Column11 
         DataField       =   "EmpresaConsultada2Telefone"
         Caption         =   "Telefone"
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
      BeginProperty Column12 
         DataField       =   "EmpresaConsultada2Contato"
         Caption         =   "Contato"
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
      BeginProperty Column13 
         DataField       =   "Sigla"
         Caption         =   "Sigla"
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
      BeginProperty Column14 
         DataField       =   "Comprador"
         Caption         =   "Comprador"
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
      BeginProperty Column15 
         DataField       =   "Unidade"
         Caption         =   "Unidade"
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
      BeginProperty Column16 
         DataField       =   "ValorUnitario"
         Caption         =   "ValorUnitario"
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
            Object.Visible         =   0   'False
            ColumnWidth     =   1140,095
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   4004,788
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   1739,906
         EndProperty
         BeginProperty Column07 
            ColumnWidth     =   1995,024
         EndProperty
         BeginProperty Column08 
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column09 
            ColumnWidth     =   1500,095
         EndProperty
         BeginProperty Column10 
            ColumnWidth     =   1995,024
         EndProperty
         BeginProperty Column11 
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column12 
            ColumnWidth     =   1500,095
         EndProperty
         BeginProperty Column13 
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column14 
            Object.Visible         =   -1  'True
            ColumnWidth     =   915,024
         EndProperty
         BeginProperty Column15 
            Object.Visible         =   0   'False
            ColumnWidth     =   1739,906
         EndProperty
         BeginProperty Column16 
            Object.Visible         =   0   'False
            ColumnWidth     =   1739,906
         EndProperty
      EndProperty
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Total de Registros:"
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
      Left            =   9570
      TabIndex        =   2
      Top             =   6390
      Width           =   1635
   End
End
Attribute VB_Name = "frmPeqComprasListaCompara"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim strMaisFiltro As String
Dim strFiltro As String
Private Sub btnAlterar_Click()
On Error GoTo Errado

    cOperacao = "Editar"
    frmPeqComprasVisual.Show vbModal, Me

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnLimparFiltros_Click()
On Error GoTo Errado

    cboSigla = "Todos"
    cboFornecedor = "Todos"
    cboComprador = "Todos"
    cboNumero = "Todos"
    
    btnAplicarFiltros_Click


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnNovoReg_Click()
On Error GoTo Errado

    cOperacao = "Incluir"
    frmPeqComprasVisual.Show vbModal, Me

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnPesqEmpresa_Click()
On Error GoTo Errado
    
    strTipoLista = "EmpresaContratada"
    frmLista.Show vbModal, Me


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

    cOperacao = "Visualizar"
    frmPeqComprasVisual.Show vbModal, Me

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub cboComprador_Click()

    btnAplicarFiltros_Click

End Sub

Private Sub cboComprador_DropDown()
On Error GoTo Errado
Dim rstCombo As New ADODB.Recordset
    'carrega combos
    With rstCombo
        'comprador
        .Open "select distinct comprador from viewPeqComprasItens" & strFiltro & strMaisFiltro & " order by comprador", cnn, adOpenStatic, adLockReadOnly
        cboComprador.Clear
        Do While Not .EOF
            cboComprador.AddItem !COMPRADOR
            .MoveNext
        Loop
        cboComprador.AddItem "Todos"
        cboComprador.Text = "Todos"
        .Close
    End With


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub cboFornecedor_Click()

    btnAplicarFiltros_Click

End Sub

Private Sub cboFornecedor_DropDown()
On Error GoTo Errado
Dim rstCombo As New ADODB.Recordset
    'carrega combos
    With rstCombo
        'comprador
        .Open "select distinct EmpContratadaNome from viewPeqComprasItens" & strFiltro & strMaisFiltro & " order by EmpContratadaNome", cnn, adOpenStatic, adLockReadOnly
        cboFornecedor.Clear
        Do While Not .EOF
            cboFornecedor.AddItem !EmpContratadaNome
            .MoveNext
        Loop
        cboFornecedor.AddItem "Todos"
        cboFornecedor.Text = "Todos"
        .Close
    End With


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub cboNumero_Click()

    btnAplicarFiltros_Click

End Sub

Private Sub cboSigla_Click()

    btnAplicarFiltros_Click

End Sub

Private Sub cboNumero_DropDown()
On Error GoTo Errado
Dim rstCombo As New ADODB.Recordset
    'carrega combos
    With rstCombo
        'comprador
        .Open "select distinct CodigoMaterial from viewPeqComprasItens" & strFiltro & strMaisFiltro & " order by CodigoMaterial", cnn, adOpenStatic, adLockReadOnly
        cboNumero.Clear
        Do While Not .EOF
            cboNumero.AddItem !CodigoMaterial
            .MoveNext
        Loop
        cboNumero.AddItem "Todos"
        cboNumero.Text = "Todos"
        .Close
    End With


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub DataGrid1_DblClick()

    btnVisualizar_Click

End Sub

Private Sub Form_Load()
On Error GoTo Errado

    strFiltro = " where (descricao like '" & strPalavraChave & _
    "%' or descricao like '%" & strPalavraChave & "%' or descricao like '" & strPalavraChave & "%') "

    rstPeqComprasCompara.Source = "select * from viewPeqComprasItens" & strFiltro & "order by Descricao"
    rstPeqComprasCompara.Open , cnn, adOpenStatic, adLockReadOnly
    txtContar = rstPeqComprasCompara.RecordCount
    
    Me.Caption = "Histórico de preços(Pequenas Compras) - Palavra chave:- " & strPalavraChave
    
    Set DataGrid1.DataSource = rstPeqComprasCompara

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo Errado

    rstPeqComprasCompara.Close
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub btnPrimeiroReg_Click()
On Error GoTo Errado

    rstPeqComprasCompara.MoveFirst
    btnAvancaReg.Enabled = True
    btnUltimoReg.Enabled = True
    btnVoltaReg.Enabled = False
    btnPrimeiroReg.Enabled = False

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub
Private Sub btnVoltaReg_Click()
On Error GoTo Errado

    If rstPeqComprasCompara.AbsolutePosition <> 1 Then
        rstPeqComprasCompara.MovePrevious
        btnAvancaReg.Enabled = True
        btnUltimoReg.Enabled = True
    Else
        btnVoltaReg.Enabled = False
        btnPrimeiroReg.Enabled = False
    End If


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub btnAvancaReg_Click()
On Error GoTo Errado

    If rstPeqComprasCompara.AbsolutePosition <> rstPeqComprasCompara.RecordCount Then
        rstPeqComprasCompara.MoveNext
        btnVoltaReg.Enabled = True
        btnPrimeiroReg.Enabled = True
    Else
        btnAvancaReg.Enabled = False
        btnUltimoReg.Enabled = False
    End If

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub btnUltimoReg_Click()
On Error GoTo Errado

    rstPeqComprasCompara.MoveLast
    btnAvancaReg.Enabled = False
    btnUltimoReg.Enabled = False
    btnVoltaReg.Enabled = True
    btnPrimeiroReg.Enabled = True

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub btnAplicarFiltros_Click()
On Error GoTo Errado

    strMaisFiltro = ""
  
    If cboComprador.Text <> "Todos" Then strMaisFiltro = strMaisFiltro & "and comprador='" & cboComprador & "' "
    If cboFornecedor.Text <> "Todos" Then strMaisFiltro = strMaisFiltro & "and empContratadanome='" & cboFornecedor & "' "
    If cboNumero.Text <> "Todos" Then strMaisFiltro = strMaisFiltro & "and CodigoMaterial = '" & cboNumero & "'"
    If rstPeqComprasCompara.State = adStateOpen Then rstPeqComprasCompara.Close
    
    rstPeqComprasCompara.Source = "select * from viewPeqComprasItens" & strFiltro & strMaisFiltro & "order by descricao"
    
    rstPeqComprasCompara.Open , cnn, adOpenStatic, adLockReadOnly
    
    txtContar = rstPeqComprasCompara.RecordCount
    
    Set DataGrid1.DataSource = rstPeqComprasCompara
    

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub btnCadastraFornecedor_Click()
On Error GoTo Errado

Screen.MousePointer = vbHourglass

    CaminhoDestino = "C:\Documents and Settings\" & sUserID & "\Meus documentos\SGCM"
    
    If Not ArquivoExiste(CaminhoDestino) Then
        MkDir CaminhoDestino
    End If

On Error GoTo ErroArquivoOrigem
    Call FileCopy(App.Path & "\ModelosCem\CadastroFornecedor.doc", CaminhoDestino & "\CadastroFornecedor.doc")

On Error GoTo Errado
Dim objWord As Object
    Set objWord = CreateObject("word.application")
    objWord.Visible = True
    objWord.Documents.Open CaminhoDestino & "\CadastroFornecedor.doc"

Exit_SemErro:
    Screen.MousePointer = vbDefault
    Exit Sub
Errado:
        MsgBox Err.Description & " - Erro nº " & Err.Number
        Resume Exit_SemErro
ErroArquivoOrigem:
        MsgBox "Não é possivel executar a tarefa solicitada. Provavelmente a pasta ModelosSGCM" & vbCrLf & _
               "ou um dos seus componentes foi removido ou renomeado idevidamente." & vbCrLf & _
               "Entre em contato com um dos administradores do sistema.", vbCritical, "Erro ao criar o arquivo Excel."
        Resume Exit_SemErro

End Sub

Private Sub btnCadin_Click()
On Error GoTo Errado

    Call ShellExecute(hwnd, "open", "http://www.fazenda.sp.gov.br/cadin_estadual/Pages/Cadin.aspx", vbNullString, vbNullString, conSwNormal)
 
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub



