VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmCategorias 
   Caption         =   "Categorias de instrumentos"
   ClientHeight    =   7215
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11880
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   7620
   ScaleMode       =   0  'User
   ScaleWidth      =   11880
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnExcluir 
      Height          =   375
      Left            =   6068
      Picture         =   "Categorias.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Exclui registro"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnProcurarTudo 
      Height          =   375
      Left            =   4238
      Picture         =   "Categorias.frx":0172
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Filtra"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnUltimoReg 
      Height          =   375
      Left            =   5693
      Picture         =   "Categorias.frx":02E4
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Último registro"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnAvancaReg 
      Height          =   375
      Left            =   5333
      Picture         =   "Categorias.frx":03E6
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Avança um registro"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnVoltaReg 
      Height          =   375
      Left            =   4973
      Picture         =   "Categorias.frx":0558
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Volta um registro"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnPrimeiroReg 
      Height          =   375
      Left            =   4613
      Picture         =   "Categorias.frx":06CA
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Primeiro registro"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnHelp 
      Height          =   375
      Left            =   6788
      Picture         =   "Categorias.frx":07CC
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Ajuda"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnSair 
      Height          =   375
      Left            =   6428
      Picture         =   "Categorias.frx":093E
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Sai"
      Top             =   6795
      Width           =   375
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   345
      Left            =   8655
      Top             =   6720
      Visible         =   0   'False
      Width           =   1905
      _ExtentX        =   3360
      _ExtentY        =   609
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   1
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
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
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
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "Categorias.frx":0A40
      Height          =   5865
      Left            =   900
      TabIndex        =   0
      Top             =   315
      Width           =   9615
      _ExtentX        =   16960
      _ExtentY        =   10345
      _Version        =   393216
      AllowUpdate     =   -1  'True
      Enabled         =   -1  'True
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      AllowAddNew     =   -1  'True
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
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "CódigoDaCategoria"
         Caption         =   "CódigoDaCategoria"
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
         DataField       =   "NomeDaCategoria"
         Caption         =   "NomeDaCategoria"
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
            ColumnWidth     =   1574,929
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   7380,284
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmCategorias"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub btnExcluir_Click()
    If MsgBox("Você deseja realmente excluir um registro", vbOKCancel, "Atenção!") = vbOK Then
        Adodc1.Recordset.Delete 1
    End If
End Sub

Private Sub btnPrimeiroReg_Click()
    Adodc1.Recordset.MoveFirst
    btnAvancaReg.Enabled = True
    btnVoltaReg.Enabled = False
End Sub

Private Sub btnProcurarTudo_Click()
    cTabela = "APROPRIAÇÃO"
    Set oObjeto = Me.Adodc1
    
    frmFiltro.Show vbModal, Me
End Sub

Private Sub btnVoltaReg_Click()
    If Adodc1.Recordset.AbsolutePosition <> 1 Then
        Adodc1.Recordset.MovePrevious
        btnAvancaReg.Enabled = True
    Else
        btnVoltaReg.Enabled = False
    End If
End Sub

Private Sub btnAvancaReg_Click()
    If Adodc1.Recordset.AbsolutePosition <> Adodc1.Recordset.RecordCount Then
        Adodc1.Recordset.MoveNext
        btnVoltaReg.Enabled = True
    Else
        btnAvancaReg.Enabled = False
    End If
End Sub

Private Sub btnUltimoReg_Click()
    Adodc1.Recordset.MoveLast
    btnAvancaReg.Enabled = False
    btnVoltaReg.Enabled = True
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub

Private Sub DataGrid1_Click()
    'Tentei verificar a posição do registro, mas os eventos não respondem de forma
    'satisfatória, por isso controlo nos botões
    btnAvancaReg.Enabled = True
    btnVoltaReg.Enabled = True
End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case vbKeyEscape
            Unload Me
    End Select
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case vbKeyEscape
            Unload Me
    End Select
End Sub

Private Sub Form_Load()
    Adodc1.ConnectionString = cStringConnect
    Adodc1.RecordSource = "Select * From Categorias order by CódigoDaCategoria"
    Adodc1.Refresh
    cFiltroOriginal = Me.Adodc1.RecordSource
End Sub

Private Sub Option1_Click()
    Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
    Me.Adodc1.RecordSource = "Select * From APROPRIAÇÃO order by Data"
    Me.Adodc1.Refresh
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
End Sub

Private Sub Option2_Click()
    Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
    Me.Adodc1.RecordSource = "Select * From APROPRIAÇÃO order by Registro"
    Me.Adodc1.Refresh
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
End Sub

Private Sub Option3_Click()
    Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
    Me.Adodc1.RecordSource = "Select * From APROPRIAÇÃO order by ODS"
    Me.Adodc1.Refresh
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
End Sub
