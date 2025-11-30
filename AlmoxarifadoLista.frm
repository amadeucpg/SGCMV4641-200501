VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmAlmoxarifadoLista 
   Caption         =   "Almoxarifado"
   ClientHeight    =   6840
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11220
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   6840
   ScaleWidth      =   11220
   StartUpPosition =   2  'CenterScreen
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   375
      Left            =   9600
      Top             =   6480
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   661
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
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
   Begin VB.TextBox Desc_Servico 
      DataField       =   "DescriDetalhada"
      DataSource      =   "Adodc1"
      Height          =   855
      Left            =   0
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   16
      Tag             =   "1"
      Top             =   5385
      Width           =   11175
   End
   Begin VB.CommandButton Command1 
      Enabled         =   0   'False
      Height          =   375
      Left            =   7905
      Picture         =   "AlmoxarifadoLista.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   15
      ToolTipText     =   "Importa arquivo TXT"
      Top             =   6375
      Width           =   375
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "AlmoxarifadoLista.frx":57E2
      Height          =   4980
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   11100
      _ExtentX        =   19579
      _ExtentY        =   8784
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
      ColumnCount     =   8
      BeginProperty Column00 
         DataField       =   "Lote"
         Caption         =   "Lote"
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
         DataField       =   "DescriAbreviada"
         Caption         =   "Descrição Abreviada"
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
         DataField       =   "DescriDetalhada"
         Caption         =   "Descrição Detalhada"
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
         DataField       =   "UnidadeMedida"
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
      BeginProperty Column04 
         DataField       =   "Estoque"
         Caption         =   "Estoque"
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
         DataField       =   "Moeda"
         Caption         =   "Moeda"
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
      BeginProperty Column06 
         DataField       =   "ValorTotal"
         Caption         =   "ValorTotal"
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
      BeginProperty Column07 
         DataField       =   "LocalArmaz"
         Caption         =   "LocalArmaz"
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
            ColumnWidth     =   5999,812
         EndProperty
         BeginProperty Column02 
            Object.Visible         =   0   'False
            ColumnWidth     =   1739,906
         EndProperty
         BeginProperty Column03 
            Alignment       =   2
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column04 
            Alignment       =   2
            ColumnWidth     =   1200,189
         EndProperty
         BeginProperty Column05 
            Object.Visible         =   0   'False
            ColumnWidth     =   1739,906
         EndProperty
         BeginProperty Column06 
            Alignment       =   1
            ColumnWidth     =   1739,906
         EndProperty
         BeginProperty Column07 
            Object.Visible         =   0   'False
            ColumnWidth     =   1739,906
         EndProperty
      EndProperty
   End
   Begin VB.TextBox edProcura 
      Height          =   285
      Left            =   2925
      TabIndex        =   13
      Text            =   "1"
      Top             =   6375
      Width           =   1335
   End
   Begin VB.CommandButton btnLocalizar 
      Height          =   375
      Left            =   4260
      Picture         =   "AlmoxarifadoLista.frx":57F7
      Style           =   1  'Graphical
      TabIndex        =   12
      ToolTipText     =   "Procura código"
      Top             =   6360
      Width           =   375
   End
   Begin VB.CommandButton btnProcurarTudo 
      Height          =   375
      Left            =   4665
      Picture         =   "AlmoxarifadoLista.frx":5969
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Filtra"
      Top             =   6375
      Width           =   375
   End
   Begin VB.CommandButton btnVisualizar 
      Enabled         =   0   'False
      Height          =   375
      Left            =   5010
      Picture         =   "AlmoxarifadoLista.frx":5ADB
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Visualiza"
      Top             =   6375
      Width           =   375
   End
   Begin VB.CommandButton btnAlterar 
      Enabled         =   0   'False
      Height          =   375
      Left            =   7185
      Picture         =   "AlmoxarifadoLista.frx":5C4D
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Altera registro"
      Top             =   6375
      Width           =   375
   End
   Begin VB.CommandButton btnCompras 
      Height          =   375
      Left            =   7545
      Picture         =   "AlmoxarifadoLista.frx":5D4F
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Cria compra"
      Top             =   6375
      Width           =   375
   End
   Begin VB.CommandButton btnSair 
      Height          =   375
      Left            =   8280
      Picture         =   "AlmoxarifadoLista.frx":609D
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Sai"
      Top             =   6375
      Width           =   375
   End
   Begin VB.CommandButton btnHelp 
      Height          =   375
      Left            =   8640
      Picture         =   "AlmoxarifadoLista.frx":619F
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Ajuda"
      Top             =   6375
      Width           =   375
   End
   Begin VB.CommandButton btnNovoReg 
      Enabled         =   0   'False
      Height          =   375
      Left            =   6825
      Picture         =   "AlmoxarifadoLista.frx":6311
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Novo registro"
      Top             =   6375
      Width           =   375
   End
   Begin VB.CommandButton btnPrimeiroReg 
      Height          =   375
      Left            =   5385
      Picture         =   "AlmoxarifadoLista.frx":6413
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Primeiro registro"
      Top             =   6375
      Width           =   375
   End
   Begin VB.CommandButton btnVoltaReg 
      Height          =   375
      Left            =   5745
      Picture         =   "AlmoxarifadoLista.frx":6515
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Volta um registro"
      Top             =   6375
      Width           =   375
   End
   Begin VB.CommandButton btnAvancaReg 
      Height          =   375
      Left            =   6105
      Picture         =   "AlmoxarifadoLista.frx":6687
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Avança um registro"
      Top             =   6375
      Width           =   375
   End
   Begin VB.CommandButton btnUltimoReg 
      Height          =   375
      Left            =   6465
      Picture         =   "AlmoxarifadoLista.frx":67F9
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Último registro"
      Top             =   6375
      Width           =   375
   End
   Begin VB.Label Label1 
      Caption         =   "Lote"
      Height          =   375
      Left            =   2160
      TabIndex        =   14
      Top             =   6375
      Width           =   795
   End
End
Attribute VB_Name = "frmAlmoxarifadoLista"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub btnCompras_Click()
On Error GoTo Err_btnCompras_Click
    If VerComando(Me.Name & ".btnCompras", "I", True) Then
        cOperacao = "Incluir"
    
        If VerComando("frmComprasVisual" & ".btnNovoReg", "I", True) Then
            frmComprasVisual.Show vbModal, Me
            'DoCmd.GoToRecord acDataForm, "Compras", acNewRec
        End If
    End If
Exit_Err_btnCompras_Click:
    Exit Sub

Err_btnCompras_Click:
    MsgBox Err.Description
    Resume Exit_Err_btnCompras_Click
End Sub

Private Sub btnLocalizar_Click()
On Error GoTo Err_btnLocalizarReg_Click
    Dim cPesq As String
    
    If IsNull(edProcura) Then
        MsgBox "Desculpe-me, mas você não digitou o número do Lote p/ eu procurar"
        edProcura.SetFocus
    Else
        cPesq = edProcura.Text
        Adodc1.Recordset.Find "Lote ='" & cPesq & "'", , , 1
        
        If Adodc1.Recordset.EOF Then
            MsgBox "Desculpe-me, mas não pude localizar o Lote " & edProcura.Text
            
            Adodc1.Recordset.MoveFirst
        End If
    End If
Exit_btnLocalizarReg_Click:
    Exit Sub

Err_btnLocalizarReg_Click:
    MsgBox Err.Description
    Resume Exit_btnLocalizarReg_Click

End Sub

Private Sub btnPrimeiroReg_Click()
    Adodc1.Recordset.MoveFirst
    btnAvancaReg.Enabled = True
    btnVoltaReg.Enabled = False
End Sub

Private Sub btnProcurarTudo_Click()
    cTabela = "Almoxarifado"
    Set oObjeto = Me.Adodc1
    
    frmFiltro.Show vbModal, Me
End Sub

Private Sub btnVisualizar_Click()
    Dim a As String
    a = ""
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

Private Sub Command1_Click()
On Error GoTo Err_btnVisualizar_Click
    If VerComando(Me.Name & ".Import", "A", True) Then
        Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
        frmAlmoxarifadoImport.Show vbModal, Me
            
        Screen.MousePointer = vbDefault 'vbDefault vbHourglass
    End If
Exit_btnVisualizar_Click:
    Exit Sub

Err_btnVisualizar_Click:
    MsgBox Err.Description
    Resume Exit_btnVisualizar_Click
End Sub

Private Sub DataGrid1_Click()
    'Tentei verificar a posição do registro, mas os eventos não respondem de forma
    'satisfatória, por isso controlo nos botões
    btnAvancaReg.Enabled = True
    btnVoltaReg.Enabled = True
End Sub

Private Sub DataGrid1_DblClick()
    btnVisualizar_Click
End Sub

Private Sub DataGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    On Error GoTo Err_DataGrid1_RowColChange
    edProcura.Text = DataGrid1.Columns(0)
    
Exit_DataGrid1_RowColChange:
    Exit Sub

Err_DataGrid1_RowColChange:
    Resume Exit_DataGrid1_RowColChange
    
End Sub

Private Sub edProcura_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case vbKeyReturn
            btnLocalizar_Click
    End Select
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case vbKeyReturn
            'btnVisualizar_Click
        Case vbKeyEscape
                Unload Me
    End Select
End Sub

Private Sub Form_Load()
    Screen.MousePointer = vbHourglass 'vbDefault vbHourglass

    Adodc1.ConnectionString = cStringConnect
    Adodc1.RecordSource = "Select * From Almoxarifado order by LOTE"
    Adodc1.Refresh
    cFiltroOriginal = Me.Adodc1.RecordSource
    
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
End Sub
