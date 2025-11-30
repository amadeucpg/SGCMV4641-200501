VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmLTBLista 
   Caption         =   "LTB"
   ClientHeight    =   7215
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11880
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   7215
   ScaleWidth      =   11880
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnUltimoReg 
      Height          =   375
      Left            =   6195
      Picture         =   "LTBLista.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   14
      ToolTipText     =   "Último registro"
      Top             =   6825
      Width           =   375
   End
   Begin VB.CommandButton btnAvancaReg 
      Height          =   375
      Left            =   5835
      Picture         =   "LTBLista.frx":0102
      Style           =   1  'Graphical
      TabIndex        =   13
      ToolTipText     =   "Avança um registro"
      Top             =   6825
      Width           =   375
   End
   Begin VB.CommandButton btnVoltaReg 
      Height          =   375
      Left            =   5475
      Picture         =   "LTBLista.frx":0274
      Style           =   1  'Graphical
      TabIndex        =   12
      ToolTipText     =   "Volta um registro"
      Top             =   6825
      Width           =   375
   End
   Begin VB.CommandButton btnPrimeiroReg 
      Height          =   375
      Left            =   5100
      Picture         =   "LTBLista.frx":03E6
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Primeiro registro"
      Top             =   6825
      Width           =   375
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "LTBLista.frx":04E8
      Height          =   6615
      Left            =   -15
      TabIndex        =   2
      Top             =   105
      Width           =   11775
      _ExtentX        =   20770
      _ExtentY        =   11668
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
      ColumnCount     =   5
      BeginProperty Column00 
         DataField       =   "LIC"
         Caption         =   "Número"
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
         DataField       =   "local"
         Caption         =   "Local"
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
         DataField       =   "equipamento"
         Caption         =   "Equipamento"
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
         DataField       =   "unidade"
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
         DataField       =   "finalidade"
         Caption         =   "finalidade"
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
            ColumnWidth     =   2459,906
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1305,071
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   4889,764
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton btnNovoReg 
      Height          =   375
      Left            =   6570
      Picture         =   "LTBLista.frx":04FD
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Novo registro"
      Top             =   6825
      Width           =   375
   End
   Begin VB.CommandButton btnHelp 
      Height          =   375
      Left            =   7995
      Picture         =   "LTBLista.frx":05FF
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Ajuda"
      Top             =   6825
      Width           =   375
   End
   Begin VB.CommandButton btnSair 
      Height          =   375
      Left            =   7635
      Picture         =   "LTBLista.frx":0771
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Sai"
      Top             =   6825
      Width           =   375
   End
   Begin VB.CommandButton btnExcluir 
      Height          =   375
      Left            =   7275
      Picture         =   "LTBLista.frx":0873
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Exclui registro"
      Top             =   6825
      Width           =   375
   End
   Begin VB.CommandButton btnAlterar 
      Height          =   375
      Left            =   6930
      Picture         =   "LTBLista.frx":09E5
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Altera registro"
      Top             =   6825
      Width           =   375
   End
   Begin VB.CommandButton btnVisualizar 
      Height          =   375
      Left            =   4725
      Picture         =   "LTBLista.frx":0AE7
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Visualiza"
      Top             =   6825
      Width           =   375
   End
   Begin VB.CommandButton btnProcurarTudo 
      Height          =   375
      Left            =   4380
      Picture         =   "LTBLista.frx":0C59
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Filtra"
      Top             =   6825
      Width           =   375
   End
   Begin VB.CommandButton btnLocalizar 
      Height          =   375
      Left            =   4005
      Picture         =   "LTBLista.frx":0DCB
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Pesquisa código"
      Top             =   6825
      Width           =   375
   End
   Begin VB.TextBox edProcura 
      Height          =   285
      Left            =   3300
      TabIndex        =   0
      Text            =   "1"
      Top             =   6840
      Width           =   735
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   345
      Left            =   8745
      Top             =   6780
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
   Begin VB.Label Label1 
      Caption         =   "Número"
      Height          =   375
      Left            =   2415
      TabIndex        =   1
      Top             =   6840
      Width           =   795
   End
End
Attribute VB_Name = "frmLTBLista"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub btnAlterar_Click()
    If Not EmUso("" & Adodc1.Recordset.Fields("SIGLA").Value, Adodc1) Then
        If VerComando(Me.Name & ".Open", "A", True) Then
            Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
            frmLTBVisual.Show vbModal, Me
            Adodc1.Recordset.Fields("SIGLA").Value = ""
            Adodc1.Recordset.Update
        End If
    End If
End Sub

Private Sub btnexcluir_Click()
    If VerComando(Me.Name & ".Open", "E", True) Then
        If MsgBox("Você deseja realmente excluir um registro", vbOKCancel, "Atenção!") = vbOK Then
            Adodc1.Recordset.Delete 1
        End If
    End If
End Sub

Private Sub btnLocalizar_Click()
On Error GoTo Err_btnLocalizarReg_Click
    Dim cPesq As String
    
    If IsNull(edProcura) Then
        MsgBox "Desculpe-me, mas você não digitou o número da Licença p/ eu procurar"
        edProcura.SetFocus
    Else
        cPesq = edProcura.Text
        Adodc1.Recordset.Find "LIC ='" & cPesq & "'", , , 1
        
        If Adodc1.Recordset.EOF Then
            MsgBox "Desculpe-me, mas não pude localizar a Licença " & edProcura.Text
            
            Adodc1.Recordset.MoveFirst
        End If
    End If
Exit_btnLocalizarReg_Click:
    Exit Sub

Err_btnLocalizarReg_Click:
    MsgBox Err.Description
    Resume Exit_btnLocalizarReg_Click

End Sub

Private Sub btnNovoReg_Click()
    If VerComando(Me.Name & ".Open", "I", True) Then
        Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
        frmLTBVisual.Show vbModal, Me
    End If
End Sub

Private Sub btnPrimeiroReg_Click()
    Adodc1.Recordset.MoveFirst
    edProcura.Text = Adodc1.Recordset.Fields("LIC").Value
    btnAvancaReg.Enabled = True
    btnVoltaReg.Enabled = False
End Sub

Private Sub btnProcurarTudo_Click()
    cTabela = "LTB"
    Set oObjeto = Me.Adodc1
    
    frmFiltro.Show vbModal, Me
End Sub

Private Sub btnVoltaReg_Click()
    If Adodc1.Recordset.AbsolutePosition <> 1 Then
        Adodc1.Recordset.MovePrevious
        edProcura.Text = Adodc1.Recordset.Fields("LIC").Value
        btnAvancaReg.Enabled = True
    Else
        btnVoltaReg.Enabled = False
    End If
End Sub

Private Sub btnAvancaReg_Click()
    If Adodc1.Recordset.AbsolutePosition <> Adodc1.Recordset.RecordCount Then
        Adodc1.Recordset.MoveNext
        edProcura.Text = Adodc1.Recordset.Fields("LIC").Value
        btnVoltaReg.Enabled = True
    Else
        btnAvancaReg.Enabled = False
    End If
End Sub

Private Sub btnUltimoReg_Click()
    Adodc1.Recordset.MoveLast
    edProcura.Text = Adodc1.Recordset.Fields("LIC").Value
    btnAvancaReg.Enabled = False
    btnVoltaReg.Enabled = True
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub

Private Sub btnVisualizar_Click()
On Error GoTo Err_btnVisualizar_Click
                
        cOperacao = "Visualizar"
        Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
        frmLTBVisual.Show vbModal, Me
        Screen.MousePointer = vbDefault 'vbHourglass
        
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
            btnVisualizar_Click
        Case vbKeyEscape
                Unload Me
    End Select
End Sub

Private Sub Form_Load()
    Adodc1.ConnectionString = cStringConnect
    Adodc1.RecordSource = "Select * From LICENÇA order by LIC"
    Adodc1.Refresh
    Adodc1.Recordset.MoveLast
    cFiltroOriginal = Me.Adodc1.RecordSource
End Sub
