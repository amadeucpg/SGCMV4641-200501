VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmAH 
   Caption         =   "Apropriação de horas"
   ClientHeight    =   7215
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11880
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   7215
   ScaleMode       =   0  'User
   ScaleWidth      =   12000
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnF3Equip 
      BackColor       =   &H00C0FFFF&
      Caption         =   "F3"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   8115
      Style           =   1  'Graphical
      TabIndex        =   16
      ToolTipText     =   "Chama tabela"
      Top             =   495
      Width           =   375
   End
   Begin VB.CommandButton btnF3ODS 
      BackColor       =   &H00C0FFFF&
      Caption         =   "F3"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   5430
      Style           =   1  'Graphical
      TabIndex        =   15
      ToolTipText     =   "Chama tabela"
      Top             =   495
      Width           =   375
   End
   Begin VB.CommandButton btnF3Registro 
      BackColor       =   &H00C0FFFF&
      Caption         =   "F3"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   3930
      Style           =   1  'Graphical
      TabIndex        =   14
      ToolTipText     =   "Chama tabela"
      Top             =   495
      Width           =   375
   End
   Begin VB.CommandButton btnF3Data 
      BackColor       =   &H00C0FFFF&
      Caption         =   "F3"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   2355
      Style           =   1  'Graphical
      TabIndex        =   13
      ToolTipText     =   "Chama tabela"
      Top             =   495
      Width           =   375
   End
   Begin VB.CommandButton btnExcluir 
      Height          =   375
      Left            =   6068
      Picture         =   "AH.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Exclui registro"
      Top             =   6795
      Width           =   375
   End
   Begin VB.Frame Frame1 
      Caption         =   "Ordem"
      Height          =   735
      Left            =   2670
      TabIndex        =   0
      Top             =   5955
      Width           =   6540
      Begin VB.OptionButton Option3 
         Caption         =   "ODS"
         Height          =   225
         Left            =   5010
         TabIndex        =   10
         Top             =   330
         Width           =   1110
      End
      Begin VB.OptionButton Option2 
         Caption         =   "Registro"
         Height          =   270
         Left            =   2730
         TabIndex        =   9
         Top             =   285
         Value           =   -1  'True
         Width           =   1050
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Data"
         Height          =   225
         Left            =   405
         TabIndex        =   8
         Top             =   270
         Width           =   915
      End
   End
   Begin VB.CommandButton btnProcurarTudo 
      Height          =   375
      Left            =   4260
      Picture         =   "AH.frx":0172
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Filtra"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnUltimoReg 
      Height          =   375
      Left            =   5693
      Picture         =   "AH.frx":02E4
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Último registro"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnAvancaReg 
      Height          =   375
      Left            =   5333
      Picture         =   "AH.frx":03E6
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Avança um registro"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnVoltaReg 
      Height          =   375
      Left            =   4973
      Picture         =   "AH.frx":0558
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Volta um registro"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnPrimeiroReg 
      Height          =   375
      Left            =   4613
      Picture         =   "AH.frx":06CA
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Primeiro registro"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnHelp 
      Height          =   375
      Left            =   6788
      Picture         =   "AH.frx":07CC
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Ajuda"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnSair 
      Height          =   375
      Left            =   6428
      Picture         =   "AH.frx":093E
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
      Bindings        =   "AH.frx":0A40
      Height          =   5310
      Left            =   900
      TabIndex        =   12
      Top             =   285
      Width           =   10050
      _ExtentX        =   17727
      _ExtentY        =   9366
      _Version        =   393216
      AllowUpdate     =   -1  'True
      HeadLines       =   1
      RowHeight       =   15
      TabAction       =   2
      WrapCellPointer =   -1  'True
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
      ColumnCount     =   6
      BeginProperty Column00 
         DataField       =   "DATA"
         Caption         =   "Data"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd/MM/yy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   3
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "REGISTRO"
         Caption         =   "Registro"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column02 
         DataField       =   "ODS"
         Caption         =   "ODS"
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
         DataField       =   "EQUIPAMENTO"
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
      BeginProperty Column04 
         DataField       =   "HN"
         Caption         =   "HN"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "0,00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   1
         EndProperty
      EndProperty
      BeginProperty Column05 
         DataField       =   "HE"
         Caption         =   "HE"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "0,00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   1
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
         BeginProperty Column02 
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   2712,097
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   1105,798
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   1121,26
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmAH"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub btnexcluir_Click()
    If MsgBox("Você deseja realmente excluir um registro", vbOKCancel, "Atenção!") = vbOK Then
        Adodc1.Recordset.Delete
        Adodc1.Refresh
    End If
End Sub

'Private Sub btnF3Data_Click()
'    If DataGrid1.Columns(1).Text <> "" Then
'        Calendar1.Value = DataGrid1.Columns(1).Text
'    End If
'
'    Calendar1.Visible = True
'    Calendar1.SetFocus
'End Sub

Private Sub btnF3Equip_Click()
    frmF3.lblTabela.Caption = "CEM - ODS"
    frmF3.chkAjustar.Value = 1
    
    If Not IsNull(Adodc1.Recordset.Fields("EQUIPAMENTO").Value) Then
        frmF3.edProcura.Text = Adodc1.Recordset.Fields("EQUIPAMENTO").Value
    End If
    
    'frmF3.Adodc1.RecordSource = "SELECT EQ.COD_EQUIP, EQ.EQUIPAMENTO, EQ.ESTRUTURA, EQ.UNIDADE FROM EQUIPAMENTOS EQ WHERE EQ.ESTRUTURA  = '" & cEstrut & "' AND EQ.UNIDADE = '" & cUnidade & "' ORDER BY EQ.EQUIPAMENTO"
    frmF3.Adodc1.RecordSource = "SELECT EQ.COD_EQUIP, EQ.EQUIPAMENTO, EQ.ESTRUTURA, EQ.UNIDADE FROM EQUIPAMENTOS EQ ORDER BY EQ.EQUIPAMENTO"
    frmF3.Adodc1.Refresh
    
    frmF3.Show vbModal, Me
    If lOk Then
        Adodc1.Recordset.Fields("EQUIPAMENTO").Value = cRetorno1
    End If
End Sub

Private Sub btnF3ODS_Click()
    frmF3.lblTabela.Caption = "CEM - ODS"
    frmF3.chkAjustar.Value = 1
    If Not IsNull(Adodc1.Recordset.Fields("ODS").Value) Then
        frmF3.edProcura.Text = Adodc1.Recordset.Fields("ODS").Value
    End If
    frmF3.Adodc1.RecordSource = "SELECT ODS, CLIENTE, COD_EQUIP FROM ODS  ORDER BY ODS"
    frmF3.Adodc1.Refresh
    
    frmF3.Show vbModal, Me
    If lOk Then
        Adodc1.Recordset.Fields("ODS").Value = cRetorno1
    End If
End Sub

Private Sub btnF3Registro_Click()
    frmF3.lblTabela.Caption = "CEM - Pessoal"
    frmF3.chkAjustar.Value = 1
    If Not IsNull(Adodc1.Recordset.Fields("REGISTRO").Value) Then
        frmF3.edProcura.Text = Adodc1.Recordset.Fields("REGISTRO").Value
    End If
    frmF3.Adodc1.RecordSource = "SELECT REGISTRO, NOME, CARGO FROM PESSOAL WHERE [SAÍDA] IS NULL ORDER BY SIGLA"
    frmF3.Adodc1.Refresh
    
    frmF3.Show vbModal, Me
    If lOk Then
        Adodc1.Recordset.Fields("REGISTRO").Value = cRetorno1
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

'Private Sub Calendar1_DblClick()
'    DataGrid1.Columns(0).Text = Calendar1.Value
'    DataGrid1.SetFocus
'    Calendar1_LostFocus
'End Sub

'Private Sub Calendar1_LostFocus()
'    DataGrid1.Columns(0).Text = Calendar1.Value
'    Calendar1.Visible = False
'End Sub

Private Sub DataGrid1_Click()
On Error GoTo Err_Sub
    'Tentei verificar a posição do registro, mas os eventos não respondem de forma
    'satisfatória, por isso controlo nos botões
    btnAvancaReg.Enabled = True
    btnVoltaReg.Enabled = True
    
Exit_Sub:
    Exit Sub

Err_Sub:
    Resume Exit_Sub
End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case vbKeyEscape
            Unload Me
        Case vbKeyReturn
            SendKeys "{Tab}"
            KeyCode = 0
    End Select
End Sub

Private Sub DataGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    btnF3Data.Top = DataGrid1.Top + (236 * (DataGrid1.Row + 1))
    btnF3Registro.Top = btnF3Data.Top
    btnF3ODS.Top = btnF3Data.Top
    btnF3Equip.Top = btnF3Data.Top
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case vbKeyEscape
            Unload Me
    End Select
End Sub

Private Sub Form_Load()
    Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
    Adodc1.ConnectionString = cStringConnect
    Adodc1.RecordSource = "Select * From APROPRIAÇÃO order by Registro,Data,ODS"
    cOrdem = "Registro,Data,ODS"
    
    Adodc1.Refresh
    Adodc1.Recordset.MoveLast
    
    btnF3Data.Top = DataGrid1.Top + (236 * (DataGrid1.Row + 1))
    btnF3Registro.Top = btnF3Data.Top
    btnF3ODS.Top = btnF3Data.Top
    btnF3Equip.Top = btnF3Data.Top
    
    cFiltroOriginal = Me.Adodc1.RecordSource
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
End Sub

Private Sub Option1_Click()
    Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
    cOrdem = "Registro,Data,ODS"
    Me.Adodc1.RecordSource = "Select * From APROPRIAÇÃO order by Data,Registro,ODS"
    Me.Adodc1.Refresh
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
End Sub

Private Sub Option2_Click()
    Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
    cOrdem = "Registro,Data,ODS"
    Me.Adodc1.RecordSource = "Select * From APROPRIAÇÃO order by Registro,Data,ODS"
    Me.Adodc1.Refresh
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
End Sub

Private Sub Option3_Click()
    Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
    cOrdem = "ODS,Data,Registro"
    Me.Adodc1.RecordSource = "Select * From APROPRIAÇÃO order by ODS,Data,Registro"
    Me.Adodc1.Refresh
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
End Sub
