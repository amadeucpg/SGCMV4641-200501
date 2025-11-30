VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmPessoalApontamentosLista 
   Caption         =   "Apontamentos"
   ClientHeight    =   7215
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11880
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   7620
   ScaleMode       =   0  'User
   ScaleWidth      =   12000
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnUltimoReg 
      Height          =   375
      Left            =   6240
      Picture         =   "PessoalApontamentosLista.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   14
      ToolTipText     =   "Último registro"
      Top             =   6825
      Width           =   375
   End
   Begin VB.CommandButton btnAvancaReg 
      Height          =   375
      Left            =   5880
      Picture         =   "PessoalApontamentosLista.frx":0102
      Style           =   1  'Graphical
      TabIndex        =   13
      ToolTipText     =   "Avança um registro"
      Top             =   6825
      Width           =   375
   End
   Begin VB.CommandButton btnVoltaReg 
      Height          =   375
      Left            =   5520
      Picture         =   "PessoalApontamentosLista.frx":0274
      Style           =   1  'Graphical
      TabIndex        =   12
      ToolTipText     =   "Volta um registro"
      Top             =   6825
      Width           =   375
   End
   Begin VB.CommandButton btnPrimeiroReg 
      Height          =   375
      Left            =   5145
      Picture         =   "PessoalApontamentosLista.frx":03E6
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Primeiro registro"
      Top             =   6825
      Width           =   375
   End
   Begin VB.CommandButton btnNovoReg 
      Height          =   375
      Left            =   6600
      Picture         =   "PessoalApontamentosLista.frx":04E8
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Novo registro"
      Top             =   6825
      Width           =   375
   End
   Begin VB.CommandButton btnHelp 
      Height          =   375
      Left            =   8040
      Picture         =   "PessoalApontamentosLista.frx":05EA
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Ajuda"
      Top             =   6825
      Width           =   375
   End
   Begin VB.CommandButton btnSair 
      Height          =   375
      Left            =   7680
      Picture         =   "PessoalApontamentosLista.frx":075C
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Sai"
      Top             =   6825
      Width           =   375
   End
   Begin VB.CommandButton btnExcluir 
      Height          =   375
      Left            =   7320
      Picture         =   "PessoalApontamentosLista.frx":085E
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Exclui registro"
      Top             =   6825
      Width           =   375
   End
   Begin VB.CommandButton btnAlterar 
      Height          =   375
      Left            =   6960
      Picture         =   "PessoalApontamentosLista.frx":09D0
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Altera registro"
      Top             =   6825
      Width           =   375
   End
   Begin VB.CommandButton btnVisualizar 
      Height          =   375
      Left            =   4770
      Picture         =   "PessoalApontamentosLista.frx":0AD2
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Visualiza"
      Top             =   6825
      Width           =   375
   End
   Begin VB.CommandButton btnProcurarTudo 
      Height          =   375
      Left            =   4425
      Picture         =   "PessoalApontamentosLista.frx":0C44
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Filtra"
      Top             =   6825
      Width           =   375
   End
   Begin VB.CommandButton btnLocalizar 
      Height          =   375
      Left            =   4050
      Picture         =   "PessoalApontamentosLista.frx":0DB6
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Pesquisa código"
      Top             =   6825
      Width           =   375
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "PessoalApontamentosLista.frx":0F28
      Height          =   6615
      Left            =   15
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
      ColumnCount     =   8
      BeginProperty Column00 
         DataField       =   "REGISTRO"
         Caption         =   "Registro"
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
         DataField       =   "DATA"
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
         DataField       =   "CODVERIF"
         Caption         =   "Cód. Verif."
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
         DataField       =   "CODRH"
         Caption         =   "Cód. RH"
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
         DataField       =   "HORAI"
         Caption         =   "Hora Inicial"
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
         DataField       =   "HORAF"
         Caption         =   "Hora Final"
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
         DataField       =   "AUTORIZADO"
         Caption         =   "Autorizado por"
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
         DataField       =   "OBS"
         Caption         =   "Obervação"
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
            ColumnWidth     =   984,968
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   1166,5
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   818,325
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   772,513
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   969,506
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   969,506
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   1136,149
         EndProperty
         BeginProperty Column07 
            ColumnWidth     =   4651,682
         EndProperty
      EndProperty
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
      Left            =   8730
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
      Caption         =   "Registro"
      Height          =   375
      Left            =   2490
      TabIndex        =   1
      Top             =   6840
      Width           =   795
   End
End
Attribute VB_Name = "frmPessoalApontamentosLista"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Adodc1_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
    If cOperacao <> "Incluir" And Not Adodc1.Recordset.EOF Then
        edProcura.Text = Adodc1.Recordset.Fields("REGISTRO").Value
    End If
End Sub

Private Sub btnAlterar_Click()
    If VerComando(Me.Name & ".Open", "A", True) Then
        Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
        frmPessoalApontamentosVisual.Show vbModal, Me
        Screen.MousePointer = vbDefault 'vbDefault vbHourglass
    End If
End Sub

Private Sub btnExcluir_Click()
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
        MsgBox "Desculpe-me, mas você não digitou o número do REGISTRO p/ eu procurar"
        edProcura.SetFocus
    Else
        cPesq = edProcura.Text
        Adodc1.Recordset.Find "REGISTRO ='" & cPesq & "'", , , 1
        
        If Adodc1.Recordset.EOF Then
            MsgBox "Desculpe-me, mas não pude localizar o REGISTRO " & edProcura.Text
            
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
        frmPessoalApontamentosVisual.Show vbModal, Me
        Screen.MousePointer = vbDefault 'vbDefault vbHourglass
    End If
End Sub

Private Sub btnPrimeiroReg_Click()
    Adodc1.Recordset.MoveFirst
    btnAvancaReg.Enabled = True
    btnVoltaReg.Enabled = False
End Sub

Private Sub btnProcurarTudo_Click()
    cTabela = "Apontamentos"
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

Private Sub btnVisualizar_Click()
On Error GoTo Err_btnVisualizar_Click
    If VerComando(Me.Name & ".Open", "V", True) Then
        Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
        frmPessoalApontamentosVisual.Show vbModal, Me
            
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
            btnVisualizar_Click
        Case vbKeyEscape
                Unload Me
    End Select
End Sub

Private Sub Form_Load()
    Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
    
    Adodc1.ConnectionString = cStringConnect
    Adodc1.RecordSource = "Select * From Apontamentos order by REGISTRO"
    Adodc1.Refresh
    cFiltroOriginal = Me.Adodc1.RecordSource
    
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
End Sub
