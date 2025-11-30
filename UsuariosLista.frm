VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmUsuariosLista 
   Caption         =   "Usuarios"
   ClientHeight    =   7215
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11880
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   7215
   ScaleWidth      =   11880
   StartUpPosition =   2  'CenterScreen
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "UsuariosLista.frx":0000
      Height          =   6615
      Left            =   0
      TabIndex        =   13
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
      ColumnCount     =   7
      BeginProperty Column00 
         DataField       =   "SIGLA"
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
      BeginProperty Column01 
         DataField       =   "NOME"
         Caption         =   "Nome"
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
         DataField       =   "NIVEL"
         Caption         =   "Nível"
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
         DataField       =   "ALTERAR"
         Caption         =   "Alterar"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   5
            Format          =   ""
            HaveTrueFalseNull=   1
            TrueValue       =   "Sim"
            FalseValue      =   "Não"
            NullValue       =   "Não"
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   7
         EndProperty
      EndProperty
      BeginProperty Column04 
         DataField       =   "INCLUIR"
         Caption         =   "Incluir"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   5
            Format          =   ""
            HaveTrueFalseNull=   1
            TrueValue       =   "Sim"
            FalseValue      =   "Não"
            NullValue       =   "Não"
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   7
         EndProperty
      EndProperty
      BeginProperty Column05 
         DataField       =   "EXCLUIR"
         Caption         =   "Excluir"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   5
            Format          =   ""
            HaveTrueFalseNull=   1
            TrueValue       =   "Sim"
            FalseValue      =   "Não"
            NullValue       =   "Não"
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   7
         EndProperty
      EndProperty
      BeginProperty Column06 
         DataField       =   "GRUPOS"
         Caption         =   "Pertencente ao grupo"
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
            ColumnWidth     =   705,26
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   3929,953
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   629,858
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   615,118
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   585,071
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   689,953
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   4064,882
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton btnUltimoReg 
      Height          =   375
      Left            =   6210
      Picture         =   "UsuariosLista.frx":0015
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Último registro"
      Top             =   6840
      Width           =   375
   End
   Begin VB.CommandButton btnAvancaReg 
      Height          =   375
      Left            =   5835
      Picture         =   "UsuariosLista.frx":0117
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Avança um registro"
      Top             =   6840
      Width           =   375
   End
   Begin VB.CommandButton btnVoltaReg 
      Height          =   375
      Left            =   5475
      Picture         =   "UsuariosLista.frx":0289
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Volta um registro"
      Top             =   6840
      Width           =   375
   End
   Begin VB.CommandButton btnPrimeiroReg 
      Height          =   375
      Left            =   5100
      Picture         =   "UsuariosLista.frx":03FB
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Primeiro registro"
      Top             =   6840
      Width           =   375
   End
   Begin VB.CommandButton btnNovoReg 
      Height          =   375
      Left            =   6555
      Picture         =   "UsuariosLista.frx":04FD
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Novo registro"
      Top             =   6840
      Width           =   375
   End
   Begin VB.CommandButton btnHelp 
      Height          =   375
      Left            =   7995
      Picture         =   "UsuariosLista.frx":05FF
      Style           =   1  'Graphical
      TabIndex        =   12
      ToolTipText     =   "Ajuda"
      Top             =   6840
      Width           =   375
   End
   Begin VB.CommandButton btnSair 
      Height          =   375
      Left            =   7635
      Picture         =   "UsuariosLista.frx":0771
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Sai"
      Top             =   6840
      Width           =   375
   End
   Begin VB.CommandButton btnExcluir 
      Height          =   375
      Left            =   7275
      Picture         =   "UsuariosLista.frx":0873
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Exclui registro"
      Top             =   6840
      Width           =   375
   End
   Begin VB.CommandButton btnAlterar 
      Height          =   375
      Left            =   6930
      Picture         =   "UsuariosLista.frx":09E5
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Altera registro"
      Top             =   6855
      Width           =   375
   End
   Begin VB.CommandButton btnVisualizar 
      Height          =   375
      Left            =   4740
      Picture         =   "UsuariosLista.frx":0AE7
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Visualiza"
      Top             =   6840
      Width           =   375
   End
   Begin VB.CommandButton btnProcurarTudo 
      Height          =   375
      Left            =   4380
      Picture         =   "UsuariosLista.frx":0C59
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Filtra"
      Top             =   6840
      Width           =   375
   End
   Begin VB.CommandButton btnLocalizar 
      Height          =   375
      Left            =   4005
      Picture         =   "UsuariosLista.frx":0DCB
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Pesquisa código"
      Top             =   6840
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
      Left            =   8760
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
      Caption         =   "Sigla"
      Height          =   375
      Left            =   2535
      TabIndex        =   14
      Top             =   6840
      Width           =   795
   End
End
Attribute VB_Name = "frmUsuariosLista"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Adodc1_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
    If cOperacao <> "Incluir" And Not Adodc1.Recordset.EOF Then
        edProcura.Text = Adodc1.Recordset.Fields("Sigla").Value
    End If
End Sub

Private Sub btnAlterar_Click()
    Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
    cOperacao = "Alterar"
    frmUsuariosVisual.Show vbModal, Me
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
End Sub

Private Sub btnExcluir_Click()
    MsgBox "Você deve Incluir e Excluir usuários pelo módulo 'Pessoal'"
End Sub

Private Sub btnLocalizar_Click()
On Error GoTo Err_btnLocalizarReg_Click
    Dim cPesq As String
    
    If IsNull(edProcura) Then
        MsgBox "Desculpe-me, mas você não digitou o número da Sigla p/ eu procurar"
        edProcura.SetFocus
    Else
        cPesq = edProcura.Text
        Adodc1.Recordset.Find "Sigla ='" & cPesq & "'", , , 1
        
        If Adodc1.Recordset.EOF Then
            MsgBox "Desculpe-me, mas não pude localizar a Sigla " & edProcura.Text
            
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
    MsgBox "Você deve Incluir e Excluir usuários pelo módulo 'Pessoal'"
End Sub

Private Sub btnPrimeiroReg_Click()
    Adodc1.Recordset.MoveFirst
    btnAvancaReg.Enabled = True
    btnVoltaReg.Enabled = False
End Sub

Private Sub btnProcurarTudo_Click()
    cTabela = "Pessoal"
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
    Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
    cOperacao = "Visualizar"
    
    frmUsuariosVisual.Show vbModal, Me
    
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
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
    
    If cUsuario = "Admin" Then      'Mostra todos
        Adodc1.RecordSource = "Select * From PESSOAL WHERE [SAÍDA] IS NULL order by SIGLA"
    Else                            'Mostra apenas o usuário corrente
        Adodc1.RecordSource = "Select * From PESSOAL Where SIGLA= '" & cUsuario & "'"
    End If
    
    Adodc1.Refresh
    cFiltroOriginal = Me.Adodc1.RecordSource
End Sub
