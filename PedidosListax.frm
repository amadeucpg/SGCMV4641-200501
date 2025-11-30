VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmPedidosListax 
   Caption         =   "Pedidos"
   ClientHeight    =   7215
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11880
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7215
   ScaleWidth      =   11880
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnCriaODS 
      Height          =   375
      Left            =   6878
      Picture         =   "PedidosListax.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Cria ODS"
      Top             =   6810
      Width           =   375
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "PedidosListax.frx":034E
      Height          =   6615
      Left            =   0
      TabIndex        =   15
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
      ColumnCount     =   9
      BeginProperty Column00 
         DataField       =   "PEDIDO"
         Caption         =   "Pedido"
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
         DataField       =   "ODS_GERADA"
         Caption         =   "ODS gerada"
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
         DataField       =   "areaacionada"
         Caption         =   "Setor"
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
         DataField       =   "deptosolicitante"
         Caption         =   "Departamento"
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
         DataField       =   "emissao"
         Caption         =   "Emissão"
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
         DataField       =   "DATAPI"
         Caption         =   "Prev. Iní."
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
         DataField       =   "DATAPT"
         Caption         =   "Prev. Término"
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
         DataField       =   "DATARR"
         Caption         =   "Rec. Relatório"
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
         DataField       =   "descricao"
         Caption         =   "Descrição do Serviço"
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
            ColumnWidth     =   1049,953
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   705,26
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1110,047
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   1065,26
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   1140,095
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   1110,047
         EndProperty
         BeginProperty Column07 
            ColumnWidth     =   1170,142
         EndProperty
         BeginProperty Column08 
            ColumnWidth     =   3929,953
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton btnLocalizar 
      Height          =   375
      Left            =   4253
      Picture         =   "PedidosListax.frx":0363
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Pesquisa código"
      Top             =   6810
      Width           =   375
   End
   Begin VB.CommandButton btnProcurarTudo 
      Height          =   375
      Left            =   4628
      Picture         =   "PedidosListax.frx":04D5
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Filtra"
      Top             =   6810
      Width           =   375
   End
   Begin VB.CommandButton btnVisualizar 
      Height          =   375
      Left            =   5003
      Picture         =   "PedidosListax.frx":0647
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Visualiza"
      Top             =   6810
      Width           =   375
   End
   Begin VB.CommandButton btnAlterar 
      Height          =   375
      Left            =   465
      Picture         =   "PedidosListax.frx":07B9
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Altera registro"
      Top             =   6690
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.CommandButton btnExcluir 
      Enabled         =   0   'False
      Height          =   375
      Left            =   840
      Picture         =   "PedidosListax.frx":08BB
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Exclui registro"
      Top             =   6690
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.CommandButton btnSair 
      Height          =   375
      Left            =   7253
      Picture         =   "PedidosListax.frx":0A2D
      Style           =   1  'Graphical
      TabIndex        =   12
      ToolTipText     =   "Sai"
      Top             =   6810
      Width           =   375
   End
   Begin VB.CommandButton btnHelp 
      Height          =   375
      Left            =   1215
      Picture         =   "PedidosListax.frx":0B2F
      Style           =   1  'Graphical
      TabIndex        =   13
      ToolTipText     =   "Ajuda"
      Top             =   6690
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.CommandButton btnNovoReg 
      Height          =   375
      Left            =   90
      Picture         =   "PedidosListax.frx":0CA1
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Novo registro"
      Top             =   6690
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.CommandButton btnPrimeiroReg 
      Height          =   375
      Left            =   5378
      Picture         =   "PedidosListax.frx":0DA3
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Primeiro registro"
      Top             =   6810
      Width           =   375
   End
   Begin VB.CommandButton btnVoltaReg 
      Height          =   375
      Left            =   5753
      Picture         =   "PedidosListax.frx":0EA5
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Volta um registro"
      Top             =   6810
      Width           =   375
   End
   Begin VB.CommandButton btnAvancaReg 
      Height          =   375
      Left            =   6128
      Picture         =   "PedidosListax.frx":1017
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Avança um registro"
      Top             =   6810
      Width           =   375
   End
   Begin VB.CommandButton btnUltimoReg 
      Height          =   375
      Left            =   6503
      Picture         =   "PedidosListax.frx":1189
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Último registro"
      Top             =   6810
      Width           =   375
   End
   Begin VB.TextBox edProcura 
      Height          =   285
      Left            =   2895
      TabIndex        =   0
      Text            =   "1"
      Top             =   6810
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
   Begin VB.Label lblDepPedido 
      Caption         =   "Pedido"
      Height          =   375
      Left            =   1770
      TabIndex        =   14
      Top             =   6810
      Width           =   1020
   End
End
Attribute VB_Name = "frmPedidosListax"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Adodc1_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
    If cOperacao <> "Incluir" And Not Adodc1.Recordset.EOF Then
        edProcura.Text = Adodc1.Recordset.Fields("Pedido").Value
    End If
End Sub

Private Sub btnAlterar_Click()
    If Not EmUso("" & Adodc1.Recordset.Fields("SIGLA").Value, Adodc1) Then
        If VerComando(Me.Name & ".Open", "A", True) Then
            Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
            frmPedidosVisual.Show vbModal, Me
            Adodc1.Recordset.Fields("SIGLA").Value = ""
            Adodc1.Recordset.Update
        End If
    End If
End Sub

Private Sub btnCriaODS_Click()
On Error GoTo Err_Sub
    If Adodc1.Recordset.Fields("LIBERADO").Value = 0 Then
        MsgBox "Este pedido não está liberado p/ ser criada ODS"
        Exit Sub
    End If
    
    If IsNull(Adodc1.Recordset.Fields("ODS_GERADA").Value) Then
        If VerComando(Me.Name & ".CriarODS", "I", True) Then
            Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
            
            If MsgBox("Você deseja realmente criar uma ODS com base no PEDIDO n° " & DataGrid1.Columns(0) & " ?", vbOKCancel, "Atenção!") = vbCancel Then
                Screen.MousePointer = vbDefault 'vbDefault vbHourglass
                Exit Sub
            End If
            
            'Grava os dados do cabeçalho da ODS
            frmOdsVisual.Adodc1.Recordset.Fields("PEDN") = frmPedidosLista.Adodc1.Recordset.Fields("PEDIDO")
            
            'Devido aos pedidos antigos...
            If IsNull(frmPedidosLista.Adodc1.Recordset.Fields("DATAPI").Value) Then
                frmOdsVisual.Adodc1.Recordset.Fields("PIC") = Date + 30
            Else
                frmOdsVisual.Adodc1.Recordset.Fields("PIC") = frmPedidosLista.Adodc1.Recordset.Fields("DATAPI").Value
            End If
            If IsNull(frmPedidosLista.Adodc1.Recordset.Fields("DATAPI").Value) Then
                frmOdsVisual.Adodc1.Recordset.Fields("PFECH").Value = Date + 30
            Else
                frmOdsVisual.Adodc1.Recordset.Fields("PFECH").Value = frmPedidosLista.Adodc1.Recordset.Fields("DATAPT").Value
            End If
            
            frmOdsVisual.Adodc1.Recordset.Fields("DESC1").Value = frmPedidosLista.Adodc1.Recordset.Fields("descricao").Value & vbCrLf & "OBSERVAÇÕES:- " & frmPedidosLista.Adodc1.Recordset.Fields("situacao").Value
            frmOdsVisual.Adodc1.Recordset.Fields("MANUTENÇÃO").Value = frmPedidosLista.Adodc1.Recordset.Fields("classificacao").Value
            frmOdsVisual.Adodc1.Recordset.Fields("CLIENTE").Value = "EMAE"
            frmOdsVisual.Adodc1.Recordset.Fields("ARQUIVO").Value = frmPedidosLista.Adodc1.Recordset.Fields("areaacionada").Value
            frmOdsVisual.Adodc1.Recordset.Fields("PEDS").Value = frmPedidosLista.Adodc1.Recordset.Fields("deptosolicitante").Value
            frmOdsVisual.Adodc1.Recordset.Fields("INFORMAÇÃO").Value = frmPedidosLista.Adodc1.Recordset.Fields("informacao").Value
            frmOdsVisual.Adodc1.Recordset.Fields("TELE").Value = frmPedidosLista.Adodc1.Recordset.Fields("Telefone").Value
            frmOdsVisual.Adodc1.Recordset.Fields("RAMAL").Value = frmPedidosLista.Adodc1.Recordset.Fields("RAMAL").Value
            frmOdsVisual.Adodc1.Recordset.Fields("PRIORIDADE").Value = frmPedidosLista.Adodc1.Recordset.Fields("Prioridade").Value
            frmOdsVisual.Adodc1.Recordset.Fields("USINA").Value = frmPedidosLista.Adodc1.Recordset.Fields("estrutura").Value
            frmOdsVisual.Adodc1.Recordset.Fields("UNIDADE").Value = frmPedidosLista.Adodc1.Recordset.Fields("UNIDADE").Value
            frmOdsVisual.Adodc1.Recordset.Fields("COD_EQUIP").Value = frmPedidosLista.Adodc1.Recordset.Fields("COD_EQUIPA").Value
            frmOdsVisual.Adodc1.Recordset.Fields("EQUIPAMENTO").Value = frmPedidosLista.Adodc1.Recordset.Fields("EQUIPAMENTO").Value
            
            Screen.MousePointer = vbDefault 'vbDefault vbHourglass
            frmOdsVisual.Show vbModal, Me
        End If
    Else
        MsgBox "Desculpe-me, mas esse pedido já foi convertido em ODS"
    End If
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
    
Exit_Sub:
    Exit Sub

Err_Sub:
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
    MsgBox Err.Description
    Resume Exit_Sub
    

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
        MsgBox "Desculpe-me, mas você não digitou o número do Pedido p/ eu procurar"
        edProcura.SetFocus
    Else
        cPesq = edProcura.Text
        Adodc1.Recordset.Find "Pedido ='" & cPesq & "'", , , 1
        
        If Adodc1.Recordset.EOF Then
            MsgBox "Desculpe-me, mas não pude localizar o Pedido " & edProcura.Text
            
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
        frmPedidosVisual.Show vbModal, Me
    End If
End Sub

Private Sub btnODS_Click()

End Sub

Private Sub btnPrimeiroReg_Click()
    Adodc1.Recordset.MoveFirst
    btnAvancaReg.Enabled = True
    btnVoltaReg.Enabled = False
End Sub

Private Sub btnProcurarTudo_Click()
    cTabela = "Pedidos"
    Set oObjeto = Me.Adodc1
    
    frmFiltro.Show vbModal, Me
End Sub

Private Sub btnVoltaReg_Click()
    If Not Adodc1.Recordset.AbsolutePosition <> adPosBOF Then
        Adodc1.Recordset.MovePrevious
        btnAvancaReg.Enabled = True
    Else
        btnPrimeiroReg_Click
    End If
End Sub

Private Sub btnAvancaReg_Click()
    If Adodc1.Recordset.AbsolutePosition <> adPosEOF Then
        Adodc1.Recordset.MoveNext
        btnVoltaReg.Enabled = True
    Else
        btnUltimoReg_Click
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
        
        frmPedidosVisual.Show vbModal, Me
    End If
    
Exit_btnVisualizar_Click:
    Exit Sub

Err_btnVisualizar_Click:
    MsgBox Err.Description
    Resume Exit_btnVisualizar_Click

End Sub

Private Sub CriaODS_Click()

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
    lblDepPedido.Caption = "Pedidos " & cDepPedido
    'sql
    Adodc1.RecordSource = "SELECT * FROM pedidoslt WHERE deptosolicitante='" & cDepPedido & "' and liberado <> 0" & " ORDER BY PEDIDO"
    Adodc1.Refresh
    cFiltroOriginal = Me.Adodc1.RecordSource
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
End Sub
