VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmGuiasLista 
   Caption         =   "Guia de Entrega de Serviços"
   ClientHeight    =   7635
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11850
   Icon            =   "GuiasLista.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7635
   ScaleWidth      =   11850
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame frmFiltros 
      Caption         =   "Filtros"
      Height          =   1815
      Left            =   120
      TabIndex        =   7
      Top             =   5280
      Width           =   11655
      Begin VB.Frame Frame8 
         Caption         =   "Data do envio"
         Height          =   855
         Left            =   7680
         TabIndex        =   29
         Top             =   840
         Width           =   2265
         Begin VB.OptionButton optTodasAbertura 
            Caption         =   "Todas"
            Height          =   255
            Left            =   120
            TabIndex        =   31
            Top             =   170
            Value           =   -1  'True
            Width           =   855
         End
         Begin VB.OptionButton optPorPeriodoAbertura 
            Caption         =   "Por periodo"
            Height          =   255
            Left            =   960
            TabIndex        =   30
            Top             =   170
            Width           =   1215
         End
         Begin MSComCtl2.DTPicker dtpFimAbertura 
            Height          =   255
            Left            =   1140
            TabIndex        =   32
            Top             =   525
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   450
            _Version        =   393216
            CustomFormat    =   "dd/MM/yy"
            Format          =   2818051
            CurrentDate     =   39736
         End
         Begin MSComCtl2.DTPicker dtpInicioAbertura 
            Height          =   255
            Left            =   45
            TabIndex        =   33
            Top             =   525
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   450
            _Version        =   393216
            CustomFormat    =   "dd/MM/yy"
            Format          =   2818051
            CurrentDate     =   39736
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Responsavel"
         Height          =   615
         Left            =   6285
         TabIndex        =   27
         Top             =   840
         Width           =   1335
         Begin VB.ComboBox cboResponsavel 
            Height          =   315
            ItemData        =   "GuiasLista.frx":08CA
            Left            =   120
            List            =   "GuiasLista.frx":08CC
            Sorted          =   -1  'True
            TabIndex        =   28
            Text            =   "Todos"
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Classificação"
         Height          =   615
         Left            =   4155
         TabIndex        =   25
         Top             =   840
         Width           =   2055
         Begin VB.ComboBox cboClassificacao 
            Height          =   315
            ItemData        =   "GuiasLista.frx":08CE
            Left            =   120
            List            =   "GuiasLista.frx":08D0
            Sorted          =   -1  'True
            TabIndex        =   26
            Text            =   "Todos"
            Top             =   240
            Width           =   1815
         End
      End
      Begin VB.CommandButton btnImprimir 
         Caption         =   "Visualizar impressão"
         Height          =   495
         Left            =   10080
         MaskColor       =   &H8000000F&
         Style           =   1  'Graphical
         TabIndex        =   23
         Top             =   1170
         UseMaskColor    =   -1  'True
         Width           =   1455
      End
      Begin VB.CommandButton btnLimparFiltros 
         Caption         =   "Limpar filtros"
         Height          =   375
         Left            =   10080
         MaskColor       =   &H8000000F&
         Style           =   1  'Graphical
         TabIndex        =   22
         Top             =   765
         UseMaskColor    =   -1  'True
         Width           =   1455
      End
      Begin VB.CommandButton btnAplicarFiltro 
         Caption         =   "Aplicar filtros"
         Height          =   375
         Left            =   10080
         MaskColor       =   &H8000000F&
         Style           =   1  'Graphical
         TabIndex        =   21
         Top             =   360
         UseMaskColor    =   -1  'True
         Width           =   1455
      End
      Begin VB.Frame Frame1 
         Caption         =   "Situação"
         Height          =   615
         Left            =   5250
         TabIndex        =   16
         Top             =   240
         Width           =   4695
         Begin VB.OptionButton optEmAnalize 
            Caption         =   "Em analise"
            Height          =   195
            Left            =   1140
            TabIndex        =   20
            Top             =   240
            Width           =   1095
         End
         Begin VB.OptionButton optAceitas 
            Caption         =   "Aceitas"
            Height          =   195
            Left            =   2370
            TabIndex        =   19
            Top             =   240
            Width           =   855
         End
         Begin VB.OptionButton optRecusadas 
            Caption         =   "Recusadas"
            Height          =   195
            Left            =   3360
            TabIndex        =   18
            Top             =   240
            Width           =   1215
         End
         Begin VB.OptionButton optSituacaoTodas 
            Caption         =   "Todas"
            Height          =   195
            Left            =   150
            TabIndex        =   17
            Top             =   240
            Value           =   -1  'True
            Width           =   855
         End
      End
      Begin VB.Frame Frame7 
         Caption         =   "Destinatário"
         Height          =   615
         Left            =   120
         TabIndex        =   14
         Top             =   840
         Width           =   3975
         Begin VB.ComboBox cboDestinatario 
            Height          =   315
            ItemData        =   "GuiasLista.frx":08D2
            Left            =   120
            List            =   "GuiasLista.frx":08D4
            Sorted          =   -1  'True
            TabIndex        =   15
            Text            =   "Todos"
            Top             =   240
            Width           =   3735
         End
      End
      Begin VB.Frame Frame9 
         Caption         =   "Estrutura"
         Height          =   615
         Left            =   1830
         TabIndex        =   12
         Top             =   240
         Width           =   1335
         Begin VB.ComboBox cboEstrutura 
            Height          =   315
            ItemData        =   "GuiasLista.frx":08D6
            Left            =   120
            List            =   "GuiasLista.frx":08D8
            Sorted          =   -1  'True
            TabIndex        =   13
            Text            =   "Todos"
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.Frame Frame10 
         Caption         =   "Unidade"
         Height          =   615
         Left            =   3540
         TabIndex        =   10
         Top             =   240
         Width           =   1335
         Begin VB.ComboBox cboUnidade 
            Height          =   315
            ItemData        =   "GuiasLista.frx":08DA
            Left            =   120
            List            =   "GuiasLista.frx":08DC
            Sorted          =   -1  'True
            TabIndex        =   11
            Text            =   "Todos"
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.Frame frmFiltraOds 
         Caption         =   "Ods"
         Height          =   615
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Width           =   1335
         Begin VB.ComboBox cmbPesqOds 
            Height          =   315
            Left            =   120
            TabIndex        =   9
            Text            =   "Todas"
            Top             =   240
            Width           =   1095
         End
      End
   End
   Begin VB.CommandButton btnNavegacao 
      Height          =   375
      Index           =   1
      Left            =   4455
      Picture         =   "GuiasLista.frx":08DE
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Visualizar pedido"
      Top             =   7200
      Width           =   495
   End
   Begin VB.CommandButton btnSair 
      Height          =   375
      Left            =   6930
      Picture         =   "GuiasLista.frx":0A50
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Sair"
      Top             =   7200
      Width           =   495
   End
   Begin VB.CommandButton btnNavegacao 
      Height          =   375
      Index           =   2
      Left            =   4950
      Picture         =   "GuiasLista.frx":0B52
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Primeiro pedido"
      Top             =   7200
      Width           =   495
   End
   Begin VB.CommandButton btnNavegacao 
      Height          =   375
      Index           =   3
      Left            =   5445
      Picture         =   "GuiasLista.frx":0C54
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Volta"
      Top             =   7200
      Width           =   495
   End
   Begin VB.CommandButton btnNavegacao 
      Height          =   375
      Index           =   4
      Left            =   5940
      Picture         =   "GuiasLista.frx":0DC6
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Avança"
      Top             =   7200
      Width           =   495
   End
   Begin VB.CommandButton btnNavegacao 
      Height          =   375
      Index           =   5
      Left            =   6435
      Picture         =   "GuiasLista.frx":0F38
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Último pedido"
      Top             =   7200
      Width           =   495
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   4815
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   11655
      _ExtentX        =   20558
      _ExtentY        =   8493
      _Version        =   393216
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
      ColumnCount     =   10
      BeginProperty Column00 
         DataField       =   "Data"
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
         DataField       =   "PEDN"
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
      BeginProperty Column02 
         DataField       =   "Ods"
         Caption         =   "Ods"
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
         DataField       =   "Usina"
         Caption         =   "Estrutura"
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
      BeginProperty Column05 
         DataField       =   "Equipamento"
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
      BeginProperty Column06 
         DataField       =   "Destinatario"
         Caption         =   "Destinatário"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   "dd/MM/yy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column07 
         DataField       =   "Aceite"
         Caption         =   "Aceite"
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
      BeginProperty Column08 
         DataField       =   "Recusa"
         Caption         =   "Recusa"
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
      BeginProperty Column09 
         DataField       =   "Resp"
         Caption         =   "Responsável"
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
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   2505,26
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   3000,189
         EndProperty
         BeginProperty Column07 
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column08 
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column09 
            ColumnWidth     =   1995,024
         EndProperty
      EndProperty
   End
   Begin VB.Label Label1 
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   8640
      TabIndex        =   24
      Top             =   5040
      Width           =   3015
   End
End
Attribute VB_Name = "frmGuiasLista"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnAplicarFiltro_Click()
On Error GoTo Errado
    Dim strFiltro As String
    
    Me.Caption = "Lista de Guias de Entrega de Serviços "
    strTitulo = ""
    strFiltro = ""
    
    If cmbPesqOds <> "Todas" Then
        strFiltro = strFiltro & "and ods.ods= " & cmbPesqOds
        strTitulo = strTitulo & "/Unidade " & cmbPesqOds
    End If
    
    If cboEstrutura <> "Todos" Then
       strFiltro = strFiltro & "and usina='" & cboEstrutura & "' "
       strTitulo = strTitulo & "/Estrutura " & cboEstrutura
    End If

    If cboUnidade <> "Todos" Then
       strFiltro = strFiltro & "and unidade='" & cboUnidade & "' "
       strTitulo = strTitulo & "/Unidade " & cboUnidade
    End If
    
    If cboClassificacao <> "Todos" Then
       strFiltro = strFiltro & "and [MANUTENÇÃO]='" & cboClassificacao & "' "
       strTitulo = strTitulo & "/Classificação " & cboClassificacao
    End If
    
    If cboResponsavel <> "Todos" Then
       strFiltro = strFiltro & "and ARQUIVO='" & cboResponsavel & "' "
       strTitulo = strTitulo & "/Responsavel " & cboResponsavel
    End If
   
    If optEmAnalize.Value Then
        strFiltro = strFiltro & "and aceite is null and recusa is null "
        strTitulo = strTitulo & "/em analize "
    End If
    
    If optAceitas.Value Then
        strFiltro = strFiltro & "and aceite is not null "
        strTitulo = strTitulo & "/Aceitas "
    End If
    
    If optRecusadas.Value Then
        strFiltro = strFiltro & "and recusa is not null "
        strTitulo = strTitulo & "/Recusadas "
    End If
    

    If cboDestinatario <> "Todos" Then
       strFiltro = strFiltro & " and destinatario='" & cboDestinatario & "'"
       strTitulo = strTitulo & "/" & cboDestinatario
    End If
    
    strDataInicioAbertura = Month(Me.dtpInicioAbertura) & "/" & Day(Me.dtpInicioAbertura) & "/" & Year(Me.dtpInicioAbertura)
    strDataFimAbertura = Month(Me.dtpFimAbertura) & "/" & Day(Me.dtpFimAbertura) & "/" & Year(Me.dtpFimAbertura)
    
    If optPorPeriodoAbertura.Value Then
        strFiltro = strFiltro & " and Data >='" & strDataInicioAbertura & "' AND Data <='" & strDataFimAbertura & "'"
        strTitulo = strTitulo & "/Por periodo de Abertura de " & dtpInicioAbertura & " até " & dtpFimAbertura
    End If

    cFiltro = "where ods.ods <> 0 "

    cFiltro = cFiltro & strFiltro
    
    If rstGuiaEntrega.State = adStateOpen Then rstGuiaEntrega.Close
    
    rstGuiaEntrega.Open cCampos & cTabela & cFiltro & cOrdem, cnn, adOpenKeyset, adLockOptimistic
    Set DataGrid1.DataSource = rstGuiaEntrega
    Label1.Caption = "Total de " & rstGuiaEntrega.RecordCount & " guias de entrega"
    
    If Not rstGuiaEntrega.EOF Or Not rstGuiaEntrega.BOF Then
        rstGuiaEntrega.MoveLast
        Me.Caption = Me.Caption & "/" & strTitulo
    Else
        MsgBox "Não exitem Pedidos com este filtro."
    End If


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnImprimir_Click()

    Set rptListaGuias.DataSource = rstGuiaEntrega
    rptListaGuias.Sections("section2").Controls("lbltitulo").Caption = Me.Caption
    rptListaGuias.Show vbModal, Me

End Sub

Private Sub btnLimparFiltros_Click()

    booLimpar = True
    
    cmbPesqOds = "Todas"
    cboEstrutura = "Todos"
    cboUnidade = "Todos"
    cboDestinatario = "Todos"
    cboResponsavel = "Todos"
    cboClassificacao = "Todos"
    optSituacaoTodas.Value = True
    
    btnAplicarFiltro_Click
    
    booLimpar = False
    

End Sub

Private Sub btnNavegacao_Click(Index As Integer)
On Error GoTo Errado

    With rstGuiaEntrega
        Select Case Index
            Case Is = 1
                booVerguia = True
                frmRelatorioEntrega.Show vbModal, Me
                booVerguia = False
            Case Is = 2 'Primeiro registro
                .MoveFirst
                btnNavegacao(5).Enabled = True
                btnNavegacao(4).Enabled = True
                btnNavegacao(3).Enabled = False
                btnNavegacao(2).Enabled = False
            Case Is = 3 'Volta registro
                .MovePrevious
                If .BOF Then
                    .MoveFirst
                    btnNavegacao(2).Enabled = False
                    btnNavegacao(3).Enabled = False
                Else
                    btnNavegacao(4).Enabled = True
                    btnNavegacao(5).Enabled = True
                End If
        
            Case Is = 4 'Avança registro
                .MoveNext
                If .EOF Then
                    .MoveLast
                    btnNavegacao(4).Enabled = False
                    btnNavegacao(5).Enabled = False
                Else
                    btnNavegacao(2).Enabled = True
                    btnNavegacao(3).Enabled = True
                End If
            Case Is = 5 'Ultimo registro
                .MoveLast
                btnNavegacao(5).Enabled = False
                btnNavegacao(4).Enabled = False
                btnNavegacao(3).Enabled = True
                btnNavegacao(2).Enabled = True
        End Select
    End With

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

Private Sub cboClassificacao_Click()

    If Not booLimpar Then btnAplicarFiltro_Click

End Sub

Private Sub cboDestinatario_Click()

    If Not booLimpar Then btnAplicarFiltro_Click

End Sub

Private Sub cboEstrutura_Click()

    If Not booLimpar Then btnAplicarFiltro_Click

End Sub

Private Sub cboResponsavel_Click()

    If Not booLimpar Then btnAplicarFiltro_Click
    
End Sub

Private Sub cboUnidade_Click()

    If Not booLimpar Then btnAplicarFiltro_Click

End Sub

Private Sub cmbPesqOds_Click()

    If Not booLimpar Then btnAplicarFiltro_Click

End Sub

Private Sub DataGrid1_DblClick()
On Error GoTo Errado
    
    booVerguia = True
    frmRelatorioEntrega.Show vbModal, Me
    booVerguia = False
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Form_Load()
On Error GoTo Errado
Dim rstCombo As New ADODB.Recordset

    'carrega combo ods
    With rstCombo
    .Open "select distinct ods.ods as os " & cTabela & cFiltro & "order by ods.ods", cnn, adOpenStatic, adLockReadOnly
    Do While Not .EOF
        If Not IsNull(!os) Then
            cmbPesqOds.AddItem !os
        End If
        .MoveNext
    Loop
    .Close
    cmbPesqOds.AddItem "Todas"
    End With
    cmbPesqOds = "Todas"

    'carrega combo estrutura
    With rstCombo
    .Open "select distinct usina " & cTabela & cFiltro & "order by usina", cnn, adOpenStatic, adLockReadOnly
    Do While Not .EOF
        If Not IsNull(!usina) Then
            cboEstrutura.AddItem !usina
        End If
        .MoveNext
    Loop
    .Close
    cboEstrutura.AddItem "Todos"
    End With
    cboEstrutura = "Todos"
    
    'carrega combo unidade
    With rstCombo
    .Open "select distinct unidade " & cTabela & cFiltro & "order by unidade", cnn, adOpenStatic, adLockReadOnly
    Do While Not .EOF
        If Not IsNull(!unidade) Then
            cboUnidade.AddItem !unidade
        End If
        .MoveNext
    Loop
    .Close
    cboUnidade.AddItem "Todos"
    End With
    cboUnidade = "Todos"
    
    'carrega combo destinatario
    With rstCombo
    .Open "select distinct Destinatario " & cTabela & cFiltro & "order by Destinatario", cnn, adOpenStatic, adLockReadOnly
    Do While Not .EOF
        If Not IsNull(!destinatario) Then
            cboDestinatario.AddItem !destinatario
        End If
        .MoveNext
    Loop
    .Close
    cboDestinatario.AddItem "Todos"
    End With
    cboDestinatario = "Todos"
    
    'carrega combo classificação
    With rstCombo
    .Open "select distinct [MANUTENÇÃO] as campo " & cTabela & cFiltro & "order by campo", cnn, adOpenStatic, adLockReadOnly
    Do While Not .EOF
        If Not IsNull(!campo) Then
            cboClassificacao.AddItem !campo
        End If
        .MoveNext
    Loop
    .Close
    cboClassificacao.AddItem "Todos"
    End With
    cboClassificacao = "Todos"
    
    'carrega combo titular
    With rstCombo
    .Open "select distinct ARQUIVO as campo " & cTabela & cFiltro & "order by campo", cnn, adOpenStatic, adLockReadOnly
    Do While Not .EOF
        If Not IsNull(!campo) Then
            cboResponsavel.AddItem !campo
        End If
        .MoveNext
    Loop
    .Close
    cboResponsavel.AddItem "Todos"
    End With
    cboResponsavel = "Todos"
    
    Frame8.Height = 495
    dtpInicioAbertura.Value = Date
    dtpFimAbertura.Value = Date
    
    Label1.Caption = "Total de " & rstGuiaEntrega.RecordCount & " guias de entrega"
    Set DataGrid1.DataSource = rstGuiaEntrega
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
On Error GoTo Errado

    rstGuiaEntrega.Close
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub optAceitas_Click()

    If Not booLimpar Then btnAplicarFiltro_Click

End Sub

Private Sub optEmAnalize_Click()
    
    If Not booLimpar Then btnAplicarFiltro_Click

End Sub

Private Sub optPorPeriodoAbertura_Click()
On Error GoTo Errado

    If optPorPeriodoAbertura.Value = True Then
        Frame8.Height = 855
        Else
        Frame8.Height = 495
    End If

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub optRecusadas_Click()

    If Not booLimpar Then btnAplicarFiltro_Click

End Sub

Private Sub optSituacaoTodas_Click()

    If Not booLimpar Then btnAplicarFiltro_Click

End Sub

Private Sub optTodasAbertura_Click()
On Error GoTo Errado

    If Frame8.Height = 855 Then
        Frame8.Height = 495
    End If
    
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
