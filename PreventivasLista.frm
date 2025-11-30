VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmPreventivasLista 
   Caption         =   "Manutenções Preventivas"
   ClientHeight    =   8565
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11910
   LinkTopic       =   "Form1"
   ScaleHeight     =   8565
   ScaleWidth      =   11910
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer Timer2 
      Left            =   360
      Top             =   8160
   End
   Begin VB.Frame Frame3 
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
      Height          =   1815
      Left            =   0
      TabIndex        =   11
      Top             =   6120
      Width           =   11775
      Begin VB.Frame Frame8 
         Caption         =   "Previsão de inicio"
         Height          =   855
         Left            =   120
         TabIndex        =   35
         Top             =   840
         Width           =   2505
         Begin VB.OptionButton optTodasAbertura 
            Caption         =   "Todas"
            Height          =   255
            Left            =   120
            TabIndex        =   37
            Top             =   170
            Value           =   -1  'True
            Width           =   855
         End
         Begin VB.OptionButton optPorPeriodoAbertura 
            Caption         =   "Por periodo"
            Height          =   255
            Left            =   1080
            TabIndex        =   36
            Top             =   170
            Width           =   1215
         End
         Begin MSComCtl2.DTPicker dtpFimAbertura 
            Height          =   255
            Left            =   1260
            TabIndex        =   38
            Top             =   525
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   450
            _Version        =   393216
            Format          =   61669377
            CurrentDate     =   39736
         End
         Begin MSComCtl2.DTPicker dtpInicioAbertura 
            Height          =   255
            Left            =   45
            TabIndex        =   39
            Top             =   525
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   450
            _Version        =   393216
            Format          =   61669379
            CurrentDate     =   39736
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Situação"
         Height          =   495
         Left            =   120
         TabIndex        =   30
         Top             =   240
         Width           =   3735
         Begin VB.OptionButton optEmAnda 
            Caption         =   "Em andamento"
            Height          =   195
            Left            =   1005
            TabIndex        =   33
            Top             =   240
            Width           =   1455
         End
         Begin VB.OptionButton optConcluidas 
            Caption         =   "Concluídas"
            Height          =   195
            Left            =   2460
            TabIndex        =   32
            Top             =   240
            Width           =   1215
         End
         Begin VB.OptionButton optSituacaoTodas 
            Caption         =   "Todas"
            Height          =   195
            Left            =   150
            TabIndex        =   31
            Top             =   240
            Value           =   -1  'True
            Width           =   855
         End
      End
      Begin VB.Frame Frame5 
         Caption         =   "Previsão de término"
         Height          =   855
         Left            =   2640
         TabIndex        =   24
         Top             =   840
         Width           =   3345
         Begin VB.OptionButton optAtrazados 
            Caption         =   "Atrasados"
            Height          =   255
            Left            =   975
            TabIndex        =   29
            Top             =   170
            Width           =   1095
         End
         Begin VB.OptionButton optPorPeriodo 
            Caption         =   "Por periodo"
            Height          =   255
            Left            =   2070
            TabIndex        =   28
            Top             =   170
            Width           =   1215
         End
         Begin VB.OptionButton optTodosPrevTerm 
            Caption         =   "Todas"
            Height          =   255
            Left            =   120
            TabIndex        =   25
            Top             =   170
            Value           =   -1  'True
            Width           =   855
         End
         Begin MSComCtl2.DTPicker dtpFim 
            Height          =   255
            Left            =   1740
            TabIndex        =   26
            Top             =   525
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   450
            _Version        =   393216
            Format          =   61669377
            CurrentDate     =   39736
         End
         Begin MSComCtl2.DTPicker dtpInicio 
            Height          =   255
            Left            =   285
            TabIndex        =   27
            Top             =   525
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   450
            _Version        =   393216
            Format          =   61669379
            CurrentDate     =   39736
         End
      End
      Begin VB.CommandButton btnImprimir 
         Caption         =   "Visualizar impressão"
         Height          =   495
         Left            =   10320
         MaskColor       =   &H8000000F&
         Style           =   1  'Graphical
         TabIndex        =   23
         Top             =   1200
         UseMaskColor    =   -1  'True
         Width           =   1335
      End
      Begin VB.CommandButton btnLimparFiltros 
         Caption         =   "Limpar filtros"
         Height          =   375
         Left            =   10320
         MaskColor       =   &H8000000F&
         Style           =   1  'Graphical
         TabIndex        =   22
         Top             =   720
         UseMaskColor    =   -1  'True
         Width           =   1335
      End
      Begin VB.CommandButton btnAplicarFiltro 
         Caption         =   "Aplicar filtros"
         Height          =   375
         Left            =   10320
         MaskColor       =   &H8000000F&
         Style           =   1  'Graphical
         TabIndex        =   21
         Top             =   240
         UseMaskColor    =   -1  'True
         Width           =   1335
      End
      Begin VB.Frame Frame2 
         Caption         =   "Titular"
         Height          =   615
         Left            =   5400
         TabIndex        =   19
         Top             =   240
         Width           =   1335
         Begin VB.ComboBox cboResponsavel 
            Height          =   315
            ItemData        =   "PreventivasLista.frx":0000
            Left            =   120
            List            =   "PreventivasLista.frx":0019
            Sorted          =   -1  'True
            TabIndex        =   20
            Text            =   "Todos"
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.Frame Frame9 
         Caption         =   "Estrutura"
         Height          =   615
         Left            =   3960
         TabIndex        =   17
         Top             =   240
         Width           =   1335
         Begin VB.ComboBox cboEstrutura 
            Height          =   315
            ItemData        =   "PreventivasLista.frx":0043
            Left            =   120
            List            =   "PreventivasLista.frx":0045
            Sorted          =   -1  'True
            TabIndex        =   18
            Text            =   "Todos"
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.Frame Frame11 
         Caption         =   "Data de conclusão"
         Height          =   855
         Left            =   6120
         TabIndex        =   12
         Top             =   840
         Width           =   2505
         Begin VB.OptionButton optProPeriodoConclusao 
            Caption         =   "Por periodo"
            Height          =   255
            Left            =   1110
            TabIndex        =   14
            Top             =   170
            Width           =   1215
         End
         Begin VB.OptionButton optTodasConclusao 
            Caption         =   "Todas"
            Height          =   255
            Left            =   120
            TabIndex        =   13
            Top             =   170
            Value           =   -1  'True
            Width           =   855
         End
         Begin MSComCtl2.DTPicker dtpFimConclusao 
            Height          =   255
            Left            =   1260
            TabIndex        =   15
            Top             =   525
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   450
            _Version        =   393216
            Format          =   61669377
            CurrentDate     =   39736
         End
         Begin MSComCtl2.DTPicker dtpInicioConclusao 
            Height          =   255
            Left            =   45
            TabIndex        =   16
            Top             =   525
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   450
            _Version        =   393216
            Format          =   61669379
            CurrentDate     =   39736
         End
      End
   End
   Begin VB.CommandButton btnNavegacao 
      Height          =   495
      Index           =   3
      Left            =   5445
      Picture         =   "PreventivasLista.frx":0047
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Último registro"
      Top             =   8040
      Width           =   495
   End
   Begin VB.CommandButton btnNavegacao 
      Height          =   495
      Index           =   2
      Left            =   4950
      Picture         =   "PreventivasLista.frx":0149
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Avança um registro"
      Top             =   8040
      Width           =   495
   End
   Begin VB.CommandButton btnNavegacao 
      Height          =   495
      Index           =   1
      Left            =   4455
      Picture         =   "PreventivasLista.frx":02BB
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Volta um registro"
      Top             =   8040
      Width           =   495
   End
   Begin VB.CommandButton btnNavegacao 
      Height          =   495
      Index           =   0
      Left            =   3960
      Picture         =   "PreventivasLista.frx":042D
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Primeiro registro"
      Top             =   8040
      Width           =   495
   End
   Begin VB.CommandButton btnNovoReg 
      Height          =   495
      Left            =   5940
      Picture         =   "PreventivasLista.frx":052F
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Novo registro"
      Top             =   8040
      Width           =   495
   End
   Begin VB.CommandButton btnHelp 
      Height          =   495
      Left            =   7920
      Picture         =   "PreventivasLista.frx":0631
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Ajuda"
      Top             =   8040
      Width           =   495
   End
   Begin VB.CommandButton btnSair 
      Height          =   495
      Left            =   7425
      Picture         =   "PreventivasLista.frx":07A3
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Sai"
      Top             =   8040
      Width           =   495
   End
   Begin VB.CommandButton btnExcluir 
      Enabled         =   0   'False
      Height          =   495
      Left            =   6930
      Picture         =   "PreventivasLista.frx":08A5
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Exclui registro"
      Top             =   8040
      Width           =   495
   End
   Begin VB.CommandButton btnAlterar 
      Height          =   495
      Left            =   6435
      Picture         =   "PreventivasLista.frx":0A17
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Altera registro"
      Top             =   8040
      Width           =   495
   End
   Begin VB.CommandButton btnVisualizar 
      Height          =   495
      Left            =   3465
      Picture         =   "PreventivasLista.frx":0B19
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Visualiza"
      Top             =   8040
      Width           =   495
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   5775
      Left            =   0
      TabIndex        =   10
      Top             =   0
      Width           =   11775
      _ExtentX        =   20770
      _ExtentY        =   10186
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
      ColumnCount     =   11
      BeginProperty Column00 
         DataField       =   "ID"
         Caption         =   "ID"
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
         DataField       =   "Estrutura"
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
      BeginProperty Column02 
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
      BeginProperty Column03 
         DataField       =   "CodEquip"
         Caption         =   "CodEquip"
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
      BeginProperty Column05 
         DataField       =   "Nivel"
         Caption         =   "Nivel"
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
         DataField       =   "Duracao"
         Caption         =   "Duracao"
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
         DataField       =   "PrevisaoInicio"
         Caption         =   "Prev.Inicio"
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
         DataField       =   "PrevisaoTermino"
         Caption         =   "Prev.Termino"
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
      BeginProperty Column10 
         DataField       =   "Conclusao"
         Caption         =   "Conclusao"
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
            ColumnWidth     =   915,024
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column03 
            Object.Visible         =   0   'False
            ColumnWidth     =   1739,906
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   3300,095
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   615,118
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   1140,095
         EndProperty
         BeginProperty Column07 
            ColumnWidth     =   1200,189
         EndProperty
         BeginProperty Column08 
            ColumnWidth     =   1200,189
         EndProperty
         BeginProperty Column09 
            ColumnWidth     =   915,024
         EndProperty
         BeginProperty Column10 
            ColumnWidth     =   1200,189
         EndProperty
      EndProperty
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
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
      Height          =   195
      Left            =   8040
      TabIndex        =   34
      Top             =   5880
      Width           =   585
   End
End
Attribute VB_Name = "frmPreventivasLista"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim booLimpar As Boolean
Private Sub btnAlterar_Click()
On Error GoTo Errado

    booAltera = True
    frmPreventivasCadastro.Show vbModal, Me
    booAltera = False


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
End Sub

Private Sub btnAplicarFiltro_Click()
On Error GoTo Errado
    Dim strFiltro As String
    Dim strData As String
    Dim strDataInicio As String
    Dim strDataFim As String
    Dim strDataInicioAbertura As String
    Dim strDataFimAbertura As String
    Dim strDataInicioConclusao As String
    Dim strDataFimConclusao As String
    Dim strTitulo As String

    Timer2.Interval = 0
    Me.Caption = "PREVENTIVAS"
    strTitulo = ""
    strFiltro = "select * from PREVENTIVASCEM where ID<>0"
    
    If optEmAnda.Value Then
        strFiltro = strFiltro & " and CONCLUSAO is null"
        strTitulo = "/Em andamento"
    End If
    
    If optConcluidas.Value Then
        strFiltro = strFiltro & " and CONCLUSAO is not null"
        strTitulo = strTitulo & "/Concluidas"
    End If
    
    If cboResponsavel <> "Todos" Then
        strFiltro = strFiltro & " and RESPONSAVEL='" & cboResponsavel & "'"
        strTitulo = strTitulo & "/Responsável " & cboResponsavel
    End If
    
    If cboEstrutura <> "Todos" Then
       strFiltro = strFiltro & " and ESTRUTURA='" & cboEstrutura & "'"
       strTitulo = strTitulo & "/Estrutura " & cboEstrutura
    End If
    
    '**************************************************************
    'Tratar datas
        strData = Month(Date) & "/" & Day(Date) & "/" & Year(Date)
        strDataInicio = Month(Me.dtpInicio) & "/" & Day(Me.dtpInicio) & "/" & Year(Me.dtpInicio)
        strDataFim = Month(Me.dtpFim) & "/" & Day(Me.dtpFim) & "/" & Year(Me.dtpFim)
        strDataInicioAbertura = Month(Me.dtpInicioAbertura) & "/" & Day(Me.dtpInicioAbertura) & "/" & Year(Me.dtpInicioAbertura)
        strDataFimAbertura = Month(Me.dtpFimAbertura) & "/" & Day(Me.dtpFimAbertura) & "/" & Year(Me.dtpFimAbertura)
        strDataInicioConclusao = Month(Me.dtpInicioConclusao) & "/" & Day(Me.dtpInicioConclusao) & "/" & Year(Me.dtpInicioConclusao)
        strDataFimConclusao = Month(Me.dtpFimConclusao) & "/" & Day(Me.dtpFimConclusao) & "/" & Year(Me.dtpFimConclusao)
    '***********************************************************
    
    If optAtrazados.Value Then
        strFiltro = strFiltro & " and previsaotermino <'" & strData & "'"
        strTitulo = strTitulo & "/Atrasados"
    End If
    
    If optPorPeriodo.Value Then
        strFiltro = strFiltro & " and previsaotermino >='" & strDataInicio & "' AND previsaotermino <='" & strDataFim & "'"
        strTitulo = strTitulo & "/Por periodo de Previsão de Conclusão de " & dtpInicio & " até " & dtpFim
    End If
    
    If optPorPeriodoAbertura.Value Then
        strFiltro = strFiltro & " and previsaoinicio >='" & strDataInicioAbertura & "' AND previsaoinicio <='" & strDataFimAbertura & "'"
        strTitulo = strTitulo & "/Por periodo de previsão de inicio de " & dtpInicioAbertura & " até " & dtpFimAbertura
    End If
    
    If optProPeriodoConclusao.Value Then
        strFiltro = strFiltro & " and conclusao >='" & strDataInicioConclusao & "' AND conclusao <='" & strDataFimConclusao & "'"
        strTitulo = strTitulo & "/Por periodo de Conclusão de " & dtpInicioConclusao & " até " & dtpFimConclusao
    End If
    
    
    strFiltro = strFiltro & " order by ods"
    
    If rstPreventivas.State = adStateOpen Then rstPreventivas.Close
    
    rstPreventivas.Open strFiltro, cnn, adOpenKeyset, adLockOptimistic
    Set DataGrid1.DataSource = rstPreventivas
    Label1.Caption = "Total de " & rstPreventivas.RecordCount & " pedidos"
    
    If Not rstPreventivas.EOF Or Not rstPreventivas.BOF Then
    
        rstPreventivas.MoveLast
        btnNavegacao(3).Enabled = False
        btnNavegacao(2).Enabled = False
        btnNavegacao(1).Enabled = True
        btnNavegacao(0).Enabled = True

        Me.Caption = Me.Caption & "/" & strTitulo
    Else
        MsgBox "Não exitem ODS's com este filtro."
        btnLimparFiltros_Click
    End If

    btnAplicarFiltro.BackColor = vbButtonFace

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnLimparFiltros_Click()
On Error GoTo Errado
Dim rsCombo As New ADODB.Recordset
    
    booLimpar = True
    
    Screen.MousePointer = vbHourglass
    
    Timer2.Interval = 0
    
    optTodosPrevTerm.Value = True
    optSituacaoTodas.Value = True
    optTodasConclusao.Value = True
    optTodasAbertura.Value = True
    cboResponsavel.Text = "Todos"
    cboEstrutura = "Todos"
    chkSemLM = False
    
    
    If rstPreventivas.State = adStateOpen Then rstPreventivas.Close
    
    rstPreventivas.Open "select * from preventivascem order by ESTRUTURA,PREVISAOINICIO", cnn, adOpenKeyset, adLockOptimistic
    Set DataGrid1.DataSource = rstPreventivas
    rstPreventivas.MoveLast
        btnNavegacao(2).Enabled = False
        btnNavegacao(1).Enabled = True
        btnNavegacao(0).Enabled = True
        btnNavegacao(3).Enabled = False

    Label1.Caption = "Total de " & rstPreventivas.RecordCount & " pedidos"
     'Preeche combo estrutura
    With rsCombo
    rsCombo.Open "select distinct ESTRUTURA as usina from PREVENTIVASCEM order by usina", cnn, adOpenStatic, adLockReadOnly
    'cboCliente.Clear
    Do While Not .EOF
        If Not IsNull(!usina) Then
            cboEstrutura.AddItem !usina
        End If
        .MoveNext
    Loop
    .Close
    cboEstrutura.AddItem "Todos"
    End With
    
    booLimpar = False
    
    Screen.MousePointer = vbDefault
    
    btnAplicarFiltro.BackColor = vbButtonFace

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnNavegacao_Click(Index As Integer)
On Error GoTo Errado
With rstPreventivas
    Select Case Index
     Case Is = 0
        .MoveFirst
        
        btnNavegacao(2).Enabled = True
        btnNavegacao(1).Enabled = False
        btnNavegacao(3).Enabled = True
        btnNavegacao(0).Enabled = False
        
     Case Is = 1
        .MovePrevious

        If .BOF Then
            .MoveFirst
            btnNavegacao(0).Enabled = False
            btnNavegacao(1).Enabled = False
        End If

        btnNavegacao(2).Enabled = True
        btnNavegacao(3).Enabled = True

     Case Is = 2
        .MoveNext
    
        If .EOF Then
            .MoveLast
            btnNavegacao(3).Enabled = False
            btnNavegacao(2).Enabled = False
        End If
        
            btnNavegacao(0).Enabled = True
            btnNavegacao(1).Enabled = True
     Case Is = 3
         .MoveLast
            
        btnNavegacao(2).Enabled = False
        btnNavegacao(1).Enabled = True
        btnNavegacao(0).Enabled = True
        btnNavegacao(3).Enabled = False

    End Select
End With
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnNovoReg_Click()
On Error GoTo Errado

    booInclui = True
    frmPreventivasCadastro.Show vbModal, Me
    booInclui = False


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub cboEstrutura_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub cboResponsavel_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub Form_Load()
On Error GoTo Errado
Dim rsCombo As New ADODB.Recordset

    booAltera = False
    booInclui = False

    rstPreventivas.Open "select * from preventivascem order by ESTRUTURA,PREVISAOINICIO", cnn, adOpenKeyset, adLockOptimistic
    Set DataGrid1.DataSource = rstPreventivas
    rstPreventivas.MoveLast
        btnNavegacao(2).Enabled = False
        btnNavegacao(1).Enabled = True
        btnNavegacao(0).Enabled = True
        btnNavegacao(3).Enabled = False

    Label1.Caption = "Total de " & rstPreventivas.RecordCount & " pedidos"
     'Preeche combo estrutura
    With rsCombo
    rsCombo.Open "select distinct ESTRUTURA as usina from PREVENTIVASCEM order by usina", cnn, adOpenStatic, adLockReadOnly
    'cboCliente.Clear
    Do While Not .EOF
        If Not IsNull(!usina) Then
            cboEstrutura.AddItem !usina
        End If
        .MoveNext
    Loop
    .Close
    cboEstrutura.AddItem "Todos"
    End With
    
'     'Preeche combo unidade
'    With rsCombo
'    rsCombo.Open "select distinct unidade as unidade from ODS order by unidade", cnn, adOpenStatic, adLockReadOnly
'    'cboCliente.Clear
'    Do While Not .EOF
'        If Not IsNull(!unidade) Then
'            cboUnidade.AddItem !unidade
'        End If
'        .MoveNext
'    Loop
'    .Close
'    cboUnidade.AddItem "Todos"
'    End With
  
    Frame5.Height = 495
    dtpInicio.Value = Date
    dtpFim.Value = Date
    
    Frame8.Height = 495
    dtpInicioAbertura.Value = Date
    dtpFimAbertura.Value = Date
    
    Frame11.Height = 495
    dtpInicioConclusao.Value = Date
    dtpFimConclusao.Value = Date
    
    booLimpar = False


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo Errado
    
    rstPreventivas.Close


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

Private Sub optAtrazados_Click()
On Error GoTo Errado

    If Frame5.Height = 855 Then
        Frame5.Height = 495
    End If
    
    optEmAnda.Value = True
    
    btnAplicarFiltro_Click


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub optConcluidas_Click()
On Error GoTo Errado

    btnAplicarFiltro_Click

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub optEmAnda_Click()
On Error GoTo Errado

    btnAplicarFiltro_Click

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub optPorPeriodo_Click()
On Error GoTo Errado

    Timer2.Interval = 500
    'dimensiona frame quando seleciona por periodo
    If optPorPeriodo.Value = True Then
        Frame5.Height = 855
        Else
        Frame5.Height = 495
    End If



Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub optPorPeriodoAbertura_Click()
On Error GoTo Errado

    Timer2.Interval = 500
    'dimensiona frame quando seleciona por periodo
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

Private Sub optProPeriodoConclusao_Click()
On Error GoTo Errado

    Timer2.Interval = 500
    'dimensiona frame quando seleciona por periodo
    If optProPeriodoConclusao.Value = True Then
        Frame11.Height = 855
        Else
        Frame11.Height = 495
    End If



Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub optSituacaoTodas_Click()

    If Not booLimpar Then btnAplicarFiltro_Click

End Sub

Private Sub optTodasAbertura_Click()
On Error GoTo Errado

    If Frame8.Height = 855 Then
        Frame8.Height = 495
    End If
    
    Timer2.Interval = 0
    
    If Not booLimpar Then btnAplicarFiltro_Click



Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub optTodasConclusao_Click()
On Error GoTo Errado

    If Frame11.Height = 855 Then
        Frame11.Height = 495
    End If
    Timer2.Interval = 0
    
    If Not booLimpar Then btnAplicarFiltro_Click


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub optTodosPrevTerm_Click()
On Error GoTo Errado

    If Frame5.Height = 855 Then
        Frame5.Height = 495
    End If
    
    If Not booLimpar Then btnAplicarFiltro_Click

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Timer2_Timer()
On Error GoTo Errado

    If btnAplicarFiltro.BackColor <> vbYellow Then
        btnAplicarFiltro.BackColor = vbYellow
    Else
        btnAplicarFiltro.BackColor = vbButtonFace
    End If


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
