VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAlteracoesOds 
   Caption         =   "ODS's Reprogramadas"
   ClientHeight    =   8025
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11910
   Icon            =   "AlteracoesOds.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8025
   ScaleWidth      =   11910
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer Timer2 
      Enabled         =   0   'False
      Interval        =   500
      Left            =   240
      Top             =   7440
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
      Top             =   5385
      Width           =   11775
      Begin VB.Frame Frame1 
         Caption         =   "Data:"
         Height          =   855
         Left            =   120
         TabIndex        =   40
         Top             =   960
         Width           =   2505
         Begin VB.OptionButton optTodasDatas 
            Caption         =   "Todas"
            Height          =   255
            Left            =   120
            TabIndex        =   42
            Top             =   170
            Value           =   -1  'True
            Width           =   855
         End
         Begin VB.OptionButton optPorDatas 
            Caption         =   "Por periodo"
            Height          =   255
            Left            =   1080
            TabIndex        =   41
            Top             =   170
            Width           =   1215
         End
         Begin MSComCtl2.DTPicker dtpDataFim 
            Height          =   255
            Left            =   1260
            TabIndex        =   43
            Top             =   525
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   450
            _Version        =   393216
            Format          =   114032641
            CurrentDate     =   39736
         End
         Begin MSComCtl2.DTPicker dtpDataInicio 
            Height          =   255
            Left            =   45
            TabIndex        =   44
            Top             =   525
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   450
            _Version        =   393216
            Format          =   114032643
            CurrentDate     =   39736
         End
      End
      Begin VB.Frame Frame8 
         Caption         =   "De:"
         Height          =   855
         Left            =   2820
         TabIndex        =   35
         Top             =   960
         Width           =   2505
         Begin VB.OptionButton optPorPeriodoAbertura 
            Caption         =   "Por periodo"
            Height          =   255
            Left            =   1080
            TabIndex        =   37
            Top             =   170
            Width           =   1215
         End
         Begin VB.OptionButton optTodasAbertura 
            Caption         =   "Todas"
            Height          =   255
            Left            =   120
            TabIndex        =   36
            Top             =   170
            Value           =   -1  'True
            Width           =   855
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
            Format          =   114032641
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
            Format          =   114032643
            CurrentDate     =   39736
         End
      End
      Begin VB.Frame Frame7 
         Caption         =   "Classificação"
         Height          =   615
         Left            =   120
         TabIndex        =   33
         Top             =   240
         Width           =   1935
         Begin VB.ComboBox cboClassificacao 
            Height          =   315
            ItemData        =   "AlteracoesOds.frx":1CCA
            Left            =   120
            List            =   "AlteracoesOds.frx":1CCC
            Sorted          =   -1  'True
            TabIndex        =   34
            Text            =   "Todos"
            Top             =   240
            Width           =   1695
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "Cliente"
         Height          =   615
         Left            =   2130
         TabIndex        =   27
         Top             =   240
         Width           =   1335
         Begin VB.ComboBox cboCliente 
            Height          =   315
            ItemData        =   "AlteracoesOds.frx":1CCE
            Left            =   120
            List            =   "AlteracoesOds.frx":1CF0
            Sorted          =   -1  'True
            TabIndex        =   28
            Text            =   "Todos"
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Titular"
         Height          =   615
         Left            =   4920
         TabIndex        =   25
         Top             =   240
         Width           =   1335
         Begin VB.ComboBox cboResponsavel 
            Height          =   315
            ItemData        =   "AlteracoesOds.frx":1D22
            Left            =   120
            List            =   "AlteracoesOds.frx":1D41
            Sorted          =   -1  'True
            TabIndex        =   26
            Text            =   "Todos"
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.Frame Frame9 
         Caption         =   "Estrutura"
         Height          =   615
         Left            =   3510
         TabIndex        =   23
         Top             =   240
         Width           =   1335
         Begin VB.ComboBox cboEstrutura 
            Height          =   315
            ItemData        =   "AlteracoesOds.frx":1D75
            Left            =   120
            List            =   "AlteracoesOds.frx":1D77
            Sorted          =   -1  'True
            TabIndex        =   24
            Text            =   "Todos"
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.Frame Frame11 
         Caption         =   "Para:"
         Height          =   855
         Left            =   5520
         TabIndex        =   18
         Top             =   960
         Width           =   2505
         Begin VB.OptionButton optProPeriodoConclusao 
            Caption         =   "Por periodo"
            Height          =   255
            Left            =   1110
            TabIndex        =   20
            Top             =   170
            Width           =   1215
         End
         Begin VB.OptionButton optTodasConclusao 
            Caption         =   "Todas"
            Height          =   255
            Left            =   120
            TabIndex        =   19
            Top             =   170
            Value           =   -1  'True
            Width           =   855
         End
         Begin MSComCtl2.DTPicker dtpFimConclusao 
            Height          =   255
            Left            =   1260
            TabIndex        =   21
            Top             =   525
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   450
            _Version        =   393216
            Format          =   114032641
            CurrentDate     =   39736
         End
         Begin MSComCtl2.DTPicker dtpInicioConclusao 
            Height          =   255
            Left            =   45
            TabIndex        =   22
            Top             =   525
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   450
            _Version        =   393216
            Format          =   114032643
            CurrentDate     =   39736
         End
      End
      Begin VB.CheckBox chkSemLM 
         Caption         =   "Sem ODS's p/LM"
         Height          =   255
         Left            =   8400
         TabIndex        =   17
         Top             =   1080
         Width           =   1575
      End
      Begin VB.CommandButton btnAplicarFiltro 
         Caption         =   "Aplicar filtros"
         Height          =   255
         Left            =   10200
         MaskColor       =   &H8000000F&
         Style           =   1  'Graphical
         TabIndex        =   16
         Top             =   240
         UseMaskColor    =   -1  'True
         Width           =   1335
      End
      Begin VB.CommandButton btnImprimir 
         Caption         =   "Visualizar impressão"
         Height          =   495
         Left            =   10200
         MaskColor       =   &H8000000F&
         Style           =   1  'Graphical
         TabIndex        =   15
         Top             =   1200
         UseMaskColor    =   -1  'True
         Width           =   1335
      End
      Begin VB.CommandButton btnLimparFiltros 
         Caption         =   "Limpar filtros"
         Height          =   255
         Left            =   10200
         MaskColor       =   &H8000000F&
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   560
         UseMaskColor    =   -1  'True
         Width           =   1335
      End
      Begin VB.CommandButton btnFiltroAvancado 
         Caption         =   "Filtro avançado"
         Enabled         =   0   'False
         Height          =   255
         Left            =   10200
         TabIndex        =   13
         Top             =   880
         Width           =   1335
      End
      Begin VB.CheckBox chkIndisponivel 
         Caption         =   "Indisponivel"
         Height          =   255
         Left            =   8400
         TabIndex        =   12
         Top             =   1440
         Width           =   1335
      End
   End
   Begin VB.TextBox edProcura 
      Height          =   285
      Left            =   3390
      TabIndex        =   9
      Text            =   "1"
      Top             =   7500
      Width           =   735
   End
   Begin VB.CommandButton btnUltimoReg 
      Height          =   615
      Left            =   7200
      Picture         =   "AlteracoesOds.frx":1D79
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Último registro"
      Top             =   7335
      Width           =   615
   End
   Begin VB.CommandButton btnAvancaReg 
      Height          =   615
      Left            =   6585
      Picture         =   "AlteracoesOds.frx":1E7B
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Avança um registro"
      Top             =   7335
      Width           =   615
   End
   Begin VB.CommandButton btnVoltaReg 
      Height          =   615
      Left            =   5970
      Picture         =   "AlteracoesOds.frx":1FED
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Volta um registro"
      Top             =   7335
      Width           =   615
   End
   Begin VB.CommandButton btnPrimeiroReg 
      Height          =   615
      Left            =   5355
      Picture         =   "AlteracoesOds.frx":215F
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Primeiro registro"
      Top             =   7335
      Width           =   615
   End
   Begin VB.CommandButton btnSair 
      Height          =   615
      Left            =   7815
      Picture         =   "AlteracoesOds.frx":2261
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Sai"
      Top             =   7335
      Width           =   615
   End
   Begin VB.CommandButton btnVisualizar 
      Height          =   615
      Left            =   4740
      Picture         =   "AlteracoesOds.frx":2363
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Visualiza"
      Top             =   7335
      Width           =   615
   End
   Begin VB.CommandButton btnLocalizar 
      Height          =   615
      Left            =   4125
      Picture         =   "AlteracoesOds.frx":24D5
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Pesquisa código"
      Top             =   7335
      Width           =   615
   End
   Begin VB.TextBox Desc_Servico 
      DataField       =   "DESC1"
      DataSource      =   "Adodc1"
      Height          =   495
      Left            =   0
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   1
      Tag             =   "1"
      Text            =   "AlteracoesOds.frx":2647
      Top             =   4860
      Width           =   11775
   End
   Begin VB.TextBox Text1 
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
      Left            =   9840
      TabIndex        =   0
      Text            =   "Text1"
      Top             =   4590
      Width           =   615
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "AlteracoesOds.frx":264E
      Height          =   4530
      Left            =   15
      TabIndex        =   10
      Top             =   0
      Width           =   11775
      _ExtentX        =   20770
      _ExtentY        =   7990
      _Version        =   393216
      AllowUpdate     =   0   'False
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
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
         DataField       =   "ods"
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
      BeginProperty Column01 
         DataField       =   "arquivo"
         Caption         =   "Titular"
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
         DataField       =   "data"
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
      BeginProperty Column03 
         DataField       =   "campo"
         Caption         =   "Campo"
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
         DataField       =   "de"
         Caption         =   "De"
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
         DataField       =   "para"
         Caption         =   "Para"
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
         DataField       =   "indisponivel"
         Caption         =   "Indisponivel"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   5
            Format          =   ""
            HaveTrueFalseNull=   1
            TrueValue       =   "Sim"
            FalseValue      =   "Não"
            NullValue       =   ""
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   7
         EndProperty
      EndProperty
      BeginProperty Column07 
         DataField       =   "motivo"
         Caption         =   "Motivo"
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
      BeginProperty Column09 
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
      BeginProperty Column10 
         DataField       =   "desc1"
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
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            Alignment       =   2
            ColumnWidth     =   810,142
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   645,165
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1500,095
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column07 
            Object.Visible         =   -1  'True
            ColumnWidth     =   7004,977
         EndProperty
         BeginProperty Column08 
            Object.Visible         =   0   'False
            ColumnWidth     =   780,095
         EndProperty
         BeginProperty Column09 
            Object.Visible         =   0   'False
            ColumnWidth     =   1995,024
         EndProperty
         BeginProperty Column10 
            ColumnWidth     =   7004,977
         EndProperty
      EndProperty
   End
   Begin VB.Label Label1 
      Caption         =   "ODS"
      Height          =   375
      Left            =   2925
      TabIndex        =   32
      Top             =   7500
      Width           =   375
   End
   Begin VB.Label Label2 
      Caption         =   "Descrição detalhada da ODS"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   180
      Left            =   30
      TabIndex        =   31
      Top             =   4590
      Width           =   2685
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      Caption         =   "Total"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   180
      Left            =   9240
      TabIndex        =   30
      Top             =   4590
      Width           =   525
   End
   Begin VB.Label Label4 
      Caption         =   "ODS's"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   180
      Left            =   10560
      TabIndex        =   29
      Top             =   4590
      Width           =   525
   End
End
Attribute VB_Name = "frmAlteracoesOds"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim booLimpar As Boolean

Private Sub btnImprimir_Click()
On Error GoTo Errado

    If Timer2.Enabled = True Then
        If MsgBox("O filtro selecionado não foi aplicado." & vbCrLf & _
                    "Deseja visualizar a impressão assim mesmo?", vbYesNo + vbCritical, "Alerta-Cem") = vbYes Then
        Else
            MsgBox "Então click no botão piscante 'Aplicar filtros'" & vbCrLf & _
                    "e depois no botão 'Visualizar impressão'."
            Exit Sub
        End If
    End If
    
    rsRelat.CursorLocation = adUseClient
    rsRelat.Open rstOds.Source, cnn, adOpenStatic, adLockReadOnly
    
    rptOdsReprogramada.Sections("section2").Controls("lblTitulo").Caption = Me.Caption
    
    Set rptOdsReprogramada.DataSource = rsRelat
    
    
    rptOdsReprogramada.Show vbModal
    
    rsRelat.Close
    

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnVisualizar_Click()
On Error GoTo Err_btnVisualizar_Click

    If VerComando(Me.Name & ".Open", "V", True) Then
        'Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
        'frmOdsVisual.Adodc1.Recordset.Find "ODS=" & rstOds!ODS, , , 1
        frmOdsVisual.Show vbModal, Me
    End If
    
Exit_btnVisualizar_Click:
    Exit Sub

Err_btnVisualizar_Click:
    MsgBox Err.Description
    Resume Exit_btnVisualizar_Click

End Sub

Private Sub Form_Load()
On Error GoTo Errado
Dim rsCombo As ADODB.Recordset
Dim rstVerifica As ADODB.Recordset
    Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
    
    'abrir recordset odses
    Set rstOds = New ADODB.Recordset
    With rstOds
        .CursorLocation = adUseClient
        .Open "Select * FROM ODS_Alt INNER JOIN ODS ON ODS_Alt.ODS = ODS.ODS Where (destaque <> 1) and (CAMPO <> '') order by ods.ods", cnn, adOpenStatic, adLockReadOnly
        .MoveLast
        Set DataGrid1.DataSource = rstOds
        Set Desc_Servico.DataSource = rstOds
        Text1.Text = .RecordCount
        edProcura.Text = !ODS
        cFiltroOriginal = .Source
    End With
    
    'Preenche combos
    Set rsCombo = New ADODB.Recordset
     'Preeche combo classificação
    With rsCombo
    .Open "select distinct [MANUTENÇÃO] as classificacao from ODS where (destaque <> 1) order by classificacao", cnn, adOpenStatic, adLockReadOnly
    'cboCliente.Clear
    Do While Not .EOF
        If Not IsNull(!Classificacao) Then
            cboClassificacao.AddItem !Classificacao
        End If
        .MoveNext
    Loop
    .Close
    cboClassificacao.AddItem "Todos"
    
     'Preeche combo estrutura
    .Open "select distinct usina as usina from ODS where (destaque <> 1) order by usina", cnn, adOpenStatic, adLockReadOnly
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
    Set rsCombo = Nothing
    
    Frame1.Height = 495
    dtpDataInicio.Value = Date
    dtpDataFim.Value = Date
    
    Frame8.Height = 495
    dtpInicioAbertura.Value = Date
    dtpFimAbertura.Value = Date
    
    Frame11.Height = 495
    dtpInicioConclusao.Value = Date
    dtpFimConclusao.Value = Date
    
    booLimpar = False
    
Exit_SemErro:
    Screen.MousePointer = vbDefault
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub btnVoltaReg_Click()
On Error GoTo Errado
    If rstOds.AbsolutePosition <> 1 Then
        rstOds.MovePrevious
        btnAvancaReg.Enabled = True
        btnUltimoReg.Enabled = True
    Else
        btnVoltaReg.Enabled = False
    End If


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub btnAvancaReg_Click()
On Error GoTo Errado

    If rstOds.AbsolutePosition <> rstOds.RecordCount Then
        rstOds.MoveNext
        btnVoltaReg.Enabled = True
        btnPrimeiroReg.Enabled = True
    Else
        btnAvancaReg.Enabled = False
    End If


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub btnUltimoReg_Click()
On Error GoTo Errado

    rstOds.MoveLast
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

Private Sub btnSair_Click()
On Error GoTo Errado
    Unload Me


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub
Private Sub btnPrimeiroReg_Click()
On Error GoTo Errado

    rstOds.MoveFirst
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

Private Sub btnLocalizar_Click()
On Error GoTo Err_btnLocalizarReg_Click
    Dim cPesq As String

    If IsNull(edProcura) Then
        MsgBox "Desculpe-me, mas você não digitou o número da ODS p/ eu procurar"
        edProcura.SetFocus
    Else
        cPesq = edProcura.Text
        rstOds.Find "ODS ='" & cPesq & "'", , , 1

        If rstOds.EOF Then
            MsgBox "Desculpe-me, mas não pude localizar a ODS " & edProcura.Text
            rstOds.MoveLast
        End If
    End If
Exit_btnLocalizarReg_Click:
    Exit Sub

Err_btnLocalizarReg_Click:
    MsgBox Err.Description
    Resume Exit_btnLocalizarReg_Click

End Sub

Private Sub optPorDatas_Click()
On Error GoTo Errado

    Timer2.Enabled = True
    'dimensiona frame quando seleciona por periodo
    If optPorDatas.Value = True Then
        Frame1.Height = 855
        Else
        Frame1.Height = 495
    End If



Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub optPorPeriodoAbertura_Click()
On Error GoTo Errado

    Timer2.Enabled = True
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

    Timer2.Enabled = True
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

Private Sub optTodasAbertura_Click()
On Error GoTo Errado

    If Frame8.Height = 855 Then
        Frame8.Height = 495
    End If
    
    Timer2.Enabled = False
    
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
    Timer2.Enabled = False
    
    If Not booLimpar Then btnAplicarFiltro_Click


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro


End Sub

Private Sub optTodasDatas_Click()
On Error GoTo Errado

    If Frame1.Height = 855 Then
        Frame1.Height = 495
    End If
    
    Timer2.Enabled = False
    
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

    Timer2.Enabled = False
    Me.Caption = "ODS's Reprogramadas"
    strTitulo = ""
    strFiltro = "Select * FROM ODS_Alt INNER JOIN ODS ON ODS_Alt.ODS = ODS.ODS Where (CAMPO <> '') and (destaque <> 1)"
    
    If cboResponsavel <> "Todos" Then
        strFiltro = strFiltro & " and USERS LIKE'%" & cboResponsavel & "%'"
        strTitulo = strTitulo & "/Responsável " & cboResponsavel
    End If
    
    If cboCliente <> "Todos" Then
        strFiltro = strFiltro & " and PEDS='" & cboCliente & "'"
        strTitulo = strTitulo & "/Cliente " & cboCliente
    End If
    
    If cboClassificacao <> "Todos" Then
       strFiltro = strFiltro & " and [MANUTENÇÃO]='" & cboClassificacao & "'"
       strTitulo = strTitulo & "/Classificação " & cboClassificacao
    End If
    
    If cboEstrutura <> "Todos" Then
       strFiltro = strFiltro & " and usina='" & cboEstrutura & "'"
       strTitulo = strTitulo & "/Estrutura " & cboEstrutura
    End If
    
    '**************************************************************
    'Tratar datas para adequar ao padrão do sql server
        strData = Format(Date, "mm/dd/yyyy")
        strDataInicio = Format(dtpDataInicio, "mm/dd/yyyy")
        strDataFim = Format(dtpDataFim, "mm/dd/yyyy")
        strDataInicioAbertura = Format(dtpInicioAbertura, "mm/dd/yyyy")
        strDataFimAbertura = Format(dtpFimAbertura, "mm/dd/yyyy")
        strDataInicioConclusao = Format(dtpInicioConclusao, "mm/dd/yyyy")
        strDataFimConclusao = Format(dtpFimConclusao, "mm/dd/yyyy")
    '***********************************************************
    
    If optPorPeriodoAbertura.Value Then
        strFiltro = strFiltro & " and de >='" & strDataInicioAbertura & "' AND de <='" & strDataFimAbertura & "'"
        strTitulo = strTitulo & "/Por periodo de Abertura de " & dtpInicioAbertura & " até " & dtpFimAbertura
    End If
    
    If optProPeriodoConclusao.Value Then
        strFiltro = strFiltro & " and para >='" & strDataInicioConclusao & "' AND para <='" & strDataFimConclusao & "'"
        strTitulo = strTitulo & "/Por periodo de Conclusão de " & dtpInicioConclusao & " até " & dtpFimConclusao
    End If
    
    If optPorDatas.Value Then
       strFiltro = strFiltro & " and data >='" & strDataInicio & "' AND data <='" & strDataFim & "'"
       strTitulo = strTitulo & "/Por data de " & dtpDataInicio & " até " & dtpDataFim
    End If
   
    If chkSemLM Then
        strFiltro = strFiltro & " and PEDS <> 'LM'"
        strTitulo = strTitulo & "/sem ODS's p/LM"
    End If
    
    If chkIndisponivel Then
        strFiltro = strFiltro & " and INDISPONIVEL <> 0"
        strTitulo = strTitulo & "/Indisponivel"
    End If
    
    strFiltro = strFiltro & " order by ods.ods"
    
    
    With rstOds
        If .State = adStateOpen Then .Close
        .Open strFiltro, cnn, adOpenStatic, adLockReadOnly
        
        Set DataGrid1.DataSource = rstOds
        Set Desc_Servico.DataSource = rstOds
        
        If Not .EOF Or Not .BOF Then
            .MoveLast
            Me.Caption = Me.Caption & "/" & strTitulo
            Text1.Text = .RecordCount
        Else
            MsgBox "Não exitem ODS's com este filtro."
            Text1.Text = .RecordCount
        End If
    End With
    
    
    btnAplicarFiltro.BackColor = vbButtonFace

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Form_Unload(Cancel As Integer)

'    If IsLoaded("frmFiltroAvancado") Then
'        Unload frmFiltroAvancado
'    End If
    
    rstOds.Close
    Set rstOds = Nothing

End Sub
Private Sub btnLimparFiltros_Click()
On Error GoTo Errado
Dim rsCombo As New ADODB.Recordset
    
    booLimpar = True
    
    Screen.MousePointer = vbHourglass
    
    optTodasConclusao.Value = True
    optTodasAbertura.Value = True
    optTodasDatas.Value = True
    cboResponsavel.Text = "Todos"
    cboCliente.Text = "Todos"
    cboClassificacao = "Todos"
    cboEstrutura = "Todos"
    chkSemLM = False
    chkIndisponivel = False
    
    With rstOds
        If .State = adStateOpen Then .Close
        .Open "Select * FROM ODS_Alt INNER JOIN ODS ON ODS_Alt.ODS = ODS.ODS Where (CAMPO <> '') and (destaque <> 1) order by ods.ods", cnn, adOpenStatic, adLockReadOnly
        Set DataGrid1.DataSource = rstOds
        Set Desc_Servico.DataSource = rstOds
        .MoveLast
        Me.Caption = "ODS's Reprogramadas"
        Text1.Text = .RecordCount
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

Private Sub cboClassificacao_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub cboCliente_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub cboEstrutura_Click()

    btnAplicarFiltro_Click

End Sub
Private Sub cboResponsavel_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub chkIndisponivel_Click()
On Error GoTo Errado

    If Not booLimpar Then btnAplicarFiltro_Click


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub chkSemLM_Click()
On Error GoTo Errado

    If Not booLimpar Then btnAplicarFiltro_Click


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub DataGrid1_DblClick()
On Error GoTo Errado

    btnVisualizar_Click


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub DataGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    On Error GoTo Err_DataGrid1_RowColChange
    edProcura.Text = DataGrid1.Columns(0)
    cODS = DataGrid1.Columns(0)

Exit_DataGrid1_RowColChange:
    Exit Sub

Err_DataGrid1_RowColChange:
    Resume Exit_DataGrid1_RowColChange

End Sub

