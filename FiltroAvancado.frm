VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmFiltroAvancado 
   Caption         =   "Filtro Avançado"
   ClientHeight    =   7965
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9510
   Icon            =   "FiltroAvancado.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7965
   ScaleWidth      =   9510
   StartUpPosition =   2  'CenterScreen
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
      Height          =   7815
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   9255
      Begin VB.Frame Frame12 
         Caption         =   "Contém a palavra ou texto no Campo Executante"
         Height          =   615
         Left            =   120
         TabIndex        =   65
         Top             =   6360
         Width           =   9015
         Begin VB.TextBox txtExecutante 
            Height          =   285
            Left            =   120
            TabIndex        =   66
            Top             =   240
            Width           =   8775
         End
      End
      Begin VB.Frame Frame15 
         Caption         =   "Contém a palavra ou texto na Descrição do Serviço Solicitado"
         Height          =   615
         Left            =   120
         TabIndex        =   63
         Top             =   5640
         Width           =   9015
         Begin VB.TextBox txtPesquisa 
            Height          =   285
            Left            =   120
            TabIndex        =   64
            Top             =   240
            Width           =   8775
         End
      End
      Begin VB.CheckBox chkSemOperacao 
         Caption         =   "Sem ODS's Executadas p/Operação"
         Height          =   195
         Left            =   4320
         TabIndex        =   62
         Top             =   600
         Width           =   3015
      End
      Begin VB.Frame Frame6 
         Caption         =   "Turma"
         Height          =   1215
         Left            =   120
         TabIndex        =   52
         Top             =   4320
         Width           =   9015
         Begin VB.ComboBox cboTurma 
            Enabled         =   0   'False
            Height          =   315
            Index           =   7
            Left            =   6885
            TabIndex        =   61
            Top             =   720
            Width           =   1935
         End
         Begin VB.ComboBox cboTurma 
            Enabled         =   0   'False
            Height          =   315
            Index           =   6
            Left            =   4830
            TabIndex        =   60
            Top             =   720
            Width           =   1935
         End
         Begin VB.ComboBox cboTurma 
            Enabled         =   0   'False
            Height          =   315
            Index           =   5
            Left            =   2775
            TabIndex        =   59
            Top             =   720
            Width           =   1935
         End
         Begin VB.ComboBox cboTurma 
            Enabled         =   0   'False
            Height          =   315
            Index           =   4
            Left            =   720
            TabIndex        =   58
            Top             =   720
            Width           =   1935
         End
         Begin VB.ComboBox cboTurma 
            Enabled         =   0   'False
            Height          =   315
            Index           =   3
            Left            =   6885
            TabIndex        =   57
            Top             =   240
            Width           =   1935
         End
         Begin VB.ComboBox cboTurma 
            Enabled         =   0   'False
            Height          =   315
            Index           =   2
            Left            =   4830
            TabIndex        =   56
            Top             =   240
            Width           =   1935
         End
         Begin VB.ComboBox cboTurma 
            Enabled         =   0   'False
            Height          =   315
            Index           =   1
            Left            =   2775
            TabIndex        =   55
            Top             =   240
            Width           =   1935
         End
         Begin VB.ComboBox cboTurma 
            Enabled         =   0   'False
            Height          =   315
            Index           =   0
            ItemData        =   "FiltroAvancado.frx":08CA
            Left            =   720
            List            =   "FiltroAvancado.frx":08CC
            TabIndex        =   54
            Top             =   240
            Width           =   1935
         End
         Begin VB.CheckBox chkTurma 
            Height          =   255
            Left            =   120
            TabIndex        =   53
            Top             =   240
            Width           =   375
         End
      End
      Begin VB.CheckBox chkIndisponivel 
         Caption         =   "Indisponivel"
         Height          =   255
         Left            =   7440
         TabIndex        =   51
         Top             =   240
         Width           =   1335
      End
      Begin VB.CommandButton btnLimpar 
         Caption         =   "Limpar filtros"
         Height          =   615
         Left            =   3488
         TabIndex        =   50
         Top             =   7080
         Width           =   1095
      End
      Begin VB.CommandButton btnAplicarFiltro 
         Height          =   615
         Left            =   5280
         Picture         =   "FiltroAvancado.frx":08CE
         Style           =   1  'Graphical
         TabIndex        =   45
         ToolTipText     =   "Sai salvando"
         Top             =   7080
         Width           =   735
      End
      Begin VB.Frame Frame1 
         Caption         =   "Situação"
         Height          =   495
         Left            =   120
         TabIndex        =   28
         Top             =   240
         Width           =   3735
         Begin VB.OptionButton optSituacaoTodas 
            Caption         =   "Todas"
            Height          =   195
            Left            =   150
            TabIndex        =   31
            Top             =   240
            Value           =   -1  'True
            Width           =   855
         End
         Begin VB.OptionButton optConcluidas 
            Caption         =   "Concluídas"
            Height          =   195
            Left            =   2460
            TabIndex        =   30
            Top             =   240
            Width           =   1215
         End
         Begin VB.OptionButton optEmAnda 
            Caption         =   "Em andamento"
            Height          =   195
            Left            =   1005
            TabIndex        =   29
            Top             =   240
            Width           =   1455
         End
      End
      Begin VB.Frame Frame5 
         Caption         =   "Previsão de término"
         Height          =   855
         Left            =   120
         TabIndex        =   22
         Top             =   900
         Width           =   3345
         Begin VB.OptionButton optAtrazados 
            Caption         =   "Atrasados"
            Height          =   255
            Left            =   975
            TabIndex        =   27
            Top             =   170
            Width           =   1095
         End
         Begin VB.OptionButton optPorPeriodo 
            Caption         =   "Por periodo"
            Height          =   255
            Left            =   2070
            TabIndex        =   26
            Top             =   170
            Width           =   1215
         End
         Begin VB.OptionButton optTodosPrevTerm 
            Caption         =   "Todas"
            Height          =   255
            Left            =   120
            TabIndex        =   23
            Top             =   170
            Value           =   -1  'True
            Width           =   855
         End
         Begin MSComCtl2.DTPicker dtpFim 
            Height          =   255
            Left            =   1740
            TabIndex        =   24
            Top             =   525
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   450
            _Version        =   393216
            Format          =   111214593
            CurrentDate     =   39736
         End
         Begin MSComCtl2.DTPicker dtpInicio 
            Height          =   255
            Left            =   285
            TabIndex        =   25
            Top             =   525
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   450
            _Version        =   393216
            Format          =   111214595
            CurrentDate     =   39736
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "Cliente"
         Height          =   615
         Left            =   120
         TabIndex        =   20
         Top             =   1920
         Width           =   3615
         Begin VB.CheckBox chkCliente 
            Height          =   255
            Left            =   120
            TabIndex        =   49
            Top             =   240
            Width           =   255
         End
         Begin VB.ComboBox cboCliente 
            Enabled         =   0   'False
            Height          =   315
            Index           =   2
            ItemData        =   "FiltroAvancado.frx":09D0
            Left            =   2640
            List            =   "FiltroAvancado.frx":09F2
            Sorted          =   -1  'True
            TabIndex        =   44
            Top             =   240
            Width           =   855
         End
         Begin VB.ComboBox cboCliente 
            Enabled         =   0   'False
            Height          =   315
            Index           =   1
            ItemData        =   "FiltroAvancado.frx":0A24
            Left            =   1680
            List            =   "FiltroAvancado.frx":0A46
            Sorted          =   -1  'True
            TabIndex        =   43
            Top             =   240
            Width           =   855
         End
         Begin VB.ComboBox cboCliente 
            Enabled         =   0   'False
            Height          =   315
            Index           =   0
            ItemData        =   "FiltroAvancado.frx":0A78
            Left            =   720
            List            =   "FiltroAvancado.frx":0A9A
            Sorted          =   -1  'True
            TabIndex        =   21
            Top             =   240
            Width           =   855
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Titular"
         Height          =   615
         Left            =   3840
         TabIndex        =   18
         Top             =   1920
         Width           =   5295
         Begin VB.CheckBox chkTitular 
            Height          =   255
            Left            =   120
            TabIndex        =   48
            Top             =   240
            Width           =   255
         End
         Begin VB.ComboBox cboResponsavel 
            Enabled         =   0   'False
            Height          =   315
            Index           =   3
            ItemData        =   "FiltroAvancado.frx":0ACC
            Left            =   4080
            List            =   "FiltroAvancado.frx":0AEB
            Sorted          =   -1  'True
            TabIndex        =   42
            Top             =   240
            Width           =   1095
         End
         Begin VB.ComboBox cboResponsavel 
            Enabled         =   0   'False
            Height          =   315
            Index           =   2
            ItemData        =   "FiltroAvancado.frx":0B1F
            Left            =   2880
            List            =   "FiltroAvancado.frx":0B3E
            Sorted          =   -1  'True
            TabIndex        =   41
            Top             =   240
            Width           =   1095
         End
         Begin VB.ComboBox cboResponsavel 
            Enabled         =   0   'False
            Height          =   315
            Index           =   1
            ItemData        =   "FiltroAvancado.frx":0B72
            Left            =   1680
            List            =   "FiltroAvancado.frx":0B91
            Sorted          =   -1  'True
            TabIndex        =   40
            Top             =   240
            Width           =   1095
         End
         Begin VB.ComboBox cboResponsavel 
            Enabled         =   0   'False
            Height          =   315
            Index           =   0
            ItemData        =   "FiltroAvancado.frx":0BC5
            Left            =   480
            List            =   "FiltroAvancado.frx":0BE4
            Sorted          =   -1  'True
            TabIndex        =   19
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.Frame Frame7 
         Caption         =   "Classificação"
         Height          =   615
         Left            =   120
         TabIndex        =   16
         Top             =   3480
         Width           =   9015
         Begin VB.CheckBox chkClassificacao 
            Height          =   255
            Left            =   120
            TabIndex        =   47
            Top             =   240
            Width           =   255
         End
         Begin VB.ComboBox cboClassificacao 
            Enabled         =   0   'False
            Height          =   315
            Index           =   4
            ItemData        =   "FiltroAvancado.frx":0C18
            Left            =   7440
            List            =   "FiltroAvancado.frx":0C1A
            Sorted          =   -1  'True
            TabIndex        =   35
            Top             =   240
            Width           =   1455
         End
         Begin VB.ComboBox cboClassificacao 
            Enabled         =   0   'False
            Height          =   315
            Index           =   3
            ItemData        =   "FiltroAvancado.frx":0C1C
            Left            =   5760
            List            =   "FiltroAvancado.frx":0C1E
            Sorted          =   -1  'True
            TabIndex        =   34
            Top             =   240
            Width           =   1455
         End
         Begin VB.ComboBox cboClassificacao 
            Enabled         =   0   'False
            Height          =   315
            Index           =   2
            ItemData        =   "FiltroAvancado.frx":0C20
            Left            =   4080
            List            =   "FiltroAvancado.frx":0C22
            Sorted          =   -1  'True
            TabIndex        =   33
            Top             =   240
            Width           =   1455
         End
         Begin VB.ComboBox cboClassificacao 
            Enabled         =   0   'False
            Height          =   315
            Index           =   1
            ItemData        =   "FiltroAvancado.frx":0C24
            Left            =   2400
            List            =   "FiltroAvancado.frx":0C26
            Sorted          =   -1  'True
            TabIndex        =   32
            Top             =   240
            Width           =   1455
         End
         Begin VB.ComboBox cboClassificacao 
            Enabled         =   0   'False
            Height          =   315
            Index           =   0
            ItemData        =   "FiltroAvancado.frx":0C28
            Left            =   720
            List            =   "FiltroAvancado.frx":0C2A
            Sorted          =   -1  'True
            TabIndex        =   17
            Top             =   240
            Width           =   1455
         End
      End
      Begin VB.Frame Frame8 
         Caption         =   "Data de abertura"
         Height          =   855
         Left            =   3795
         TabIndex        =   11
         Top             =   900
         Width           =   2505
         Begin VB.OptionButton optTodasAbertura 
            Caption         =   "Todas"
            Height          =   255
            Left            =   120
            TabIndex        =   13
            Top             =   170
            Value           =   -1  'True
            Width           =   855
         End
         Begin VB.OptionButton optPorPeriodoAbertura 
            Caption         =   "Por periodo"
            Height          =   255
            Left            =   1080
            TabIndex        =   12
            Top             =   170
            Width           =   1215
         End
         Begin MSComCtl2.DTPicker dtpFimAbertura 
            Height          =   255
            Left            =   1260
            TabIndex        =   14
            Top             =   525
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   450
            _Version        =   393216
            Format          =   111214593
            CurrentDate     =   39736
         End
         Begin MSComCtl2.DTPicker dtpInicioAbertura 
            Height          =   255
            Left            =   45
            TabIndex        =   15
            Top             =   525
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   450
            _Version        =   393216
            Format          =   111214595
            CurrentDate     =   39736
         End
      End
      Begin VB.Frame Frame9 
         Caption         =   "Estrutura"
         Height          =   615
         Left            =   120
         TabIndex        =   9
         Top             =   2700
         Width           =   7095
         Begin VB.CheckBox chkEstrutura 
            Height          =   255
            Left            =   120
            TabIndex        =   46
            Top             =   240
            Width           =   255
         End
         Begin VB.ComboBox cboEstrutura 
            Enabled         =   0   'False
            Height          =   315
            Index           =   4
            ItemData        =   "FiltroAvancado.frx":0C2C
            Left            =   5880
            List            =   "FiltroAvancado.frx":0C2E
            Sorted          =   -1  'True
            TabIndex        =   39
            Top             =   240
            Width           =   1095
         End
         Begin VB.ComboBox cboEstrutura 
            Enabled         =   0   'False
            Height          =   315
            Index           =   3
            ItemData        =   "FiltroAvancado.frx":0C30
            Left            =   4590
            List            =   "FiltroAvancado.frx":0C32
            Sorted          =   -1  'True
            TabIndex        =   38
            Top             =   240
            Width           =   1095
         End
         Begin VB.ComboBox cboEstrutura 
            Enabled         =   0   'False
            Height          =   315
            Index           =   2
            ItemData        =   "FiltroAvancado.frx":0C34
            Left            =   3300
            List            =   "FiltroAvancado.frx":0C36
            Sorted          =   -1  'True
            TabIndex        =   37
            Top             =   240
            Width           =   1095
         End
         Begin VB.ComboBox cboEstrutura 
            Enabled         =   0   'False
            Height          =   315
            Index           =   1
            ItemData        =   "FiltroAvancado.frx":0C38
            Left            =   2040
            List            =   "FiltroAvancado.frx":0C3A
            Sorted          =   -1  'True
            TabIndex        =   36
            Top             =   240
            Width           =   1095
         End
         Begin VB.ComboBox cboEstrutura 
            Enabled         =   0   'False
            Height          =   315
            Index           =   0
            ItemData        =   "FiltroAvancado.frx":0C3C
            Left            =   720
            List            =   "FiltroAvancado.frx":0C3E
            Sorted          =   -1  'True
            TabIndex        =   10
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.Frame Frame10 
         Caption         =   "Unidade"
         Height          =   615
         Left            =   7800
         TabIndex        =   7
         Top             =   2700
         Width           =   1335
         Begin VB.ComboBox cboUnidade 
            Height          =   315
            ItemData        =   "FiltroAvancado.frx":0C40
            Left            =   120
            List            =   "FiltroAvancado.frx":0C42
            Sorted          =   -1  'True
            TabIndex        =   8
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.Frame Frame11 
         Caption         =   "Data de conclusão"
         Height          =   855
         Left            =   6630
         TabIndex        =   2
         Top             =   900
         Width           =   2505
         Begin VB.OptionButton optProPeriodoConclusao 
            Caption         =   "Por periodo"
            Height          =   255
            Left            =   1110
            TabIndex        =   4
            Top             =   170
            Width           =   1215
         End
         Begin VB.OptionButton optTodasConclusao 
            Caption         =   "Todas"
            Height          =   255
            Left            =   120
            TabIndex        =   3
            Top             =   170
            Value           =   -1  'True
            Width           =   855
         End
         Begin MSComCtl2.DTPicker dtpFimConclusao 
            Height          =   255
            Left            =   1260
            TabIndex        =   5
            Top             =   525
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   450
            _Version        =   393216
            Format          =   111214593
            CurrentDate     =   39736
         End
         Begin MSComCtl2.DTPicker dtpInicioConclusao 
            Height          =   255
            Left            =   45
            TabIndex        =   6
            Top             =   525
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   450
            _Version        =   393216
            Format          =   111214595
            CurrentDate     =   39736
         End
      End
      Begin VB.CheckBox chkSemLM 
         Caption         =   "Sem ODS's de Apoio/Infraestrutura"
         Height          =   255
         Left            =   4320
         TabIndex        =   1
         Top             =   240
         Width           =   2895
      End
   End
End
Attribute VB_Name = "frmFiltroAvancado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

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

    
    strTitulo = ""
    
    If cUsuarioExterno Then
        odsFiltro = "where " & strTipoLista & " and peds='" & cGrupoUsuario & "'"
    Else
        odsFiltro = "where " & strTipoLista
    End If
    
    If optEmAnda.Value Then
        strFiltro = strFiltro & " and FECHA is null"
        strTitulo = "/Em andamento"
    End If
    If optConcluidas.Value Then
        strFiltro = strFiltro & " and FECHA is not null"
        strTitulo = strTitulo & "/Concluidas"
    End If
    
    If chkTitular.Value Then
        If cboResponsavel(0) = "" Then
            MsgBox "O primeiro titular não pode estar em branco."
            Exit Sub
        End If
        strFiltro = strFiltro & " and ("
        If cboResponsavel(0) <> "" Then
            strFiltro = strFiltro & " USERS LIKE'%" & cboResponsavel(0) & "%'"
            strTitulo = strTitulo & "/Responsável(eis) " & cboResponsavel(0)
        End If
        If cboResponsavel(1) <> "" Then
            strFiltro = strFiltro & " or USERS LIKE'%" & cboResponsavel(1) & "%'"
            strTitulo = strTitulo & ", " & cboResponsavel(1)
        End If
        If cboResponsavel(2) <> "" Then
            strFiltro = strFiltro & " or USERS LIKE'%" & cboResponsavel(2) & "%'"
            strTitulo = strTitulo & ", " & cboResponsavel(2)
        End If
        If cboResponsavel(3) <> "" Then
            strFiltro = strFiltro & " or USERS LIKE'%" & cboResponsavel(3) & "%'"
            strTitulo = strTitulo & ", " & cboResponsavel(3)
        End If
        strFiltro = strFiltro & ")"
    End If
    
    If chkTurma.Value Then
        If cboTurma(0) = "" Then
            MsgBox "A primeira turma não pode estar em branco."
            Exit Sub
        End If
        strFiltro = strFiltro & " and ("
        If cboTurma(0) <> "" Then
            strFiltro = strFiltro & " TURMASENVOLVIDAS LIKE'%" & cboTurma(0) & "%'"
            strTitulo = strTitulo & "/Turma(s) " & cboTurma(0)
        End If
        If cboTurma(1) <> "" Then
            strFiltro = strFiltro & " or TURMASENVOLVIDAS LIKE'%" & cboTurma(1) & "%'"
            strTitulo = strTitulo & ", " & cboTurma(1)
        End If
        If cboTurma(2) <> "" Then
            strFiltro = strFiltro & " or TURMASENVOLVIDAS LIKE'%" & cboTurma(2) & "%'"
            strTitulo = strTitulo & ", " & cboTurma(2)
        End If
        If cboTurma(3) <> "" Then
            strFiltro = strFiltro & " or TURMASENVOLVIDAS LIKE'%" & cboTurma(3) & "%'"
            strTitulo = strTitulo & ", " & cboTurma(3)
        End If
        If cboTurma(4) <> "" Then
            strFiltro = strFiltro & " or TURMASENVOLVIDAS LIKE'%" & cboTurma(4) & "%'"
            strTitulo = strTitulo & ", " & cboTurma(4)
        End If
        If cboTurma(5) <> "" Then
            strFiltro = strFiltro & " or TURMASENVOLVIDAS LIKE'%" & cboTurma(5) & "%'"
            strTitulo = strTitulo & ", " & cboTurma(5)
        End If
        If cboTurma(5) <> "" Then
            strFiltro = strFiltro & " or TURMASENVOLVIDAS LIKE'%" & cboTurma(5) & "%'"
            strTitulo = strTitulo & ", " & cboTurma(5)
        End If
        If cboTurma(5) <> "" Then
            strFiltro = strFiltro & " or TURMASENVOLVIDAS LIKE'%" & cboTurma(5) & "%'"
            strTitulo = strTitulo & ", " & cboTurma(5)
        End If
        strFiltro = strFiltro & ")"
    End If

    If chkCliente.Value Then
        If cboCliente(0) = "" Then
            MsgBox "O primeiro cliente não pode estar em branco."
            Exit Sub
        End If
        strFiltro = strFiltro & " and ("
        If cboCliente(0) <> "" Then
            strFiltro = strFiltro & " PEDS='" & cboCliente(0) & "'"
            strTitulo = strTitulo & "/Cliente(s) " & cboCliente(0)
        End If
        If cboCliente(1) <> "" Then
            strFiltro = strFiltro & " or PEDS='" & cboCliente(1) & "'"
            strTitulo = strTitulo & ", " & cboCliente(1)
        End If
        If cboCliente(2) <> "" Then
            strFiltro = strFiltro & " or PEDS='" & cboCliente(2) & "'"
            strTitulo = strTitulo & ", " & cboCliente(2)
        End If
        strFiltro = strFiltro & ")"
    End If


    If chkClassificacao.Value Then
        If cboClassificacao(0) = "" Then
            MsgBox "A primeira classificação não pode estar em branco."
            Exit Sub
        End If
        strFiltro = strFiltro & " and ("
        If cboClassificacao(0) <> "" Then
            strFiltro = strFiltro & " [MANUTENÇÃO]='" & cboClassificacao(0) & "'"
            strTitulo = strTitulo & "/Classificação(ões) " & cboClassificacao(0)
        End If
        If cboClassificacao(1) <> "" Then
            strFiltro = strFiltro & " or [MANUTENÇÃO]='" & cboClassificacao(1) & "'"
            strTitulo = strTitulo & ", " & cboClassificacao(1)
        End If
        If cboClassificacao(2) <> "" Then
            strFiltro = strFiltro & " or [MANUTENÇÃO]='" & cboClassificacao(2) & "'"
            strTitulo = strTitulo & ", " & cboClassificacao(2)
        End If
        If cboClassificacao(3) <> "" Then
            strFiltro = strFiltro & " or [MANUTENÇÃO]='" & cboClassificacao(3) & "'"
            strTitulo = strTitulo & ", " & cboClassificacao(3)
        End If
        If cboClassificacao(4) <> "" Then
            strFiltro = strFiltro & " or [MANUTENÇÃO]='" & cboClassificacao(4) & "'"
            strTitulo = strTitulo & ", " & cboClassificacao(4)
        End If
        strFiltro = strFiltro & ")"
    End If

    If chkEstrutura.Value Then
        If cboEstrutura(0) = "" Then
            MsgBox "A primeira estrutura não pode estar em branco."
            Exit Sub
        End If
        strFiltro = strFiltro & " and ("
        If cboEstrutura(0) <> "" Then
            strFiltro = strFiltro & " usina='" & cboEstrutura(0) & "'"
            strTitulo = strTitulo & "/Estrutura(s) " & cboEstrutura(0)
        End If
        If cboEstrutura(1) <> "" Then
            strFiltro = strFiltro & " or usina='" & cboEstrutura(1) & "'"
            strTitulo = strTitulo & ", " & cboEstrutura(1)
        End If
        If cboEstrutura(2) <> "" Then
            strFiltro = strFiltro & " or usina='" & cboEstrutura(2) & "'"
            strTitulo = strTitulo & ", " & cboEstrutura(2)
        End If
        If cboEstrutura(3) <> "" Then
            strFiltro = strFiltro & " or usina='" & cboEstrutura(3) & "'"
            strTitulo = strTitulo & ", " & cboEstrutura(3)
        End If
        If cboEstrutura(4) <> "" Then
            strFiltro = strFiltro & " or usina='" & cboEstrutura(4) & "'"
            strTitulo = strTitulo & ", " & cboEstrutura(4)
        End If
        strFiltro = strFiltro & ")"
    End If

    If cboUnidade <> "" Then
       strFiltro = strFiltro & " and unidade='" & cboUnidade & "'"
       strTitulo = strTitulo & "/Unidade " & cboUnidade
    End If
    
    '**************************************************************
    'Tratar datas para adequar ao padrão do sql server
        strData = Month(Date) & "/" & Day(Date) & "/" & Year(Date)
        strDataInicio = Month(Me.dtpInicio) & "/" & Day(Me.dtpInicio) & "/" & Year(Me.dtpInicio)
        strDataFim = Month(Me.dtpFim) & "/" & Day(Me.dtpFim) & "/" & Year(Me.dtpFim)
        strDataInicioAbertura = Month(Me.dtpInicioAbertura) & "/" & Day(Me.dtpInicioAbertura) & "/" & Year(Me.dtpInicioAbertura)
        strDataFimAbertura = Month(Me.dtpFimAbertura) & "/" & Day(Me.dtpFimAbertura) & "/" & Year(Me.dtpFimAbertura)
        strDataInicioConclusao = Month(Me.dtpInicioConclusao) & "/" & Day(Me.dtpInicioConclusao) & "/" & Year(Me.dtpInicioConclusao)
        strDataFimConclusao = Month(Me.dtpFimConclusao) & "/" & Day(Me.dtpFimConclusao) & "/" & Year(Me.dtpFimConclusao)
    '***********************************************************
    
    If optAtrazados.Value Then
        strFiltro = strFiltro & " and PFECH <'" & strData & "'"
        strTitulo = strTitulo & "/Atrasados"
    End If
    
    If optPorPeriodo.Value Then
        strFiltro = strFiltro & " and PFECH >='" & strDataInicio & "' AND PFECH <='" & strDataFim & "'"
        strTitulo = strTitulo & "/Por periodo de Previsão de Conclusão de " & dtpInicio & " até " & dtpFim
    End If
    
    If optPorPeriodoAbertura.Value Then
        strFiltro = strFiltro & " and PEDD >='" & strDataInicioAbertura & "' AND PEDD <='" & strDataFimAbertura & "'"
        strTitulo = strTitulo & "/Por periodo de Abertura de " & dtpInicioAbertura & " até " & dtpFimAbertura
    End If
    
    If optProPeriodoConclusao.Value Then
        strFiltro = strFiltro & " and FECHA >='" & strDataInicioConclusao & "' AND FECHA <='" & strDataFimConclusao & "'"
        strTitulo = strTitulo & "/Por periodo de Conclusão de " & dtpInicioConclusao & " até " & dtpFimConclusao
    End If
    
    If chkSemLM Then
        strFiltro = strFiltro & " and ([MANUTENÇÃO] <> 'APOIO/INFRAESTRUTURA')"
        strTitulo = strTitulo & "/sem ODS's DE APOIO/INFRAESTRUTURA"
    End If
    
    If chkSemOperacao Then
        strFiltro = strFiltro & " and (ARQUIVO <> 'OPE-HB')"
        strTitulo = strTitulo & "/sem ODS's P/OPERAÇÃO"
    End If
    
    If chkIndisponivel Then
        strFiltro = strFiltro & " and INDISPONIVEL <> 0"
        strTitulo = strTitulo & "/Indisponivel"
    End If
    
    If txtPesquisa <> "" Then
        strFiltro = strFiltro & " and DESC1 like '%" & txtPesquisa & "%'"
        strTitulo = strTitulo & "/Contém " & txtPesquisa & " na Descrição"
    End If
    
    If txtExecutante <> "" Then
        strFiltro = strFiltro & " and EXECUTANTE like '%" & txtExecutante & "%'"
        strTitulo = strTitulo & "/Contém " & txtExecutante & " no Executante"
    End If
    
    odsFiltro = odsFiltro & strFiltro
    
    
    With rstOds
    Dim strSourceOriginal As String
    strSourceOriginal = .Source
    
        frmOdsLista.Caption = strCaptionLista
        If .State = adStateOpen Then .Close
        .Open odsCampos & odsTabela & odsFiltro & odsOrdem, cnn, adOpenStatic, adLockReadOnly
        
        If Not .EOF Or Not .BOF Then
            Set frmOdsLista.DataGrid1.DataSource = rstOds
            Set frmOdsLista.Desc_Servico.DataSource = rstOds
            Set frmOdsLista.chkAguardando.DataSource = rstOds
            Set frmOdsLista.Check1.DataSource = rstOds
            Set frmOdsLista.FECHA.DataSource = rstOds
            Set frmOdsLista.PFECH.DataSource = rstOds
            Set frmOdsLista.Situacao.DataSource = rstOds
            Set frmOdsLista.txtClassificacao.DataSource = rstOds
            Set frmOdsLista.txtPrioridade.DataSource = rstOds
            Set frmOdsLista.txtHHUtilizadas.DataSource = rstOds
            Set frmOdsLista.txtPrevisaoHH.DataSource = rstOds
            .MoveLast
            frmOdsLista.Caption = frmOdsLista.Caption & "/" & strTitulo
        Else
            MsgBox "Não exitem ODS's com este filtro."
            If .State = adStateOpen Then .Close
            .Open strSourceOriginal, cnn, adOpenStatic, adLockReadOnly
            Set frmOdsLista.DataGrid1.DataSource = rstOds
            Set frmOdsLista.Desc_Servico.DataSource = rstOds
            .MoveLast
        End If
        frmOdsLista.Text1.Text = .RecordCount
    End With
    If frmOdsLista.Timer2.Interval <> 0 Then frmOdsLista.Timer2.Interval = 0
    frmOdsLista.btnAplicarFiltro.BackColor = vbButtonFace
    Me.Hide
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnLimpar_Click()
On Error GoTo Errado

    optTodasAbertura.Value = True
    optTodasConclusao.Value = True
    optSituacaoTodas.Value = True
    optTodosPrevTerm.Value = True
    chkSemLM.Value = Unchecked
    chkClassificacao = Unchecked
    chkEstrutura = Unchecked
    chkTitular = Unchecked
    chkCliente = Unchecked
    chkIndisponivel = Unchecked
    chkSemOperacao = Unchecked
    txtPesquisa = ""
    txtExecutante = ""

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub


Private Sub chkClassificacao_Click()
On Error GoTo Errado
Dim rstCombo As ADODB.Recordset

    If chkClassificacao.Value Then
        Set rstCombo = New ADODB.Recordset
        rstCombo.Open "select distinct [MANUTENÇÃO] from ods where " & strTipoLista & " order by [MANUTENÇÃO]", cnn, adOpenStatic, adLockReadOnly
        
        For i = 0 To cboClassificacao.UBound
            cboClassificacao(i).Enabled = True
            cboClassificacao(i).Clear
            rstCombo.MoveFirst
            Do While Not rstCombo.EOF
                If Not IsNull(rstCombo![MANUTENÇÃO]) Then
                    cboClassificacao(i).AddItem rstCombo![MANUTENÇÃO]
                End If
                rstCombo.MoveNext
            Loop
        Next
        rstCombo.Close
        Set rstCombo = Nothing
    Else
        For i = 0 To cboClassificacao.UBound
            cboClassificacao(i).Enabled = False
            cboClassificacao(i).Clear
        Next
    End If
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub chkCliente_Click()
On Error GoTo Errado
Dim rst As ADODB.Recordset

    If chkCliente.Value Then
        Set rst = New ADODB.Recordset
        rst.Open "select distinct peds from ods order by peds", cnn, adOpenStatic, adLockReadOnly
        
        For i = 0 To cboCliente.UBound
            cboCliente(i).Enabled = True
            cboCliente(i).Clear
            rst.MoveFirst
            Do While Not rst.EOF
                If Not IsNull(rst!peds) Then
                    cboCliente(i).AddItem rst!peds
                End If
                rst.MoveNext
            Loop
        Next
        
        rst.Close
        Set rst = Nothing
        
    Else
        For i = 0 To cboCliente.UBound
            cboCliente(i).Enabled = False
            cboCliente(i) = ""
        Next
    End If
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub chkEstrutura_Click()
On Error GoTo Errado
Dim rstCombo As ADODB.Recordset

    If chkEstrutura.Value Then
        Set rstCombo = New ADODB.Recordset
        rstCombo.Open "select distinct usina from ods where " & strTipoLista & " order by usina", cnn, adOpenStatic, adLockReadOnly
        
        For i = 0 To cboEstrutura.UBound
            cboEstrutura(i).Enabled = True
            cboEstrutura(i).Clear
            rstCombo.MoveFirst
            Do While Not rstCombo.EOF
                If Not IsNull(rstCombo!usina) Then
                    cboEstrutura(i).AddItem rstCombo!usina
                End If
                rstCombo.MoveNext
            Loop
        Next
        rstCombo.Close
        Set rstCombo = Nothing
    Else
        For i = 0 To cboEstrutura.UBound
            cboEstrutura(i).Enabled = False
            cboEstrutura(i).Clear
        Next
    End If
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub chkIndisponivel_Click()
On Error GoTo Errado

    frmOdsLista.chkIndisponivel = chkIndisponivel

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub chkSemLM_Click()
On Error GoTo Errado

    frmOdsLista.chkSemLM = chkSemLM
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description & "  " & Me.Name
    Resume Exit_SemErro

End Sub

Private Sub chkTitular_Click()
On Error GoTo Errado

    If chkTitular.Value Then
        
        For i = 0 To cboResponsavel.UBound
            cboResponsavel(i).Enabled = True
        Next
    Else
        For i = 0 To cboResponsavel.UBound
            cboResponsavel(i).Enabled = False
            cboResponsavel(i) = ""
        Next
    End If
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub chkTurma_Click()
On Error GoTo Errado
Dim rstCombo As ADODB.Recordset

    If chkTurma.Value Then
        Set rstCombo = New ADODB.Recordset
        rstCombo.Open "select distinct turma from Turmas order by turma", cnn, adOpenStatic, adLockReadOnly
        
        For i = 0 To cboTurma.UBound
            cboTurma(i).Enabled = True
            cboTurma(i).Clear
            rstCombo.MoveFirst
            Do While Not rstCombo.EOF
                If Not IsNull(rstCombo!Turma) Then
                    cboTurma(i).AddItem rstCombo!Turma
                End If
                rstCombo.MoveNext
            Loop
        Next
        rstCombo.Close
        Set rstCombo = Nothing
    Else
        For i = 0 To cboTurma.UBound
            cboTurma(i).Enabled = False
            cboTurma(i).Clear
        Next
    End If
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub dtpFim_Change()
On Error GoTo Errado

    frmOdsLista.dtpFim = dtpFim
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub dtpFimAbertura_Change()
On Error GoTo Errado

    frmOdsLista.dtpFimAbertura = dtpFimAbertura
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub dtpFimConclusao_Change()
On Error GoTo Errado

    frmOdsLista.dtpFimConclusao = dtpFimConclusao
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub dtpInicio_Change()
On Error GoTo Errado

    frmOdsLista.dtpInicio = dtpInicio
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub dtpInicioAbertura_Change()
On Error GoTo Errado

    frmOdsLista.dtpInicioAbertura = dtpInicioAbertura
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub dtpInicioConclusao_Change()
On Error GoTo Errado

    frmOdsLista.dtpInicioConclusao = dtpInicioConclusao
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Form_Load()
On Error GoTo Errado

    Frame5.Height = 495
    dtpInicio.Value = Date
    dtpFim.Value = Date
    
    Frame8.Height = 495
    dtpInicioAbertura.Value = Date
    dtpFimAbertura.Value = Date
    
    Frame11.Height = 495
    dtpInicioConclusao.Value = Date
    dtpFimConclusao.Value = Date
    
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
    frmOdsLista.optAtrazados = optAtrazados
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub


Private Sub optEstrutura_Click()
On Error GoTo Errado

    If optEstrutura.Value Then
        For i = 0 To cboEstrutura.UBound
            cboEstrutura(i).Enabled = True
        Next
    End If
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub optConcluidas_Click()
On Error GoTo Errado

    frmOdsLista.optConcluidas = optConcluidas
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub optEmAnda_Click()
On Error GoTo Errado

    frmOdsLista.optEmAnda = optEmAnda
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub optPorPeriodo_Click()
On Error GoTo Errado

    'dimensiona frame quando seleciona por periodo
    If optPorPeriodo.Value = True Then
        Frame5.Height = 855
        Else
        Frame5.Height = 495
    End If

    frmOdsLista.optPorPeriodo = optPorPeriodo
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub optSituacaoTodas_Click()
On Error GoTo Errado

    frmOdsLista.optSituacaoTodas = optSituacaoTodas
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
    
    frmOdsLista.optTodosPrevTerm = optTodosPrevTerm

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
    frmOdsLista.optTodasAbertura = optTodasAbertura
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub optPorPeriodoAbertura_Click()
On Error GoTo Errado

    'dimensiona frame quando seleciona por periodo
    If optPorPeriodoAbertura.Value = True Then
        Frame8.Height = 855
        Else
        Frame8.Height = 495
    End If

    frmOdsLista.optPorPeriodoAbertura = optPorPeriodoAbertura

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

    frmOdsLista.optTodasConclusao = optTodasConclusao

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro


End Sub
Private Sub optProPeriodoConclusao_Click()
On Error GoTo Errado

    'dimensiona frame quando seleciona por periodo
    If optProPeriodoConclusao.Value = True Then
        Frame11.Height = 855
        Else
        Frame11.Height = 495
    End If
    
    frmOdsLista.optProPeriodoConclusao = optProPeriodoConclusao
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro


End Sub

