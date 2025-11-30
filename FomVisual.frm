VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form frmFomVisual 
   ClientHeight    =   6375
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   12945
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   6375
   ScaleWidth      =   12945
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnVerOds 
      Caption         =   "Ver ODS"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2640
      TabIndex        =   42
      Top             =   5760
      Width           =   1455
   End
   Begin VB.TextBox txtOds 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
      DataField       =   "n_ods"
      DataSource      =   "Adodc1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   3600
      Locked          =   -1  'True
      TabIndex        =   40
      TabStop         =   0   'False
      Tag             =   "bloqueado"
      Text            =   "ODS"
      Top             =   240
      Width           =   855
   End
   Begin VB.CommandButton btnImprimir 
      Caption         =   "Imprimir"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   4095
      TabIndex        =   39
      Top             =   5760
      Width           =   1455
   End
   Begin VB.CommandButton btnEditar 
      Caption         =   "Editar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   7020
      TabIndex        =   36
      Top             =   5760
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.CommandButton btnOds 
      Caption         =   "Transfomar em ODS"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1320
      TabIndex        =   38
      Top             =   5760
      Width           =   2775
   End
   Begin VB.CommandButton btnSalvar 
      Caption         =   "Salvar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   7080
      TabIndex        =   37
      Top             =   5760
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   5550
      TabIndex        =   35
      Top             =   5760
      Width           =   975
   End
   Begin VB.Timer Timer1 
      Interval        =   2000
      Left            =   8280
      Top             =   5640
   End
   Begin VB.Frame frameCorpo 
      Height          =   4935
      Left            =   0
      TabIndex        =   6
      Top             =   600
      Width           =   12855
      Begin VB.Frame Frame7 
         Caption         =   "Responsável pela Disposição"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1335
         Left            =   9720
         TabIndex        =   31
         Top             =   2640
         Width           =   3015
         Begin VB.TextBox Text10 
            DataField       =   "FuncExec"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   120
            Locked          =   -1  'True
            TabIndex        =   33
            Top             =   240
            Width           =   2775
         End
         Begin VB.TextBox Text8 
            DataField       =   "dt_fim"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   1815
            Locked          =   -1  'True
            TabIndex        =   32
            Top             =   840
            Width           =   1080
         End
         Begin VB.Label Label4 
            Caption         =   "Data da disposição"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            TabIndex        =   34
            Top             =   795
            Width           =   1695
         End
      End
      Begin VB.Frame Frame6 
         Caption         =   "RT Utilizada"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   10440
         TabIndex        =   29
         Top             =   720
         Width           =   2295
         Begin VB.TextBox Text6 
            DataField       =   "rt"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   120
            Locked          =   -1  'True
            TabIndex        =   30
            Top             =   255
            Width           =   2055
         End
      End
      Begin VB.Frame Frame5 
         Caption         =   "Setor(es) Notificada(s)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   120
         TabIndex        =   24
         Top             =   4080
         Width           =   12615
         Begin VB.TextBox Text5 
            DataField       =   "Area_4"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   9525
            Locked          =   -1  'True
            TabIndex        =   28
            Top             =   240
            Width           =   3015
         End
         Begin VB.TextBox txtArea3 
            DataField       =   "Area_3"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   6390
            Locked          =   -1  'True
            TabIndex        =   27
            Top             =   240
            Width           =   3015
         End
         Begin VB.TextBox txtArea2 
            DataField       =   "Area_2"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   3255
            Locked          =   -1  'True
            TabIndex        =   26
            Top             =   240
            Width           =   3015
         End
         Begin VB.TextBox txtArea1 
            DataField       =   "Area_1"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   120
            Locked          =   -1  'True
            TabIndex        =   25
            Top             =   240
            Width           =   3015
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "Disposição (Ação Imediata)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1335
         Left            =   120
         TabIndex        =   22
         Top             =   2640
         Width           =   9495
         Begin VB.TextBox Text4 
            DataField       =   "textdisposicao"
            DataSource      =   "Adodc1"
            Height          =   1005
            Left            =   120
            Locked          =   -1  'True
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   23
            Top             =   240
            Width           =   9255
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Descrição do Evento"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1335
         Left            =   120
         TabIndex        =   20
         Top             =   1320
         Width           =   12615
         Begin VB.TextBox Text3 
            DataField       =   "textdescricao_ev"
            DataSource      =   "Adodc1"
            Height          =   1005
            Left            =   120
            Locked          =   -1  'True
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   21
            Top             =   240
            Width           =   12375
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Equipamento"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   3600
         TabIndex        =   18
         Top             =   720
         Width           =   6735
         Begin VB.TextBox txtEquipamento 
            DataField       =   "Equipamento"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   120
            Locked          =   -1  'True
            TabIndex        =   19
            Top             =   240
            Width           =   6495
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Origem"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   120
         TabIndex        =   15
         Top             =   720
         Width           =   3375
         Begin VB.TextBox txtOrigem 
            Height          =   285
            Left            =   840
            Locked          =   -1  'True
            TabIndex        =   17
            Top             =   255
            Width           =   2415
         End
         Begin VB.ComboBox cboOrigem 
            DataField       =   "Origem"
            DataSource      =   "Adodc1"
            Height          =   315
            IntegralHeight  =   0   'False
            ItemData        =   "FomVisual.frx":0000
            Left            =   120
            List            =   "FomVisual.frx":0002
            Locked          =   -1  'True
            Sorted          =   -1  'True
            TabIndex        =   16
            ToolTipText     =   "Informação"
            Top             =   240
            Width           =   660
         End
      End
      Begin VB.ComboBox cboEmitente 
         DataField       =   "funcionario"
         DataSource      =   "Adodc1"
         Height          =   315
         IntegralHeight  =   0   'False
         ItemData        =   "FomVisual.frx":0004
         Left            =   120
         List            =   "FomVisual.frx":0006
         Locked          =   -1  'True
         Sorted          =   -1  'True
         TabIndex        =   10
         ToolTipText     =   "Informação"
         Top             =   345
         Width           =   3420
      End
      Begin VB.ComboBox cboAreaEmitente 
         DataField       =   "Area"
         DataSource      =   "Adodc1"
         Height          =   315
         IntegralHeight  =   0   'False
         ItemData        =   "FomVisual.frx":0008
         Left            =   3600
         List            =   "FomVisual.frx":000A
         Locked          =   -1  'True
         Sorted          =   -1  'True
         TabIndex        =   9
         ToolTipText     =   "Informação"
         Top             =   345
         Width           =   3900
      End
      Begin VB.ComboBox cboLocalEquipto 
         DataField       =   "Local_Eqpto"
         DataSource      =   "Adodc1"
         Height          =   315
         IntegralHeight  =   0   'False
         ItemData        =   "FomVisual.frx":000C
         Left            =   7560
         List            =   "FomVisual.frx":000E
         Locked          =   -1  'True
         Sorted          =   -1  'True
         TabIndex        =   8
         ToolTipText     =   "Informação"
         Top             =   345
         Width           =   4140
      End
      Begin VB.ComboBox cboImpactante 
         DataField       =   "impactante"
         DataSource      =   "Adodc1"
         Height          =   315
         IntegralHeight  =   0   'False
         ItemData        =   "FomVisual.frx":0010
         Left            =   11760
         List            =   "FomVisual.frx":0012
         Locked          =   -1  'True
         Sorted          =   -1  'True
         TabIndex        =   7
         ToolTipText     =   "Informação"
         Top             =   345
         Width           =   1020
      End
      Begin VB.Label LabelODS 
         Caption         =   "Emitente"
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
         Index           =   17
         Left            =   120
         TabIndex        =   14
         Top             =   120
         Width           =   975
      End
      Begin VB.Label LabelODS 
         Caption         =   "Area do Emitente"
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
         Index           =   0
         Left            =   3600
         TabIndex        =   13
         Top             =   120
         Width           =   1575
      End
      Begin VB.Label LabelODS 
         Caption         =   "Local do Equipamento"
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
         Index           =   2
         Left            =   7560
         TabIndex        =   12
         Top             =   120
         Width           =   1935
      End
      Begin VB.Label LabelODS 
         Caption         =   "Impactante"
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
         Index           =   3
         Left            =   11760
         TabIndex        =   11
         Top             =   120
         Width           =   975
      End
   End
   Begin VB.Frame frameCabecalho 
      Height          =   615
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   12855
      Begin VB.TextBox Cod 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         BorderStyle     =   0  'None
         DataField       =   "n_fom"
         DataSource      =   "Adodc1"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   1320
         Locked          =   -1  'True
         TabIndex        =   3
         TabStop         =   0   'False
         Tag             =   "bloqueado"
         Text            =   "fom"
         Top             =   240
         Width           =   855
      End
      Begin VB.TextBox Text1 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         BorderStyle     =   0  'None
         DataField       =   "data"
         DataSource      =   "Adodc1"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   11040
         Locked          =   -1  'True
         TabIndex        =   2
         TabStop         =   0   'False
         Tag             =   "bloqueado"
         Text            =   "data"
         Top             =   240
         Width           =   1575
      End
      Begin VB.TextBox Text2 
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         BorderStyle     =   0  'None
         DataField       =   "concluido"
         DataSource      =   "Adodc1"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   300
         Left            =   4695
         Locked          =   -1  'True
         TabIndex        =   1
         TabStop         =   0   'False
         Tag             =   "bloqueado"
         Text            =   "situacao"
         Top             =   240
         Width           =   2760
      End
      Begin VB.Label lblOds 
         Caption         =   "ODS Nº:-"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2520
         TabIndex        =   41
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label Label25 
         Caption         =   "FOM Nº:-"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   5
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label Label1 
         Caption         =   "DATA DA ABERTURA:-"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   8040
         TabIndex        =   4
         Top             =   240
         Width           =   2895
      End
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   375
      Left            =   9120
      Top             =   5640
      Visible         =   0   'False
      Width           =   2175
      _ExtentX        =   3836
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
End
Attribute VB_Name = "frmFomVisual"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
''Tratamento de erro
'On Error GoTo Errado
'
'Exit_SemErro:
'    Exit Sub
'Errado:
'    MsgBox Err.Description
'    Resume Exit_SemErro

Private Sub btnEditar_Click()
On Error GoTo Errado

    btnSalvar.Width = btnEditar.Width
    btnSalvar.Visible = True
    btnEditar.Visible = False
    btnOds.Visible = False
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnImprimir_Click()
On Error GoTo Errado
Dim strOrdem As String
Dim ImpressoraPadrao As String

    
    rsRelat.CursorLocation = adUseClient
    rsRelat.Open Adodc1.RecordSource, cnnFom, adOpenStatic, adLockReadOnly
    
    
    Set rptRelatorioFom.DataSource = rsRelat
      
    rptRelatorioFom.Sections("section2").Controls("lblTitulo").Caption = Me.Caption & " FOM nº " & Adodc1.Recordset!n_fom
    
    rptRelatorioFom.Show vbModal
    
    rsRelat.Close


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnOds_Click()
On Error GoTo Err_Sub
Dim rst As New ADODB.Recordset
Dim JaExisteOds As Boolean

'verifica se o FOM está recebido
    rst.Open "select n_fom, n_recebido from TAB_VW_TRANSFERENCIA where n_fom=" & Adodc1.Recordset!n_fom & " and n_recebido='NÃO RECEBIDO'", cnnFom, adOpenStatic, adLockReadOnly
    If rst.RecordCount > 0 Then
        MsgBox "Este FOM consta como ""NÃO RECEBIDO"", portanto não está liberado para conversão em ODS."
        Exit Sub
    End If
    rst.Close
'verifica se já existe ods para este fom
    rst.Open "select ods,nfom from ods where nfom=" & Adodc1.Recordset!n_fom, cnn, adOpenStatic, adLockReadOnly
    If rst.RecordCount > 0 Then JaExisteOds = True Else JaExisteOds = False
    rst.Close
    
    If Not JaExisteOds Then
        If VerComando(Me.Name & ".CriarODS", "I", True) Then
            Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
            
            If MsgBox("Você deseja realmente criar uma ODS com base no FOM n° " & Adodc1.Recordset!n_fom & " ?", vbOKCancel, "Atenção!") = vbCancel Then
                Screen.MousePointer = vbDefault 'vbDefault vbHourglass
                Exit Sub
            End If
            
                 'verifica o codigo do equipto
            Dim codEqpto As String
            rst.Open "select * from geral where Descricao='" & Adodc1.Recordset.Fields("Local_Eqpto") & "'", cnn, adOpenStatic, adLockReadOnly
            If Not rst.EOF Then codEqpto = rst!Codigo
            rst.Close
            
            'Grava os dados do cabeçalho da ODS
            With Adodc1.Recordset
                    frmOdsVisual.Adodc1.Recordset.Fields("NFOM") = !n_fom
                    frmOdsVisual.Adodc1.Recordset.Fields("UNIDADE") = UnidadeHB(Mid(codEqpto, 11, 3))
                    frmOdsVisual.Adodc1.Recordset.Fields("COD_EQUIP") = codEqpto
                    frmOdsVisual.Adodc1.Recordset.Fields("EQUIPAMENTO") = !Local_Eqpto
                    frmOdsVisual.Adodc1.Recordset.Fields("DESC1").Value = !equipamento.Value & " - " & !textdescricao_ev.Value
                    frmOdsVisual.Adodc1.Recordset.Fields("PEDN").Value = "FOM-" & !n_fom
                    frmOdsVisual.Adodc1.Recordset.Fields("CLIENTE").Value = "EMAE"
                    frmOdsVisual.Adodc1.Recordset.Fields("PEDS").Value = "TOH"
                    frmOdsVisual.Adodc1.Recordset.Fields("INFORMAÇÃO").Value = !funcionario.Value
                    frmOdsVisual.Adodc1.Recordset.Fields("USINA").Value = "UHB"
                    frmOdsVisual.Adodc1.Recordset.Fields("IMPACTANTE").Value = !impactante
                    frmOdsVisual.Adodc1.Recordset.Fields("RT").Value = !rt
                    frmOdsVisual.Adodc1.Recordset.Fields("RELATÓRIO") = !textdisposicao
                    frmOdsVisual.Adodc1.Recordset.Fields("EXECUTANTE") = !FuncExec
                    frmOdsVisual.lblFom = "FOM Nº:-"
            End With
            
            frmOdsVisual.lblFom.Visible = True
            frmOdsVisual.txtFom.Visible = True
            
            Screen.MousePointer = vbDefault 'vbDefault vbHourglass
            frmOdsVisual.Show vbModal, Me
        End If
    Else
        MsgBox "Desculpe-me, mas já existe ODS para este numero de FOM."
    End If
    
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
    Unload Me
    
Exit_Sub:
    Exit Sub

Err_Sub:
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
    MsgBox Err.Description
    Resume Exit_Sub


End Sub

Private Sub btnSair_Click()

    If btnSalvar.Visible Then
       Select Case MsgBox("Deseja salvar as alterações?", vbYesNoCancel)
        Case Is = vbCancel
            Exit Sub
        Case Is = vbNo
            Unload Me
        Case Is = vbYes
            MsgBox "Alterações salvas com sucesso."
            Unload Me
        End Select
    Else
        Unload Me
    End If
        

End Sub

Private Sub btnSalvar_Click()

    btnSalvar.Visible = False
    btnEditar.Visible = True
    btnOds.Visible = True

End Sub

Private Sub btnVerOds_Click()
    
    strFormulario = "frmFomVisual"
    cOperacao = "Visualizar"
    frmOdsVisual.Show vbModal, Me
    strFormulario = ""

End Sub

Private Sub Form_Load()
Dim rstVerifica As New ADODB.Recordset

    Select Case strFomOperacao
        Case Is = "Visualizar"
            Me.Caption = "FOM - Formulário de Oportunidade de Melhoria - Visualização"
        Case Is = "Alterar"
            Me.Caption = "FOM - Formulário de Oportunidade de Melhoria - Alteração"
    End Select

    Adodc1.ConnectionString = strConnectFom
    Adodc1.RecordSource = fomCampos & fomTabela & "where n_fom=" & intNumeroFom & " " & fomOrdem
    Adodc1.Refresh
    
    'verifica se existe ods para este fom
    rstVerifica.Open "select ods,nfom from ods where nfom=" & Adodc1.Recordset!n_fom, cnn, adOpenStatic, adLockReadOnly
    If rstVerifica.RecordCount > 0 Then
        btnOds.Visible = False
        btnVerOds.Visible = True
    Else
        btnOds.Visible = True
        btnVerOds.Visible = False
    End If
    rstVerifica.Close
    
    'verifica a descrição de origem do fom
    If cboOrigem <> "" Then
        rstVerifica.Open "select origem from origem where [Número]=" & cboOrigem, cnnFom, adOpenStatic, adLockReadOnly
        txtOrigem = rstVerifica!origem
        rstVerifica.Close
    End If
    
    btnOds.Enabled = cPlanejamento
    btnEditar.Enabled = cPlanejamento
    

End Sub

Private Sub Timer1_Timer()

'    Label2.Visible = Not Label2.Visible

End Sub
