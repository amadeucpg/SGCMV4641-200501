VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmOsVisual 
   ClientHeight    =   5535
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   11760
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   5535
   ScaleWidth      =   11760
   StartUpPosition =   2  'CenterScreen
   Begin MSComCtl2.MonthView Calendar1 
      Height          =   2370
      Left            =   5520
      TabIndex        =   30
      Top             =   2280
      Visible         =   0   'False
      Width           =   2490
      _ExtentX        =   4392
      _ExtentY        =   4180
      _Version        =   393216
      ForeColor       =   -2147483630
      BackColor       =   -2147483633
      Appearance      =   1
      StartOfWeek     =   177864705
      CurrentDate     =   39898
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
      Left            =   1080
      TabIndex        =   16
      Top             =   5040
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
      Left            =   5940
      TabIndex        =   13
      Top             =   5040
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
      Left            =   3000
      TabIndex        =   15
      Top             =   5040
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
      Left            =   6000
      TabIndex        =   14
      Top             =   5040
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
      Left            =   7080
      TabIndex        =   12
      Top             =   5040
      Width           =   975
   End
   Begin VB.Timer Timer1 
      Interval        =   2000
      Left            =   8760
      Top             =   5040
   End
   Begin VB.Frame frameCorpo 
      Height          =   4215
      Left            =   0
      TabIndex        =   5
      Top             =   720
      Width           =   11655
      Begin VB.Frame Frame6 
         Height          =   735
         Left            =   120
         TabIndex        =   33
         Top             =   120
         Width           =   11415
         Begin VB.ComboBox cboAreaEmitente 
            DataField       =   "Area Executante"
            DataSource      =   "Adodc1"
            Height          =   315
            IntegralHeight  =   0   'False
            ItemData        =   "OsVisual.frx":0000
            Left            =   3360
            List            =   "OsVisual.frx":0002
            Locked          =   -1  'True
            Sorted          =   -1  'True
            TabIndex        =   36
            ToolTipText     =   "Informação"
            Top             =   345
            Width           =   3660
         End
         Begin VB.ComboBox cboEmitente 
            DataField       =   "executante"
            DataSource      =   "Adodc1"
            Height          =   315
            IntegralHeight  =   0   'False
            ItemData        =   "OsVisual.frx":0004
            Left            =   120
            List            =   "OsVisual.frx":0006
            Locked          =   -1  'True
            Sorted          =   -1  'True
            TabIndex        =   35
            ToolTipText     =   "Informação"
            Top             =   345
            Width           =   3180
         End
         Begin VB.ComboBox cboRtUtilizada 
            DataField       =   "RT"
            DataSource      =   "Adodc1"
            Height          =   315
            IntegralHeight  =   0   'False
            ItemData        =   "OsVisual.frx":0008
            Left            =   7080
            List            =   "OsVisual.frx":000A
            Locked          =   -1  'True
            Sorted          =   -1  'True
            TabIndex        =   34
            ToolTipText     =   "Informação"
            Top             =   345
            Width           =   4260
         End
         Begin VB.Label LabelODS 
            Caption         =   "Area  Executante"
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
            Left            =   3360
            TabIndex        =   39
            Top             =   120
            Width           =   1575
         End
         Begin VB.Label LabelODS 
            Caption         =   "Executante"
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
            TabIndex        =   38
            Top             =   120
            Width           =   975
         End
         Begin VB.Label LabelODS 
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
            Height          =   255
            Index           =   1
            Left            =   7080
            TabIndex        =   37
            Top             =   120
            Width           =   1575
         End
      End
      Begin VB.Frame Frame5 
         Caption         =   "Datas"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   975
         Left            =   9360
         TabIndex        =   26
         Top             =   1440
         Width           =   2175
         Begin VB.CommandButton Command1 
            Caption         =   "..."
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Left            =   1680
            Style           =   1  'Graphical
            TabIndex        =   32
            ToolTipText     =   "Chama tabela"
            Top             =   240
            Visible         =   0   'False
            Width           =   375
         End
         Begin VB.TextBox txtInicio 
            DataField       =   "INICIO"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "d/MM/yyyy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   3
            EndProperty
            DataSource      =   "Adodc1"
            Height          =   300
            Left            =   720
            Locked          =   -1  'True
            TabIndex        =   31
            ToolTipText     =   "Conclusão"
            Top             =   240
            Width           =   975
         End
         Begin VB.TextBox Text6 
            DataField       =   "fim"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "dd/MM yyyy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   3
            EndProperty
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   720
            Locked          =   -1  'True
            TabIndex        =   29
            Top             =   600
            Width           =   975
         End
         Begin VB.Label LabelODS 
            Caption         =   "Fim"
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
            Left            =   120
            TabIndex        =   28
            Top             =   600
            Width           =   495
         End
         Begin VB.Label LabelODS 
            Caption         =   "Inicio"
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
            Left            =   120
            TabIndex        =   27
            Top             =   240
            Width           =   495
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Doc. de Referência"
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
         Left            =   9600
         TabIndex        =   21
         Top             =   2760
         Width           =   1935
         Begin VB.TextBox Text11 
            DataField       =   "PIEI_3"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   720
            Locked          =   -1  'True
            TabIndex        =   25
            Top             =   960
            Width           =   1095
         End
         Begin VB.TextBox Text9 
            DataField       =   "PIEI_2"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   720
            Locked          =   -1  'True
            TabIndex        =   24
            Top             =   600
            Width           =   1095
         End
         Begin VB.TextBox Text7 
            DataField       =   "PIEI_1"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   720
            Locked          =   -1  'True
            TabIndex        =   23
            Top             =   240
            Width           =   1095
         End
         Begin VB.TextBox Text5 
            DataField       =   "doc"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   120
            Locked          =   -1  'True
            TabIndex        =   22
            Top             =   240
            Width           =   495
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
         TabIndex        =   10
         Top             =   2760
         Width           =   9135
         Begin VB.TextBox Text4 
            DataField       =   "DISPOSIÇÃO"
            DataSource      =   "Adodc1"
            Height          =   1005
            Left            =   120
            Locked          =   -1  'True
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   11
            Top             =   240
            Width           =   8895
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
         TabIndex        =   8
         Top             =   1440
         Width           =   9135
         Begin VB.TextBox Text3 
            DataField       =   "DESCRICAO"
            DataSource      =   "Adodc1"
            Height          =   1005
            Left            =   120
            Locked          =   -1  'True
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   9
            Top             =   240
            Width           =   8895
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Local do Equipamento/Equipamento"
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
         TabIndex        =   6
         Top             =   840
         Width           =   11415
         Begin VB.ComboBox cboLocalEquipto 
            DataField       =   "local"
            DataSource      =   "Adodc1"
            Height          =   315
            IntegralHeight  =   0   'False
            ItemData        =   "OsVisual.frx":000C
            Left            =   120
            List            =   "OsVisual.frx":000E
            Locked          =   -1  'True
            Sorted          =   -1  'True
            TabIndex        =   20
            ToolTipText     =   "Informação"
            Top             =   240
            Width           =   4740
         End
         Begin VB.TextBox txtEquipamento 
            DataField       =   "Equipamento"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   5040
            Locked          =   -1  'True
            TabIndex        =   7
            Top             =   240
            Width           =   6255
         End
      End
   End
   Begin VB.Frame frameCabecalho 
      Height          =   615
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11655
      Begin VB.TextBox Text2 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         BorderStyle     =   0  'None
         DataField       =   "situacao"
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
         Left            =   4680
         Locked          =   -1  'True
         TabIndex        =   19
         TabStop         =   0   'False
         Tag             =   "bloqueado"
         Text            =   "situacao"
         Top             =   240
         Width           =   1560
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
         TabIndex        =   17
         TabStop         =   0   'False
         Tag             =   "bloqueado"
         Text            =   "ODS"
         Top             =   240
         Width           =   855
      End
      Begin VB.TextBox Cod 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000004&
         BorderStyle     =   0  'None
         DataField       =   "OS Nº"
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
         Left            =   1080
         Locked          =   -1  'True
         TabIndex        =   2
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
         Left            =   9720
         Locked          =   -1  'True
         TabIndex        =   1
         TabStop         =   0   'False
         Tag             =   "bloqueado"
         Text            =   "data"
         Top             =   240
         Width           =   1575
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
         TabIndex        =   18
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label Label25 
         Caption         =   "OS Nº:-"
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
         TabIndex        =   4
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
         Left            =   6840
         TabIndex        =   3
         Top             =   240
         Width           =   2895
      End
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   375
      Left            =   9360
      Top             =   4920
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
Attribute VB_Name = "frmOsVisual"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnEditar_Click()

    btnSalvar.Width = btnEditar.Width
    btnSalvar.Visible = True
    btnEditar.Visible = False
    btnOds.Visible = False

End Sub

Private Sub btnF3Conclusão_Click()

    Calendar1.Top = txtInicio.Top + txtInicio.Height
    Calendar1.Left = txtInicio.Left - Calendar1.Width + txtInicio.Width

    If (txtInicio.Text <> "") Or IsNull(txtInicio) Then
        Calendar1.Value = txtInicio.Text
    Else
        Calendar1.Value = Date
    End If
    
    Calendar1.Visible = True
    Calendar1.SetFocus

End Sub

Private Sub btnImprimir_Click()
On Error GoTo Errado
Dim strOrdem As String
Dim ImpressoraPadrao As String

    
    rsRelat.CursorLocation = adUseClient
    rsRelat.Open Adodc1.RecordSource, cnnFom, adOpenStatic, adLockReadOnly
    
    
    Set rptRelatorioOs.DataSource = rsRelat
      
    rptRelatorioOs.Sections("section2").Controls("lblTitulo").Caption = Me.Caption & " OS nº " & Adodc1.Recordset.Fields("OS Nº")
    rptRelatorioOs.Show vbModal
    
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

'verifica se já existe ods para este fom
    rst.Open "select ods,nfom from ods where nfom=" & Adodc1.Recordset![OS Nº], cnn, adOpenStatic, adLockReadOnly
    If rst.RecordCount > 0 Then JaExisteOds = True Else JaExisteOds = False
    rst.Close
    
    If Not JaExisteOds Then
        If VerComando(Me.Name & ".CriarODS", "I", True) Then
            Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
            
            If MsgBox("Você deseja realmente criar uma ODS com base na os n° " & Adodc1.Recordset![OS Nº] & " ?", vbOKCancel, "Atenção!") = vbCancel Then
                Screen.MousePointer = vbDefault 'vbDefault vbHourglass
                Exit Sub
            End If
            
                 'verifica o codigo do equipto
            Dim codEqpto As String
            rst.Open "select * from geral where Descricao='" & Adodc1.Recordset.Fields("LOCAL") & "'", cnn, adOpenStatic, adLockReadOnly
            If Not rst.EOF Then codEqpto = rst!Codigo
            rst.Close
            
            
            'Grava os dados do cabeçalho da ODS
            With Adodc1.Recordset
                frmOdsVisual.Adodc1.Recordset.Fields("NFOM") = ![OS Nº]
                frmOdsVisual.Adodc1.Recordset.Fields("UNIDADE") = UnidadeHB(Mid(codEqpto, 11, 3))
                frmOdsVisual.Adodc1.Recordset.Fields("COD_EQUIP") = codEqpto
                frmOdsVisual.Adodc1.Recordset.Fields("EQUIPAMENTO") = !LOCAL
                frmOdsVisual.Adodc1.Recordset.Fields("DESC1").Value = !equipamento.Value & " - " & !DESCRICAO.Value
                frmOdsVisual.Adodc1.Recordset.Fields("PEDN").Value = "OS-" & ![OS Nº]
                frmOdsVisual.Adodc1.Recordset.Fields("CLIENTE").Value = "EMAE"
                frmOdsVisual.Adodc1.Recordset.Fields("PEDS").Value = "TOH"
                frmOdsVisual.Adodc1.Recordset.Fields("RELATÓRIO").Value = ![DISPOSIÇÃO]
                frmOdsVisual.Adodc1.Recordset.Fields("EXECUTANTE").Value = !EXECUTANTE
                frmOdsVisual.Adodc1.Recordset.Fields("RT").Value = !rt
                frmOdsVisual.Adodc1.Recordset.Fields("USINA").Value = "UHB"
                frmOdsVisual.Adodc1.Recordset.Fields("IMPACTANTE").Value = !impactante
                frmOdsVisual.lblFom = "OS Nº:-"
            End With
            
            frmOdsVisual.lblFom.Visible = True
            frmOdsVisual.txtFom.Visible = True
            
            Screen.MousePointer = vbDefault 'vbDefault vbHourglass
            frmOdsVisual.Show vbModal, Me
        End If
    Else
        MsgBox "Desculpe-me, mas já existe ODS para este numero de OS."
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

Private Sub Form_Load()
Dim rstVerifica As New ADODB.Recordset

    Select Case strFomOperacao
        Case Is = "Visualizar"
            Me.Caption = "OS - Ordem de Serviço - Visualização"
        Case Is = "Alterar"
            Me.Caption = "OS - Ordem de Serviço - Alteração"
    End Select

    Adodc1.ConnectionString = strConnectFom
    Adodc1.RecordSource = fomCampos & fomTabela & "where [OS Nº]=" & intNumeroFom & " " & fomOrdem
    Adodc1.Refresh
    
    btnOds.Enabled = cPlanejamento
    btnEditar.Enabled = cPlanejamento

End Sub
