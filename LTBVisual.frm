VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmLTBVisual 
   Caption         =   "LTB"
   ClientHeight    =   6810
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11505
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   6810
   ScaleWidth      =   11505
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnImprimir 
      Caption         =   "Imprimir LTB"
      Height          =   375
      Left            =   600
      TabIndex        =   49
      Top             =   6240
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Frame FrameCadastro 
      BorderStyle     =   0  'None
      Height          =   5460
      Left            =   120
      TabIndex        =   13
      Top             =   480
      Width           =   11280
      Begin VB.CommandButton Command3 
         BackColor       =   &H00C0FFFF&
         Caption         =   "..."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   1080
         Style           =   1  'Graphical
         TabIndex        =   52
         ToolTipText     =   "Chama tabela"
         Top             =   5040
         Width           =   375
      End
      Begin VB.CommandButton Command2 
         BackColor       =   &H00C0FFFF&
         Caption         =   "..."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   4800
         Style           =   1  'Graphical
         TabIndex        =   51
         ToolTipText     =   "Chama tabela"
         Top             =   1515
         Width           =   375
      End
      Begin VB.CommandButton Command1 
         BackColor       =   &H00C0FFFF&
         Caption         =   "..."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   1080
         Style           =   1  'Graphical
         TabIndex        =   50
         ToolTipText     =   "Chama tabela"
         Top             =   1515
         Width           =   375
      End
      Begin VB.CommandButton btnF3Autorizado 
         BackColor       =   &H00C0FFFF&
         Caption         =   "..."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   9540
         Style           =   1  'Graphical
         TabIndex        =   48
         ToolTipText     =   "Chama tabela"
         Top             =   3210
         Width           =   375
      End
      Begin MSComCtl2.MonthView Calendar1 
         Height          =   2370
         Left            =   1845
         TabIndex        =   47
         Top             =   1800
         Visible         =   0   'False
         Width           =   2490
         _ExtentX        =   4392
         _ExtentY        =   4180
         _Version        =   393216
         ForeColor       =   -2147483630
         BackColor       =   -2147483633
         Appearance      =   1
         StartOfWeek     =   148766721
         CurrentDate     =   39925
      End
      Begin VB.CommandButton btnF3Habilitado 
         BackColor       =   &H00C0FFFF&
         Caption         =   "..."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   4530
         Style           =   1  'Graphical
         TabIndex        =   31
         ToolTipText     =   "Chama tabela"
         Top             =   3210
         Width           =   375
      End
      Begin VB.TextBox edSolicitante 
         DataField       =   "habilitado"
         DataSource      =   "Adodc1"
         Height          =   285
         Left            =   90
         TabIndex        =   30
         ToolTipText     =   "Escreva o nome do habilitado ou click no botão ao lado para obter uma lista de habilitados."
         Top             =   3210
         Width           =   4440
      End
      Begin VB.CommandButton btnF3DataFin 
         BackColor       =   &H00C0FFFF&
         Caption         =   "..."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   6975
         Style           =   1  'Graphical
         TabIndex        =   29
         ToolTipText     =   "Chama tabela"
         Top             =   1515
         Width           =   375
      End
      Begin VB.TextBox edObservacao 
         DataField       =   "finalidade"
         DataSource      =   "Adodc1"
         Height          =   825
         Left            =   120
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   28
         Tag             =   "1"
         Text            =   "LTBVisual.frx":0000
         Top             =   2100
         Width           =   11070
      End
      Begin VB.ComboBox Combo1 
         DataField       =   "local"
         DataSource      =   "Adodc1"
         Height          =   315
         ItemData        =   "LTBVisual.frx":0007
         Left            =   90
         List            =   "LTBVisual.frx":0014
         TabIndex        =   27
         Tag             =   "1"
         Top             =   300
         Width           =   5280
      End
      Begin VB.TextBox txtunidade 
         DataField       =   "unidade"
         DataSource      =   "Adodc1"
         Height          =   285
         Left            =   5670
         TabIndex        =   26
         Top             =   300
         Width           =   1680
      End
      Begin VB.TextBox txtequipamento 
         DataField       =   "equipamento"
         DataSource      =   "Adodc1"
         Height          =   285
         Left            =   90
         TabIndex        =   25
         Top             =   885
         Width           =   11055
      End
      Begin VB.TextBox txthorini 
         DataField       =   "hor ini"
         DataSource      =   "Adodc1"
         Height          =   285
         Left            =   90
         Locked          =   -1  'True
         TabIndex        =   24
         Top             =   1530
         Width           =   990
      End
      Begin VB.TextBox txtdatini 
         DataField       =   "dat ini"
         DataSource      =   "Adodc1"
         Height          =   285
         Left            =   1845
         Locked          =   -1  'True
         TabIndex        =   23
         Top             =   1530
         Width           =   1155
      End
      Begin VB.TextBox txthorter 
         DataField       =   "hor ter"
         DataSource      =   "Adodc1"
         Height          =   285
         Left            =   3780
         Locked          =   -1  'True
         TabIndex        =   22
         Top             =   1530
         Width           =   990
      End
      Begin VB.TextBox txtdatter 
         DataField       =   "dat ter"
         DataSource      =   "Adodc1"
         Height          =   285
         Left            =   5730
         Locked          =   -1  'True
         TabIndex        =   21
         Top             =   1530
         Width           =   1200
      End
      Begin VB.TextBox txtods 
         DataField       =   "ods"
         DataMember      =   "Licença"
         DataSource      =   "Adodc1"
         Height          =   285
         Left            =   3915
         TabIndex        =   20
         Top             =   5130
         Width           =   1095
      End
      Begin VB.CommandButton btnF3DataIni 
         BackColor       =   &H00C0FFFF&
         Caption         =   "..."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   3000
         Style           =   1  'Graphical
         TabIndex        =   19
         ToolTipText     =   "Chama tabela"
         Top             =   1515
         Width           =   375
      End
      Begin VB.TextBox Text1 
         DataField       =   "autorizado"
         DataSource      =   "Adodc1"
         Height          =   285
         Left            =   5265
         Locked          =   -1  'True
         TabIndex        =   18
         Top             =   3210
         Width           =   4275
      End
      Begin VB.TextBox Text2 
         DataField       =   "observações"
         DataSource      =   "Adodc1"
         Height          =   825
         Left            =   120
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   17
         Text            =   "LTBVisual.frx":006B
         Top             =   3855
         Width           =   10950
      End
      Begin VB.TextBox Text3 
         DataField       =   "hor aut"
         DataMember      =   "Licença"
         DataSource      =   "Adodc1"
         Height          =   285
         Left            =   90
         Locked          =   -1  'True
         TabIndex        =   16
         Top             =   5055
         Width           =   990
      End
      Begin VB.TextBox edDataAut 
         DataField       =   "dat aut"
         DataMember      =   "Licença"
         DataSource      =   "Adodc1"
         Height          =   285
         Left            =   2205
         Locked          =   -1  'True
         TabIndex        =   15
         Top             =   5100
         Width           =   1155
      End
      Begin VB.CommandButton btnF3DataAut 
         BackColor       =   &H00C0FFFF&
         Caption         =   "..."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   3360
         Style           =   1  'Graphical
         TabIndex        =   14
         ToolTipText     =   "Chama tabela"
         Top             =   5100
         Width           =   375
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
         Caption         =   "Habilitado"
         Height          =   195
         Index           =   8
         Left            =   60
         TabIndex        =   46
         Top             =   2970
         Width           =   705
      End
      Begin VB.Label Label4 
         Caption         =   "Observação"
         Height          =   255
         Left            =   60
         TabIndex        =   45
         Top             =   3615
         Width           =   2775
      End
      Begin VB.Label Label2 
         Caption         =   "Local"
         Height          =   285
         Left            =   -480
         TabIndex        =   44
         Top             =   0
         Width           =   1620
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Unidade"
         Height          =   195
         Index           =   2
         Left            =   5640
         TabIndex        =   43
         Top             =   45
         Width           =   600
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Equipamento"
         Height          =   195
         Index           =   3
         Left            =   60
         TabIndex        =   42
         Top             =   645
         Width           =   930
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Hora inicial"
         Height          =   195
         Index           =   5
         Left            =   60
         TabIndex        =   41
         Top             =   1290
         Width           =   780
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Data inicial"
         Height          =   195
         Index           =   6
         Left            =   1845
         TabIndex        =   40
         Top             =   1290
         Width           =   780
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Hora final"
         Height          =   195
         Index           =   7
         Left            =   3795
         TabIndex        =   39
         Top             =   1290
         Width           =   675
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Data final"
         Height          =   195
         Index           =   0
         Left            =   5745
         TabIndex        =   38
         Top             =   1290
         Width           =   675
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
         Caption         =   "Finalidade"
         Height          =   195
         Index           =   9
         Left            =   60
         TabIndex        =   37
         Top             =   1875
         Width           =   720
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
         Caption         =   "Autorizado"
         Height          =   195
         Index           =   10
         Left            =   5280
         TabIndex        =   36
         Top             =   2970
         Width           =   750
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
         Caption         =   "Local"
         Height          =   195
         Index           =   1
         Left            =   60
         TabIndex        =   35
         Top             =   0
         Width           =   390
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
         Caption         =   "ODS"
         Height          =   195
         Index           =   11
         Left            =   3885
         TabIndex        =   34
         Top             =   4875
         Width           =   345
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Hora Autorização"
         Height          =   195
         Index           =   4
         Left            =   60
         TabIndex        =   33
         Top             =   4845
         Width           =   1230
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Data da autorização"
         Height          =   195
         Index           =   12
         Left            =   2205
         TabIndex        =   32
         Top             =   4860
         Width           =   1440
      End
   End
   Begin VB.CommandButton btnHelp 
      Height          =   375
      Left            =   5685
      Picture         =   "LTBVisual.frx":0072
      Style           =   1  'Graphical
      TabIndex        =   12
      ToolTipText     =   "Ajuda"
      Top             =   6315
      Width           =   375
   End
   Begin VB.CommandButton btnSair 
      Height          =   375
      Left            =   3855
      Picture         =   "LTBVisual.frx":01E4
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Cancela"
      Top             =   6315
      Width           =   375
   End
   Begin VB.CommandButton btnOk 
      Height          =   375
      Left            =   3495
      Picture         =   "LTBVisual.frx":02E6
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Sai salvando"
      Top             =   6315
      Width           =   375
   End
   Begin VB.CommandButton btnPrimeiroReg 
      Height          =   375
      Left            =   4215
      Picture         =   "LTBVisual.frx":03E8
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Primeiro registro"
      Top             =   6315
      Width           =   375
   End
   Begin VB.CommandButton btnVoltaReg 
      Height          =   375
      Left            =   4575
      Picture         =   "LTBVisual.frx":04EA
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Volta um registro"
      Top             =   6315
      Width           =   375
   End
   Begin VB.CommandButton btnAvancaReg 
      Height          =   375
      Left            =   4935
      Picture         =   "LTBVisual.frx":065C
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Avança registro"
      Top             =   6315
      Width           =   375
   End
   Begin VB.CommandButton btnUltimoReg 
      Height          =   375
      Left            =   5295
      Picture         =   "LTBVisual.frx":07CE
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Último registro"
      Top             =   6315
      Width           =   375
   End
   Begin VB.TextBox edProcura 
      Height          =   285
      Left            =   6570
      TabIndex        =   4
      Text            =   "1"
      Top             =   6315
      Width           =   735
   End
   Begin VB.CommandButton btnLocalizar 
      Height          =   375
      Left            =   7290
      Picture         =   "LTBVisual.frx":08D0
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   6315
      Width           =   375
   End
   Begin VB.TextBox Cod 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
      DataField       =   "Lic"
      DataSource      =   "Adodc1"
      Enabled         =   0   'False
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
      Left            =   2490
      TabIndex        =   0
      Text            =   "Lic"
      Top             =   0
      Width           =   1695
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   8220
      Top             =   6315
      Visible         =   0   'False
      Width           =   1935
      _ExtentX        =   3413
      _ExtentY        =   582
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
   Begin VB.Label Label1 
      Caption         =   "Proc."
      Height          =   375
      Left            =   6090
      TabIndex        =   5
      Top             =   6315
      Width           =   375
   End
   Begin VB.Label lblOperacao 
      Caption         =   "Operação atual:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   4440
      TabIndex        =   2
      Top             =   0
      Width           =   8415
   End
   Begin VB.Label Label25 
      Caption         =   "CEM - Licença nº: "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   2460
   End
End
Attribute VB_Name = "frmLTBVisual"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'Tratamento de erros
'On Error GoTo Errado
'
'
'Exit_SemErro:
'    Exit Sub
'Errado:
'    MsgBox Err.Description
'    Resume Exit_SemErro

Private Sub btnF3Comprador_Click()
    frmF3.lblTabela.Caption = "CEM - Pessoal"
    frmF3.chkAjustar.Value = 1
    frmF3.Text3.Text = "3"
    frmF3.Adodc1.RecordSource = "SELECT SIGLA, NOME, CARGO, REGISTRO FROM PESSOAL WHERE [SAÍDA] IS NULL ORDER BY SIGLA"
    frmF3.Adodc1.Refresh
    frmF3.Show vbModal, Me
    
    If lOk Then
        Adodc1.Recordset.Fields("COMPRADOR").Value = cRetorno1
        Adodc1.Recordset.Fields("CARGO").Value = cRetorno2
        Adodc1.Recordset.Fields("REGISTRO").Value = cRetorno3
    End If
    
End Sub

Private Sub Adodc1_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
    If cOperacao <> "Incluir" And Not Adodc1.Recordset.EOF Then
        edProcura.Text = Adodc1.Recordset.Fields("LIC").Value
    End If
End Sub

Private Sub btnF3Autorizado_Click()
    strLocal = "GP"
    frmF3.lblTabela.Caption = "CEM - Pessoal"
    frmF3.chkAjustar.Value = 1
    frmF3.Adodc1.RecordSource = "SELECT REGISTRO,NOME, Local FROM PESSOALQQ WHERE lOCAL LIKE '%GP%' AND LTB='Autorizada' ORDER BY NOME"
    frmF3.Adodc1.Refresh
    
    frmF3.Show vbModal, Me
    If lOk Then
        Adodc1.Recordset.Fields("AUTORIZADO").Value = cRetorno2
    End If
End Sub

Private Sub btnF3DataAut_Click()
    If edDataAut.Text <> "" Then
        Calendar1.Value = edDataAut.Text
    Else
        Calendar1.Value = Date
    End If
    
    Set oObjeto = edDataAut
    
    Calendar1.Left = edDataAut.Left
    Calendar1.Top = edDataAut.Top - Calendar1.Height
    Calendar1.Visible = True
    Calendar1.SetFocus
End Sub

Private Sub btnF3DataFin_Click()
    If txtdatter.Text <> "" Then
        Calendar1.Value = txtdatter.Text
    Else
        Calendar1.Value = Date
    End If
    
    Set oObjeto = txtdatter
    
    
    Calendar1.Left = txtdatter.Left
    Calendar1.Top = txtdatter.Top + txtdatter.Height
    Calendar1.Visible = True
    Calendar1.SetFocus
End Sub

Private Sub btnF3DataIni_Click()
    If txtdatini.Text <> "" Then
        Calendar1.Value = txtdatini.Text
    Else
        Calendar1.Value = Date
    End If
    
    Set oObjeto = txtdatini
    
    Calendar1.Left = txtdatini.Left
    Calendar1.Top = txtdatini.Top + txtdatini.Height
    Calendar1.Visible = True
    Calendar1.SetFocus
End Sub

Private Sub btnF3Habilitado_Click()
    strLocal = "GP"
    frmF3.lblTabela.Caption = "CEM - Pessoal"
    frmF3.chkAjustar.Value = 1
    frmF3.Adodc1.RecordSource = "SELECT REGISTRO,NOME, local FROM PESSOALqq WHERE Local like '%" & strLocal & "%' ORDER BY NOME"
    frmF3.Adodc1.Refresh
    
    frmF3.Show vbModal, Me
    
    If lOk Then
        Adodc1.Recordset.Fields("HABILITADO").Value = cRetorno2
    End If
End Sub

Private Sub btnImprimir_Click()
On Error GoTo Errado

    rsRelat.Open "select * from [licença] where lic=" & Adodc1.Recordset.Fields("LIC"), cnn, adOpenStatic, adLockReadOnly
    
    Set rptLicenca.DataSource = rsRelat
    
    rptLicenca.Sections("section2").Controls("lbllicenca").Caption = rsRelat("lic")
    rptLicenca.Sections("section1").Controls("lblTempo").Caption = CalcTempo(rsRelat("dat ini"), rsRelat("dat ter"), rsRelat("hor ini"), rsRelat("hor ter"))
    
    If booErro Then
        booErro = False
        rsRelat.Close
        Exit Sub
    End If
    
    rptLicenca.Show vbModal, Me


'Tratamento de erros
Exit_SemErro:
    rsRelat.Close
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
End Sub

Private Sub btnLocalizar_Click()
On Error GoTo Err_btnLocalizarReg_Click
    Dim cPesq As String
    
    If IsNull(edProcura) Then
        MsgBox "Desculpe-me, mas você não digitou o número do Licença p/ eu procurar"
        edProcura.SetFocus
    Else
        cPesq = edProcura.Text
        Adodc1.Recordset.MoveFirst
        Adodc1.Recordset.Find "Licença ='" & cPesq & "'", , , 1
        
        If Adodc1.Recordset.EOF Then
            MsgBox "Desculpe-me, mas não pude localizar o Licença " & edProcura.Text
            
            Adodc1.Recordset.MoveFirst
        End If
    End If
Exit_btnLocalizarReg_Click:
    Exit Sub

Err_btnLocalizarReg_Click:
    MsgBox Err.Description
    Resume Exit_btnLocalizarReg_Click

End Sub

Private Sub btnOk_Click()
    Dim nRec As Integer
    
    If (cOperacao = "Incluir") Or (cOperacao = "Alterar") Then
        If Not Requerido(Me) Then
            Exit Sub
        End If
        
        Adodc1.Recordset.Update
        Unload Me
            
        If cOperacao = "Incluir" Then
            Unload frmLTBLista
            frmLTBLista.Show
            frmLTBLista.Adodc1.Recordset.MoveLast
        Else: cOperacao = "Alterar"
            nRec = frmLTBLista.Adodc1.Recordset.AbsolutePosition - 1
            frmLTBLista.Adodc1.Recordset.Requery
            frmLTBLista.Adodc1.Recordset.Move nRec
        End If
    Else
        Unload Me
    End If
End Sub

Private Sub btnPrimeiroReg_Click()
    Adodc1.Recordset.MoveFirst
    edProcura.Text = Adodc1.Recordset.Fields("LIC").Value
    btnAvancaReg.Enabled = True
    btnVoltaReg.Enabled = False
End Sub


Private Sub btnVoltaReg_Click()
    If Adodc1.Recordset.AbsolutePosition <> 1 Then
        Adodc1.Recordset.MovePrevious
        edProcura.Text = Adodc1.Recordset.Fields("LIC").Value
        btnAvancaReg.Enabled = True
    Else
        btnVoltaReg.Enabled = False
    End If
End Sub

Private Sub btnAvancaReg_Click()
    If Adodc1.Recordset.AbsolutePosition <> Adodc1.Recordset.RecordCount Then
        Adodc1.Recordset.MoveNext
        edProcura.Text = Adodc1.Recordset.Fields("LIC").Value
        btnVoltaReg.Enabled = True
    Else
        btnAvancaReg.Enabled = False
    End If
End Sub

Private Sub btnUltimoReg_Click()
    Adodc1.Recordset.MoveLast
    edProcura.Text = Adodc1.Recordset.Fields("LIC").Value
    btnAvancaReg.Enabled = False
    btnVoltaReg.Enabled = True
End Sub

Private Sub btnSair_Click()
On Error GoTo Err_btnSair_Click
        
    If cOperacao <> "Visualizar" Then
        If MsgBox("Você deseja realmente sair deste formulário e perder as alterações ?", vbOKCancel, "Atenção!") = vbOK Then
            
            Adodc1.Recordset.Cancel
            Unload Me
        End If
    Else
        Unload Me
    End If
Exit_btnSair_Click:
    Exit Sub

Err_btnSair_Click:
    'Caso o Undo não esteja disponível, gerará um erro, assim
    Unload Me
    
    Resume Exit_btnSair_Click

End Sub

Private Sub Calendar1_DblClick()
    oObjeto.Text = Calendar1.Value
    oObjeto.SetFocus
    Calendar1_LostFocus
End Sub

Private Sub Calendar1_LostFocus()
    'Tentei mudar o DataField do calendário, mas não resolveu, por isso essas linhas...
    'Os eventos no VB são deploráveis, nem o visible = false no calendário funcionou...
    oObjeto.Text = Calendar1.Value
    Calendar1.Visible = False
    oObjeto.SetFocus
End Sub

Private Sub edODS_DblClick()
    Dim cCod As String
    If cOperacao = "Visualizar" Then
        If Not IsLoaded("frmOdsVisual") Then
            Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
            frmOdsLista.Show vbModal, Me
            frmOdsVisual.Show vbModal, Me
        End If
        
        Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
        cCod = Adodc1.Recordset.Fields("ODS").Value
        
        frmOdsVisual.Adodc1.Recordset.Find "ODS = " & cCod, , , 1
        
        'Unload frmLTBVisual
        'Unload frmLTBLista
        Screen.MousePointer = vbDefault 'vbDefault vbHourglass
    End If
End Sub

Private Sub Command1_Click()

    frmF3.lblTabela.Caption = "Horário"
    frmF3.chkAjustar.Value = 1
    frmF3.Adodc1.RecordSource = "SELECT Horario FROM Horario"
    frmF3.Adodc1.Refresh
    
    frmF3.Show vbModal, Me
    
    If lOk Then
        Adodc1.Recordset.Fields("Hor Ini").Value = cRetorno1
    End If

End Sub

Private Sub Command2_Click()

    frmF3.lblTabela.Caption = "Horário"
    frmF3.chkAjustar.Value = 1
    frmF3.Adodc1.RecordSource = "SELECT Horario FROM Horario"
    frmF3.Adodc1.Refresh
    
    frmF3.Show vbModal, Me
    
    If lOk Then
        Adodc1.Recordset.Fields("Hor Ter").Value = cRetorno1
    End If

End Sub

Private Sub Command3_Click()
    frmF3.lblTabela.Caption = "Horário"
    frmF3.chkAjustar.Value = 1
    frmF3.Adodc1.RecordSource = "SELECT Horario FROM Horario"
    frmF3.Adodc1.Refresh
    
    frmF3.Show vbModal, Me
    
    If lOk Then
        Adodc1.Recordset.Fields("Hor Aut").Value = cRetorno1
    End If

End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case vbKeyEscape
            btnSair_Click
    End Select
End Sub

Private Sub Form_Load()
Dim rstCombo As ADODB.Recordset
    'Habilito ou não os cpos
    ControlaCampos Me
    
    Adodc1.ConnectionString = cStringConnect
    Adodc1.RecordSource = "Select * From LICENÇA order by LIC"
    Adodc1.Refresh
    
    Set rstCombo = New ADODB.Recordset
    With rstCombo
        .Open "select * from usina order by usina1", cnn, adOpenStatic, adLockReadOnly
        If Not .EOF Then
            .MoveFirst
            Combo1.Clear
            Do While Not .EOF
                Combo1.AddItem rstCombo!usina1
                .MoveNext
            Loop
        End If
        .Close
    End With
    Set rstCombo = Nothing
    
    
    lblOperacao.Caption = "Operação atual : " & cOperacao
    
    btnImprimir.Visible = (cOperacao = "Visualizar")
    btnImprimir.Enabled = (cOperacao = "Visualizar")
    
    If cOperacao = "Incluir" Then
        Adodc1.Recordset.AddNew
    Else
        Adodc1.Recordset.AbsolutePosition = frmLTBLista.Adodc1.Recordset.AbsolutePosition
    End If
    
    Adodc1.Enabled = (cOperacao = "Visualizar")
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If cOperacao = "Visualizar" Then
        frmLTBLista.Adodc1.Recordset.AbsolutePosition = Me.Adodc1.Recordset.AbsolutePosition
    End If
End Sub

