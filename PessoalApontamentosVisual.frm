VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form frmPessoalApontamentosVisual 
   Caption         =   "Apontamentos"
   ClientHeight    =   7215
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11880
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   7620
   ScaleMode       =   0  'User
   ScaleWidth      =   12000
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FrameCotacoes 
      BorderStyle     =   0  'None
      Height          =   4560
      Left            =   60
      TabIndex        =   24
      Top             =   570
      Width           =   11520
      Begin VB.ComboBox Combo2 
         DataField       =   "HORAF"
         DataSource      =   "Adodc1"
         Height          =   315
         ItemData        =   "PessoalApontamentosVisual.frx":0000
         Left            =   1860
         List            =   "PessoalApontamentosVisual.frx":01B4
         TabIndex        =   34
         Tag             =   "1"
         Text            =   "7:00"
         Top             =   2205
         Width           =   1470
      End
      Begin VB.ComboBox Combo1 
         DataField       =   "HORAI"
         DataSource      =   "Adodc1"
         Height          =   315
         ItemData        =   "PessoalApontamentosVisual.frx":0572
         Left            =   1860
         List            =   "PessoalApontamentosVisual.frx":0726
         TabIndex        =   33
         Tag             =   "1"
         Text            =   "7:00"
         Top             =   1815
         Width           =   1470
      End
      Begin VB.CommandButton btnF3Autorizado 
         BackColor       =   &H00C0FFFF&
         Caption         =   "F3"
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
         Left            =   2925
         Style           =   1  'Graphical
         TabIndex        =   9
         ToolTipText     =   "Chama tabela"
         Top             =   2595
         Width           =   375
      End
      Begin VB.CommandButton btnF3CodRH 
         BackColor       =   &H00C0FFFF&
         Caption         =   "F3"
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
         Left            =   2940
         Style           =   1  'Graphical
         TabIndex        =   7
         ToolTipText     =   "Chama tabela"
         Top             =   1440
         Width           =   375
      End
      Begin VB.CommandButton btnF3CodVerificado 
         BackColor       =   &H00C0FFFF&
         Caption         =   "F3"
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
         Left            =   2955
         Style           =   1  'Graphical
         TabIndex        =   5
         ToolTipText     =   "Chama tabela"
         Top             =   1065
         Width           =   375
      End
      Begin VB.TextBox edDataLimite 
         DataField       =   "DATA"
         DataSource      =   "Adodc1"
         Height          =   285
         Left            =   1845
         TabIndex        =   2
         Tag             =   "1"
         Top             =   660
         Width           =   1095
      End
      Begin VB.CommandButton btnF3DataLimite 
         BackColor       =   &H00C0FFFF&
         Caption         =   "F3"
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
         Left            =   2955
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Chama tabela"
         Top             =   645
         Width           =   375
      End
      Begin VB.CommandButton btnF3Registro 
         BackColor       =   &H00C0FFFF&
         Caption         =   "F3"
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
         Left            =   2955
         Style           =   1  'Graphical
         TabIndex        =   1
         ToolTipText     =   "Chama tabela"
         Top             =   210
         Width           =   375
      End
      Begin VB.TextBox edRegistro 
         DataField       =   "REGISTRO"
         DataSource      =   "Adodc1"
         Height          =   285
         Left            =   1845
         Locked          =   -1  'True
         TabIndex        =   0
         Tag             =   "1"
         Top             =   210
         Width           =   1095
      End
      Begin VB.TextBox Text5 
         DataField       =   "OBS"
         DataSource      =   "Adodc1"
         Height          =   825
         Left            =   225
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   10
         Tag             =   "1"
         Top             =   3285
         Width           =   11310
      End
      Begin VB.TextBox txtAUTORIZADO 
         DataField       =   "AUTORIZADO"
         DataSource      =   "Adodc1"
         Height          =   285
         Left            =   1845
         Locked          =   -1  'True
         TabIndex        =   8
         Top             =   2595
         Width           =   1065
      End
      Begin VB.TextBox txtCODRH 
         DataField       =   "CODRH"
         DataSource      =   "Adodc1"
         Height          =   285
         Left            =   1845
         Locked          =   -1  'True
         TabIndex        =   6
         Top             =   1425
         Width           =   1080
      End
      Begin VB.TextBox txtCODVERIF 
         DataField       =   "CODVERIF"
         DataSource      =   "Adodc1"
         Height          =   285
         Left            =   1845
         Locked          =   -1  'True
         TabIndex        =   4
         Tag             =   "1"
         Top             =   1050
         Width           =   1095
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Registro"
         Height          =   195
         Index           =   0
         Left            =   1230
         TabIndex        =   32
         Top             =   225
         Width           =   585
      End
      Begin VB.Label Label5 
         Caption         =   "Observação"
         DataSource      =   "Adodc1"
         Height          =   255
         Left            =   225
         TabIndex        =   25
         Top             =   3045
         Width           =   2775
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Autorizado por"
         Height          =   195
         Index           =   10
         Left            =   795
         TabIndex        =   26
         Top             =   2640
         Width           =   1020
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Hora Final"
         Height          =   195
         Index           =   7
         Left            =   1095
         TabIndex        =   27
         Top             =   2265
         Width           =   720
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Hora Inicial"
         Height          =   195
         Index           =   5
         Left            =   1020
         TabIndex        =   28
         Top             =   1875
         Width           =   795
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Cód. RH"
         Height          =   195
         Index           =   4
         Left            =   1200
         TabIndex        =   29
         Top             =   1485
         Width           =   615
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Cód. Verificado"
         Height          =   195
         Index           =   3
         Left            =   735
         TabIndex        =   30
         Top             =   1080
         Width           =   1080
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Data"
         Height          =   195
         Index           =   2
         Left            =   1470
         TabIndex        =   31
         Top             =   690
         Width           =   345
      End
   End
   Begin VB.CommandButton btnHelp 
      Height          =   375
      Left            =   5460
      Picture         =   "PessoalApontamentosVisual.frx":0AE4
      Style           =   1  'Graphical
      TabIndex        =   23
      ToolTipText     =   "Ajuda"
      Top             =   6765
      Width           =   375
   End
   Begin VB.CommandButton btnSair 
      Height          =   375
      Left            =   3630
      Picture         =   "PessoalApontamentosVisual.frx":0C56
      Style           =   1  'Graphical
      TabIndex        =   22
      ToolTipText     =   "Cancela"
      Top             =   6765
      Width           =   375
   End
   Begin VB.CommandButton btnOk 
      Height          =   375
      Left            =   3285
      Picture         =   "PessoalApontamentosVisual.frx":0D58
      Style           =   1  'Graphical
      TabIndex        =   21
      ToolTipText     =   "Sai salvando"
      Top             =   6765
      Width           =   375
   End
   Begin VB.CommandButton btnPrimeiroReg 
      Height          =   375
      Left            =   3990
      Picture         =   "PessoalApontamentosVisual.frx":0E5A
      Style           =   1  'Graphical
      TabIndex        =   20
      ToolTipText     =   "Primeiro registro"
      Top             =   6765
      Width           =   375
   End
   Begin VB.CommandButton btnVoltaReg 
      Height          =   375
      Left            =   4350
      Picture         =   "PessoalApontamentosVisual.frx":0F5C
      Style           =   1  'Graphical
      TabIndex        =   19
      ToolTipText     =   "Volta um registro"
      Top             =   6765
      Width           =   375
   End
   Begin VB.CommandButton btnAvancaReg 
      Height          =   375
      Left            =   4710
      Picture         =   "PessoalApontamentosVisual.frx":10CE
      Style           =   1  'Graphical
      TabIndex        =   18
      ToolTipText     =   "Avança registro"
      Top             =   6765
      Width           =   375
   End
   Begin VB.CommandButton btnUltimoReg 
      Height          =   375
      Left            =   5070
      Picture         =   "PessoalApontamentosVisual.frx":1240
      Style           =   1  'Graphical
      TabIndex        =   17
      ToolTipText     =   "Último registro"
      Top             =   6765
      Width           =   375
   End
   Begin VB.TextBox edProcura 
      Height          =   285
      Left            =   6345
      TabIndex        =   15
      Text            =   "1"
      Top             =   6765
      Width           =   735
   End
   Begin VB.CommandButton btnLocalizar 
      Height          =   375
      Left            =   7065
      Picture         =   "PessoalApontamentosVisual.frx":1342
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   6765
      Width           =   375
   End
   Begin VB.TextBox Cod 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
      DataField       =   "Registro"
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
      TabIndex        =   11
      Text            =   "Registro"
      Top             =   0
      Width           =   1695
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   7995
      Top             =   6750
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
      Caption         =   "Reg."
      Height          =   375
      Left            =   5865
      TabIndex        =   16
      Top             =   6765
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
      TabIndex        =   13
      Top             =   0
      Width           =   8415
   End
   Begin VB.Label Label25 
      Caption         =   "CEM - Registro nº: "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   0
      TabIndex        =   12
      Top             =   0
      Width           =   2460
   End
End
Attribute VB_Name = "frmPessoalApontamentosVisual"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Adodc1_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
    If cOperacao <> "Incluir" And Not Adodc1.Recordset.EOF Then
        edProcura.Text = Adodc1.Recordset.Fields("REGISTRO").Value
    End If
End Sub

Private Sub btnF3Autorizado_Click()
    frmF3.lblTabela.Caption = "CEM - Pessoal"
    frmF3.chkAjustar.Value = 1
    frmF3.Adodc1.RecordSource = "SELECT REGISTRO, NOME, CARGO FROM PESSOAL WHERE [SAÍDA] IS NULL ORDER BY NOME"
    frmF3.Adodc1.Refresh
    
    frmF3.Show vbModal, Me
    If lOk Then
        Adodc1.Recordset.Fields("AUTORIZADO").Value = cRetorno1
    End If
End Sub

Private Sub btnF3CodRH_Click()
    frmF3.lblTabela.Caption = "CEM - Ocorrências"
    frmF3.chkAjustar.Value = 1
    frmF3.Adodc1.RecordSource = "SELECT CÓDIGO, DESCRIÇÃO, DOENÇA, OBS From PESSOAL_OCORRÊNCIAS ORDER BY CÓDIGO"
    frmF3.Adodc1.Refresh
    
    frmF3.Show vbModal, Me
    If lOk Then
        Adodc1.Recordset.Fields("CODRH").Value = cRetorno1
    End If
End Sub

Private Sub btnF3CodVerificado_Click()
    frmF3.lblTabela.Caption = "CEM - Ocorrências"
    frmF3.chkAjustar.Value = 1
    frmF3.Adodc1.RecordSource = "SELECT CÓDIGO, DESCRIÇÃO, DOENÇA, OBS From PESSOAL_OCORRÊNCIAS ORDER BY CÓDIGO"
    frmF3.Adodc1.Refresh
    
    frmF3.Show vbModal, Me
    If lOk Then
        Adodc1.Recordset.Fields("CODVERIF").Value = cRetorno1
    End If
End Sub

'Private Sub btnF3DataLimite_Click()
'    If edDataLimite.Text <> "" Then
'        Calendar1.Value = edDataLimite.Text
'    Else
'        Calendar1.Value = Date
'    End If
'
'    Set oObjeto = edDataLimite
'
'    Calendar1.Visible = True
'    Calendar1.SetFocus
'End Sub

Private Sub btnF3Registro_Click()
    frmF3.lblTabela.Caption = "CEM - Pessoal"
    frmF3.chkAjustar.Value = 1
    frmF3.Adodc1.RecordSource = "SELECT REGISTRO, NOME, CARGO FROM PESSOAL WHERE [SAÍDA] IS NULL ORDER BY NOME"
    frmF3.Adodc1.Refresh
    
    frmF3.Show vbModal, Me
    If lOk Then
        Adodc1.Recordset.Fields("REGISTRO").Value = cRetorno1
    End If
End Sub

Private Sub btnLocalizar_Click()
On Error GoTo Err_btnLocalizarReg_Click
    Dim cPesq As String
    
    If IsNull(edProcura) Then
        MsgBox "Desculpe-me, mas você não digitou o número do Registro p/ eu procurar"
        edProcura.SetFocus
    Else
        cPesq = edProcura.Text
        Adodc1.Recordset.Find "Registro ='" & cPesq & "'", , , 1
        
        If Adodc1.Recordset.EOF Then
            MsgBox "Desculpe-me, mas não pude localizar o Registro " & edProcura.Text
            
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
            Unload frmPessoalApontamentosLista
            frmPessoalApontamentosLista.Show
            frmPessoalApontamentosLista.Adodc1.Recordset.MoveLast
        Else: cOperacao = "Alterar"
            nRec = frmPessoalApontamentosLista.Adodc1.Recordset.AbsolutePosition - 1
            frmPessoalApontamentosLista.Adodc1.Recordset.Requery
            frmPessoalApontamentosLista.Adodc1.Recordset.Move nRec
        End If
    Else
        Unload Me
    End If
End Sub


Private Sub btnPrimeiroReg_Click()
    Adodc1.Recordset.MoveFirst
    edProcura.Text = Adodc1.Recordset.Fields("Registro").Value
    btnAvancaReg.Enabled = True
    btnVoltaReg.Enabled = False
End Sub

Private Sub btnVoltaReg_Click()
    If Adodc1.Recordset.AbsolutePosition <> 1 Then
        Adodc1.Recordset.MovePrevious
        edProcura.Text = Adodc1.Recordset.Fields("Registro").Value
        btnAvancaReg.Enabled = True
    Else
        btnVoltaReg.Enabled = False
    End If
End Sub

Private Sub btnAvancaReg_Click()
    If Adodc1.Recordset.AbsolutePosition <> Adodc1.Recordset.RecordCount Then
        Adodc1.Recordset.MoveNext
        edProcura.Text = Adodc1.Recordset.Fields("Registro").Value
        btnVoltaReg.Enabled = True
    Else
        btnAvancaReg.Enabled = False
    End If
End Sub

Private Sub btnUltimoReg_Click()
    Adodc1.Recordset.MoveLast
    edProcura.Text = Adodc1.Recordset.Fields("Registro").Value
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

'Private Sub Calendar1_DblClick()
'    oObjeto.Text = Calendar1.Value
'    oObjeto.SetFocus
'    Calendar1_LostFocus
'End Sub

'Private Sub Calendar1_LostFocus()
'    'Tentei mudar o DataField do calendário, mas não resolveu, por isso essas linhas...
'    'Os eventos no VB são deploráveis, nem o visible = false no calendário funcionou...
'    oObjeto.Text = Calendar1.Value
'    Calendar1.Visible = False
'    oObjeto.SetFocus
'End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case vbKeyEscape
                Unload Me
    End Select
End Sub

Private Sub Form_Load()
    ControlaCampos Me
    
    Adodc1.ConnectionString = cStringConnect
    Adodc1.RecordSource = "Select * From Apontamentos order by Registro"
    Adodc1.Refresh
    
    lblOperacao.Caption = "Operação atual : " & cOperacao
       
    If cOperacao = "Incluir" Then
        Adodc1.Recordset.AddNew
    Else
        Adodc1.Recordset.AbsolutePosition = frmPessoalApontamentosLista.Adodc1.Recordset.AbsolutePosition
    End If
    
    Adodc1.Enabled = (cOperacao = "Visualizar")
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If cOperacao = "Visualizar" Then
        frmPessoalApontamentosLista.Adodc1.Recordset.AbsolutePosition = Me.Adodc1.Recordset.AbsolutePosition
    End If
End Sub
