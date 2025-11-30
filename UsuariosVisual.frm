VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmUsuariosVisual 
   Caption         =   "Usuarios"
   ClientHeight    =   7215
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11400
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   7215
   ScaleWidth      =   11400
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox Text1 
      DataField       =   "SENHA"
      DataSource      =   "Adodc1"
      Height          =   285
      IMEMode         =   3  'DISABLE
      Left            =   2460
      PasswordChar    =   "*"
      TabIndex        =   28
      Tag             =   "1"
      Top             =   4200
      Width           =   1935
   End
   Begin VB.CommandButton btnHelp 
      Height          =   375
      Left            =   5685
      Picture         =   "UsuariosVisual.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   16
      ToolTipText     =   "Ajuda"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnSair 
      Height          =   375
      Left            =   3855
      Picture         =   "UsuariosVisual.frx":0172
      Style           =   1  'Graphical
      TabIndex        =   15
      ToolTipText     =   "Cancela"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnOk 
      Height          =   375
      Left            =   3480
      Picture         =   "UsuariosVisual.frx":0274
      Style           =   1  'Graphical
      TabIndex        =   14
      ToolTipText     =   "Sai salvando"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnPrimeiroReg 
      Height          =   375
      Left            =   4215
      Picture         =   "UsuariosVisual.frx":0376
      Style           =   1  'Graphical
      TabIndex        =   13
      ToolTipText     =   "Primeiro registro"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnVoltaReg 
      Height          =   375
      Left            =   4575
      Picture         =   "UsuariosVisual.frx":0478
      Style           =   1  'Graphical
      TabIndex        =   12
      ToolTipText     =   "Volta um registro"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnAvancaReg 
      Height          =   375
      Left            =   4935
      Picture         =   "UsuariosVisual.frx":05EA
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Avança registro"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnUltimoReg 
      Height          =   375
      Left            =   5295
      Picture         =   "UsuariosVisual.frx":075C
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Último registro"
      Top             =   6795
      Width           =   375
   End
   Begin VB.TextBox edProcura 
      Height          =   285
      Left            =   6570
      TabIndex        =   8
      Text            =   "1"
      Top             =   6795
      Width           =   735
   End
   Begin VB.CommandButton btnLocalizar 
      Height          =   375
      Left            =   7290
      Picture         =   "UsuariosVisual.frx":085E
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   6795
      Width           =   375
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   6210
      Left            =   30
      TabIndex        =   4
      Top             =   525
      Width           =   11745
      _ExtentX        =   20717
      _ExtentY        =   10954
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   6
      TabHeight       =   520
      TabCaption(0)   =   "Cadastro"
      TabPicture(0)   =   "UsuariosVisual.frx":09D0
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "FrameCadastro"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      Begin VB.Frame FrameCadastro 
         BorderStyle     =   0  'None
         Height          =   5700
         Left            =   90
         TabIndex        =   5
         Top             =   360
         Width           =   11520
         Begin VB.TextBox txtGRUPOS 
            DataField       =   "GRUPOS"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   2355
            TabIndex        =   26
            Top             =   2820
            Width           =   3930
         End
         Begin VB.CheckBox chkEXCLUIR 
            DataField       =   "EXCLUIR"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   2355
            TabIndex        =   24
            Top             =   2400
            Width           =   330
         End
         Begin VB.CheckBox chkINCLUIR 
            DataField       =   "INCLUIR"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   2355
            TabIndex        =   22
            Top             =   2025
            Width           =   330
         End
         Begin VB.CheckBox chkALTERAR 
            DataField       =   "ALTERAR"
            DataMember      =   "Pessoal"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   2355
            TabIndex        =   20
            Top             =   1635
            Width           =   330
         End
         Begin VB.TextBox txtNIVEL 
            DataField       =   "NIVEL"
            DataMember      =   "Pessoal"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   2355
            TabIndex        =   18
            Tag             =   "1"
            Top             =   1260
            Width           =   330
         End
         Begin VB.TextBox edSolicitante 
            DataField       =   "NOME"
            DataSource      =   "Adodc1"
            Enabled         =   0   'False
            Height          =   285
            Left            =   2355
            Locked          =   -1  'True
            TabIndex        =   0
            Top             =   870
            Width           =   3945
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Senha"
            Height          =   195
            Index           =   0
            Left            =   1785
            TabIndex        =   27
            Top             =   3345
            Width           =   465
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Pertencente ao(s) grupo(s)"
            Height          =   195
            Index           =   34
            Left            =   420
            TabIndex        =   25
            Top             =   2820
            Width           =   1875
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Excluir"
            Height          =   195
            Index           =   33
            Left            =   1830
            TabIndex        =   23
            Top             =   2445
            Width           =   465
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Incluir"
            Height          =   195
            Index           =   32
            Left            =   1860
            TabIndex        =   21
            Top             =   2085
            Width           =   420
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Alterar"
            Height          =   195
            Index           =   31
            Left            =   1845
            TabIndex        =   19
            Top             =   1680
            Width           =   450
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Nível"
            Height          =   195
            Index           =   30
            Left            =   1905
            TabIndex        =   17
            Top             =   1305
            Width           =   390
         End
         Begin VB.Label lblFieldLabel 
            AutoSize        =   -1  'True
            Caption         =   "Nome"
            Height          =   195
            Index           =   8
            Left            =   1755
            TabIndex        =   6
            Top             =   840
            Width           =   420
         End
      End
   End
   Begin VB.TextBox Cod 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
      DataField       =   "REGISTRO"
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
      TabIndex        =   1
      Text            =   "Reg"
      Top             =   0
      Width           =   1695
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   8190
      Top             =   6795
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
      TabIndex        =   9
      Top             =   6795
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
      TabIndex        =   3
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
      Height          =   255
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   2460
   End
End
Attribute VB_Name = "frmUsuariosVisual"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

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

Private Sub btnLocalizar_Click()
On Error GoTo Err_btnLocalizarReg_Click
    Dim cPesq As String
    
    If IsNull(edProcura) Then
        MsgBox "Desculpe-me, mas você não digitou o número do REGISTRO p/ eu procurar"
        edProcura.SetFocus
    Else
        cPesq = edProcura.Text
        Adodc1.Recordset.Find "REGISTRO ='" & cPesq & "'", , , 1
        
        If Adodc1.Recordset.EOF Then
            MsgBox "Desculpe-me, mas não pude localizar o REGISTRO " & edProcura.Text
            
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
    
    If (cOperacao = "Alterar") Then
        If Not Requerido(Me) Then
            Exit Sub
        End If
        
        Adodc1.Recordset.Update
        Unload Me
        
        nRec = frmUsuariosLista.Adodc1.Recordset.AbsolutePosition - 1
        frmUsuariosLista.Adodc1.Recordset.Requery
        frmUsuariosLista.Adodc1.Recordset.Move nRec
    Else
        Unload Me
    End If
End Sub

Private Sub btnPrimeiroReg_Click()
    Adodc1.Recordset.MoveFirst
    edProcura.Text = Adodc1.Recordset.Fields("REGISTRO").Value
    btnAvancaReg.Enabled = True
    btnVoltaReg.Enabled = False
End Sub


Private Sub btnVoltaReg_Click()
    If Adodc1.Recordset.AbsolutePosition <> 1 Then
        Adodc1.Recordset.MovePrevious
        edProcura.Text = Adodc1.Recordset.Fields("REGISTRO").Value
        btnAvancaReg.Enabled = True
    Else
        btnVoltaReg.Enabled = False
    End If
End Sub

Private Sub btnAvancaReg_Click()
    If Adodc1.Recordset.AbsolutePosition <> Adodc1.Recordset.RecordCount Then
        Adodc1.Recordset.MoveNext
        edProcura.Text = Adodc1.Recordset.Fields("REGISTRO").Value
        btnVoltaReg.Enabled = True
    Else
        btnAvancaReg.Enabled = False
    End If
End Sub

Private Sub btnUltimoReg_Click()
    Adodc1.Recordset.MoveLast
    edProcura.Text = Adodc1.Recordset.Fields("REGISTRO").Value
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

Private Sub Form_Activate()
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case vbKeyEscape
            btnSair_Click
    End Select
End Sub

Private Sub Form_Load()
    Adodc1.ConnectionString = cStringConnect
    Adodc1.RecordSource = frmUsuariosLista.Adodc1.RecordSource
    Adodc1.Refresh
    
    'Habilita os cpos apenas p/ o Admin
    txtNIVEL.Enabled = (cUsuario = "Admin")
    chkALTERAR.Enabled = (cUsuario = "Admin")
    chkINCLUIR.Enabled = (cUsuario = "Admin")
    chkEXCLUIR.Enabled = (cUsuario = "Admin")
    txtGRUPOS.Enabled = (cUsuario = "Admin")
    
    lblOperacao.Caption = "Operação atual : " & cOperacao
    
    Adodc1.Recordset.AbsolutePosition = frmUsuariosLista.Adodc1.Recordset.AbsolutePosition
    
    Adodc1.Enabled = Not (cOperacao = "Visualizar")
    edProcura.Text = Adodc1.Recordset.Fields("REGISTRO").Value
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If cOperacao = "Visualizar" Then
        frmUsuariosLista.Adodc1.Recordset.AbsolutePosition = Me.Adodc1.Recordset.AbsolutePosition
    End If
End Sub

