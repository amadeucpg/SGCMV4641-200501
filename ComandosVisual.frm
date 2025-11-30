VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form frmComandosVisual 
   Caption         =   "Comandos"
   ClientHeight    =   7215
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11880
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   7215
   ScaleWidth      =   11880
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox Cod 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
      DataField       =   "NomeForm"
      DataSource      =   "Adodc1"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   2220
      TabIndex        =   22
      Text            =   "Nome"
      Top             =   135
      Width           =   4590
   End
   Begin VB.ComboBox Combo2 
      DataField       =   "Comando"
      DataSource      =   "Adodc1"
      Height          =   315
      Left            =   4245
      TabIndex        =   21
      Tag             =   "1"
      Top             =   2490
      Width           =   4725
   End
   Begin VB.ComboBox cmbNomeForm 
      DataField       =   "NomeForm"
      DataSource      =   "Adodc1"
      Height          =   315
      Left            =   4245
      TabIndex        =   20
      Tag             =   "1"
      Top             =   1920
      Width           =   4710
   End
   Begin VB.TextBox txtGruporequerido 
      DataField       =   "Gruporequerido"
      DataSource      =   "Adodc1"
      Height          =   285
      Left            =   4215
      TabIndex        =   19
      Top             =   4050
      Width           =   3300
   End
   Begin VB.TextBox txtNivelRequerido 
      DataField       =   "NivelRequerido"
      DataSource      =   "Adodc1"
      Height          =   285
      Left            =   4245
      TabIndex        =   17
      Tag             =   "1"
      Top             =   3585
      Width           =   315
   End
   Begin VB.TextBox txtDescrição 
      DataField       =   "Descrição"
      DataSource      =   "Adodc1"
      Height          =   285
      Left            =   4245
      TabIndex        =   15
      Top             =   3075
      Width           =   4695
   End
   Begin VB.CommandButton btnHelp 
      Height          =   375
      Left            =   5685
      Picture         =   "ComandosVisual.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Ajuda"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnSair 
      Height          =   375
      Left            =   3855
      Picture         =   "ComandosVisual.frx":0172
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Cancela"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnOk 
      Height          =   375
      Left            =   3480
      Picture         =   "ComandosVisual.frx":0274
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Sai salvando"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnPrimeiroReg 
      Height          =   375
      Left            =   4215
      Picture         =   "ComandosVisual.frx":0376
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Primeiro registro"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnVoltaReg 
      Height          =   375
      Left            =   4575
      Picture         =   "ComandosVisual.frx":0478
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Volta um registro"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnAvancaReg 
      Height          =   375
      Left            =   4935
      Picture         =   "ComandosVisual.frx":05EA
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Avança registro"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnUltimoReg 
      Height          =   375
      Left            =   5295
      Picture         =   "ComandosVisual.frx":075C
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Último registro"
      Top             =   6795
      Width           =   375
   End
   Begin VB.TextBox edProcura 
      Height          =   285
      Left            =   6975
      TabIndex        =   3
      Text            =   "Almoxarifado"
      Top             =   6795
      Width           =   1470
   End
   Begin VB.CommandButton btnLocalizar 
      Height          =   375
      Left            =   8460
      Picture         =   "ComandosVisual.frx":085E
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   6795
      Width           =   375
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   8850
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
   Begin VB.Label lblFieldLabel 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Grupo requerido:"
      Height          =   195
      Index           =   4
      Left            =   3060
      TabIndex        =   18
      Top             =   4125
      Width           =   1185
   End
   Begin VB.Label lblFieldLabel 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Nivel requerido:"
      Height          =   195
      Index           =   3
      Left            =   3135
      TabIndex        =   16
      Top             =   3615
      Width           =   1110
   End
   Begin VB.Label lblFieldLabel 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Descrição:"
      Height          =   255
      Index           =   2
      Left            =   2400
      TabIndex        =   14
      Top             =   3120
      Width           =   1815
   End
   Begin VB.Label lblFieldLabel 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Comando:"
      Height          =   255
      Index           =   1
      Left            =   2340
      TabIndex        =   13
      Top             =   2535
      Width           =   1815
   End
   Begin VB.Label lblFieldLabel 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Nome do Formulário"
      Height          =   195
      Index           =   0
      Left            =   2760
      TabIndex        =   12
      Top             =   1920
      Width           =   1410
   End
   Begin VB.Label Label1 
      Caption         =   "Nome Form."
      Height          =   375
      Left            =   6090
      TabIndex        =   4
      Top             =   6795
      Width           =   1335
   End
   Begin VB.Label lblOperacao 
      Caption         =   "Operação atual:"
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
      Left            =   6915
      TabIndex        =   1
      Top             =   135
      Width           =   4155
   End
   Begin VB.Label Label25 
      Caption         =   "CEM - formulário: "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   90
      TabIndex        =   0
      Top             =   135
      Width           =   2145
   End
End
Attribute VB_Name = "frmComandosVisual"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnLocalizar_Click()
On Error GoTo Err_btnLocalizarReg_Click
    Dim cPesq As String
    
    If IsNull(edProcura) Then
        MsgBox "Desculpe-me, mas você não digitou o nome do formulário p/ eu procurar"
        edProcura.SetFocus
    Else
        cPesq = edProcura.Text
        Adodc1.Recordset.Find "NomeForm ='" & cPesq & "'", , , 1
        
        If Adodc1.Recordset.EOF Then
            MsgBox "Desculpe-me, mas não pude localizar o nome do formulário " & edProcura.Text
            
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
            Unload frmComandosLista
            frmComandosLista.Show
            frmComandosLista.Adodc1.Recordset.MoveLast
        Else: cOperacao = "Alterar"
            nRec = frmComandosLista.Adodc1.Recordset.AbsolutePosition - 1
            frmComandosLista.Adodc1.Recordset.Requery
            frmComandosLista.Adodc1.Recordset.Move nRec
        End If
    Else
        Unload Me
    End If
End Sub

Private Sub btnPrimeiroReg_Click()
    Adodc1.Recordset.MoveFirst
    edProcura.Text = Adodc1.Recordset.Fields("NomeForm").Value
    btnAvancaReg.Enabled = True
    btnVoltaReg.Enabled = False
End Sub


Private Sub btnVoltaReg_Click()
    If Adodc1.Recordset.AbsolutePosition <> 1 Then
        Adodc1.Recordset.MovePrevious
        edProcura.Text = Adodc1.Recordset.Fields("NomeForm").Value
        btnAvancaReg.Enabled = True
    Else
        btnVoltaReg.Enabled = False
    End If
End Sub

Private Sub btnAvancaReg_Click()
    If Adodc1.Recordset.AbsolutePosition <> Adodc1.Recordset.RecordCount Then
        Adodc1.Recordset.MoveNext
        edProcura.Text = Adodc1.Recordset.Fields("NomeForm").Value
        btnVoltaReg.Enabled = True
    Else
        btnAvancaReg.Enabled = False
    End If
End Sub

Private Sub btnUltimoReg_Click()
    Adodc1.Recordset.MoveLast
    edProcura.Text = Adodc1.Recordset.Fields("NomeForm").Value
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
    Dim frm As Form
    Dim oObject As Object
    'Dim forms As Collection
    Dim i As Integer
    Dim obj As TreeView
    
    Adodc1.ConnectionString = cStringConnect
    Adodc1.RecordSource = "Select * From Comandos order by NomeForm"
    Adodc1.Refresh
    
    lblOperacao.Caption = "Operação atual : " & cOperacao
    
    If cOperacao <> "Incluir" Then
        Adodc1.Recordset.AbsolutePosition = frmComandosLista.Adodc1.Recordset.AbsolutePosition
    Else
        Adodc1.Recordset.AddNew
        Adodc1.Recordset.Fields("NomeForm") = ""
    End If
    
    'Como só lista os forms abertos...
    'Enumera a coleção Forms.
    'cmbNomeForm.Clear
    
    'Set oObject = Forms
    
    'For Each frm In oObject
    '    cmbNomeForm.AddItem (frm.Name)
    'Next frm
    
    'Na verdade isso já está obsoleto devido a criação automática
    cmbNomeForm.AddItem ("frmAH")
    cmbNomeForm.AddItem ("frmAlmoxarifadoImport")
    cmbNomeForm.AddItem ("frmAAlmoxarifadoLista")
    cmbNomeForm.AddItem ("frmCategorias")
    cmbNomeForm.AddItem ("frmClientesLista")
    cmbNomeForm.AddItem ("frmClientesVisual")
    cmbNomeForm.AddItem ("frmComandosLista")
    cmbNomeForm.AddItem ("frmComandosVisual")
    cmbNomeForm.AddItem ("frmComprasLista")
    cmbNomeForm.AddItem ("frmComprasVisual")
    cmbNomeForm.AddItem ("frmContratosLista")
    cmbNomeForm.AddItem ("frmContratosVisual")
    cmbNomeForm.AddItem ("frmDáriasLista")
    cmbNomeForm.AddItem ("frmDáriasVisual")
    cmbNomeForm.AddItem ("frmDNTLista")
    cmbNomeForm.AddItem ("frmDNTVisual")
    cmbNomeForm.AddItem ("frmEquipamentosLista")
    cmbNomeForm.AddItem ("frmEquipamentosVisual")
    cmbNomeForm.AddItem ("frmF3")
    cmbNomeForm.AddItem ("frmFNCLista")
    cmbNomeForm.AddItem ("frmFNCVisual")
    cmbNomeForm.AddItem ("frmInstrumentosLista")
    cmbNomeForm.AddItem ("frmInstrumentosVisual")
    cmbNomeForm.AddItem ("frmLTBLista")
    cmbNomeForm.AddItem ("frmLTBVisual")
    cmbNomeForm.AddItem ("frmMensagens")
    cmbNomeForm.AddItem ("frmOcorrênciasLista")
    cmbNomeForm.AddItem ("frmOcorrênciasVisual")
    cmbNomeForm.AddItem ("frmODSAlt")
    cmbNomeForm.AddItem ("frmODSLista")
    cmbNomeForm.AddItem ("frmODSVisual")
    cmbNomeForm.AddItem ("frmODSPedidoLiberado")
    cmbNomeForm.AddItem ("frmOrçamentosVisual")
    cmbNomeForm.AddItem ("frmOrçamentosLista")
    cmbNomeForm.AddItem ("frmPedidosVisual")
    cmbNomeForm.AddItem ("frmPedidosLista")
    cmbNomeForm.AddItem ("frmPessoalApontamentosVisual")
    cmbNomeForm.AddItem ("frmPessoalLista")
    cmbNomeForm.AddItem ("frmPessoalVisual")
    cmbNomeForm.AddItem ("frmRAILista")
    cmbNomeForm.AddItem ("frmRAIVisual")
    cmbNomeForm.AddItem ("frmUsuariosLista")
    cmbNomeForm.AddItem ("frmUsuariosVisual")
    
    Adodc1.Enabled = (cOperacao = "Visualizar")
    cmbNomeForm.Text = Adodc1.Recordset.Fields("NomeForm").Value
    
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If cOperacao = "Visualizar" Then
        frmComandosLista.Adodc1.Recordset.AbsolutePosition = Me.Adodc1.Recordset.AbsolutePosition
    End If
End Sub
