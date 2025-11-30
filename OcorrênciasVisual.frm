VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form frmOcorrênciasVisual 
   Caption         =   "Ocorrências"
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
   Begin VB.Frame FrameCotacoes 
      BorderStyle     =   0  'None
      Height          =   4560
      Left            =   75
      TabIndex        =   19
      Top             =   600
      Width           =   11520
      Begin VB.TextBox Text1 
         DataField       =   "OBS"
         Height          =   285
         Left            =   300
         TabIndex        =   5
         Top             =   3330
         Width           =   10665
      End
      Begin VB.CheckBox chkRH 
         DataField       =   "RH"
         DataSource      =   "Adodc1"
         Height          =   285
         Left            =   1845
         TabIndex        =   4
         Top             =   2310
         Width           =   330
      End
      Begin VB.CheckBox chkABONAR 
         DataField       =   "ABONAR"
         DataSource      =   "Adodc1"
         Height          =   285
         Left            =   1845
         TabIndex        =   3
         Top             =   1980
         Width           =   330
      End
      Begin VB.CheckBox chkDOENÇA 
         DataField       =   "DOENÇA"
         DataSource      =   "Adodc1"
         Height          =   285
         Left            =   1845
         TabIndex        =   2
         Top             =   1605
         Width           =   330
      End
      Begin VB.TextBox txtDESCRIÇÃO 
         DataField       =   "DESCRIÇÃO"
         DataSource      =   "Adodc1"
         Height          =   285
         Left            =   1845
         TabIndex        =   1
         Top             =   1215
         Width           =   3375
      End
      Begin VB.TextBox txtCÓDIGO 
         DataField       =   "CÓDIGO"
         DataSource      =   "Adodc1"
         Height          =   285
         Left            =   1815
         TabIndex        =   0
         Top             =   825
         Width           =   825
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "RH:"
         Height          =   255
         Index           =   5
         Left            =   0
         TabIndex        =   25
         Top             =   2340
         Width           =   1815
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "ABONAR:"
         Height          =   255
         Index           =   3
         Left            =   0
         TabIndex        =   24
         Top             =   2025
         Width           =   1815
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "DOENÇA:"
         Height          =   255
         Index           =   2
         Left            =   0
         TabIndex        =   23
         Top             =   1650
         Width           =   1815
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "DESCRIÇÃO"
         Height          =   195
         Index           =   1
         Left            =   885
         TabIndex        =   22
         Top             =   1260
         Width           =   930
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "CÓDIGO"
         DataSource      =   "Adodc1"
         Height          =   195
         Index           =   0
         Left            =   1185
         TabIndex        =   21
         Top             =   885
         Width           =   630
      End
      Begin VB.Label Label5 
         Caption         =   "Observação"
         DataSource      =   "Adodc1"
         Height          =   255
         Left            =   300
         TabIndex        =   20
         Top             =   3045
         Width           =   2775
      End
   End
   Begin VB.CommandButton btnHelp 
      Height          =   375
      Left            =   5460
      Picture         =   "OcorrênciasVisual.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   18
      ToolTipText     =   "Ajuda"
      Top             =   6765
      Width           =   375
   End
   Begin VB.CommandButton btnSair 
      Height          =   375
      Left            =   3630
      Picture         =   "OcorrênciasVisual.frx":0172
      Style           =   1  'Graphical
      TabIndex        =   17
      ToolTipText     =   "Cancela"
      Top             =   6765
      Width           =   375
   End
   Begin VB.CommandButton btnOk 
      Height          =   375
      Left            =   3270
      Picture         =   "OcorrênciasVisual.frx":0274
      Style           =   1  'Graphical
      TabIndex        =   16
      ToolTipText     =   "Sai salvando"
      Top             =   6765
      Width           =   375
   End
   Begin VB.CommandButton btnPrimeiroReg 
      Height          =   375
      Left            =   3990
      Picture         =   "OcorrênciasVisual.frx":0376
      Style           =   1  'Graphical
      TabIndex        =   15
      ToolTipText     =   "Primeiro registro"
      Top             =   6765
      Width           =   375
   End
   Begin VB.CommandButton btnVoltaReg 
      Height          =   375
      Left            =   4350
      Picture         =   "OcorrênciasVisual.frx":0478
      Style           =   1  'Graphical
      TabIndex        =   14
      ToolTipText     =   "Volta um registro"
      Top             =   6765
      Width           =   375
   End
   Begin VB.CommandButton btnAvancaReg 
      Height          =   375
      Left            =   4710
      Picture         =   "OcorrênciasVisual.frx":05EA
      Style           =   1  'Graphical
      TabIndex        =   13
      ToolTipText     =   "Avança registro"
      Top             =   6765
      Width           =   375
   End
   Begin VB.CommandButton btnUltimoReg 
      Height          =   375
      Left            =   5070
      Picture         =   "OcorrênciasVisual.frx":075C
      Style           =   1  'Graphical
      TabIndex        =   12
      ToolTipText     =   "Último registro"
      Top             =   6765
      Width           =   375
   End
   Begin VB.TextBox edProcura 
      Height          =   285
      Left            =   6345
      TabIndex        =   10
      Text            =   "1"
      Top             =   6765
      Width           =   735
   End
   Begin VB.CommandButton btnLocalizar 
      Height          =   375
      Left            =   7065
      Picture         =   "OcorrênciasVisual.frx":085E
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   6765
      Width           =   375
   End
   Begin VB.TextBox Cod 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
      DataField       =   "Código"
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
      TabIndex        =   6
      Text            =   "Código"
      Top             =   0
      Width           =   1695
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   7995
      Top             =   6765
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
      Left            =   5865
      TabIndex        =   11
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
      TabIndex        =   8
      Top             =   0
      Width           =   8415
   End
   Begin VB.Label Label25 
      Caption         =   "CEM - Código nº: "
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
      TabIndex        =   7
      Top             =   0
      Width           =   2460
   End
End
Attribute VB_Name = "frmOcorrênciasVisual"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Adodc1_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
    If cOperacao <> "Incluir" And Not Adodc1.Recordset.EOF Then
        edProcura.Text = Adodc1.Recordset.Fields("Código").Value
    End If
End Sub

Private Sub btnLocalizar_Click()
On Error GoTo Err_btnLocalizarReg_Click
    Dim cPesq As String
    
    If IsNull(edProcura) Then
        MsgBox "Desculpe-me, mas você não digitou o número do Código p/ eu procurar"
        edProcura.SetFocus
    Else
        cPesq = edProcura.Text
        Adodc1.Recordset.Find "Código ='" & cPesq & "'", , , 1
        
        If Adodc1.Recordset.EOF Then
            MsgBox "Desculpe-me, mas não pude localizar o Código " & edProcura.Text
            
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
    If (cOperacao = "Incluir") Or (cOperacao = "Alterar") Then
        If Not Requerido(Me) Then
            Exit Sub
        End If
        
        Adodc1.Recordset.Update
        Unload Me
            
        If cOperacao = "Incluir" Then
            Unload frmOcorrênciasLista
            frmOcorrênciasLista.Show
            frmOcorrênciasLista.Adodc1.Recordset.MoveLast
        End If
    Else
        Unload Me
    End If
End Sub

Private Sub btnPrimeiroReg_Click()
    Adodc1.Recordset.MoveFirst
    edProcura.Text = Adodc1.Recordset.Fields("Código").Value
    btnAvancaReg.Enabled = True
    btnVoltaReg.Enabled = False
End Sub

Private Sub btnVoltaReg_Click()
    If Adodc1.Recordset.AbsolutePosition <> 1 Then
        Adodc1.Recordset.MovePrevious
        edProcura.Text = Adodc1.Recordset.Fields("Código").Value
        btnAvancaReg.Enabled = True
    Else
        btnVoltaReg.Enabled = False
    End If
End Sub

Private Sub btnAvancaReg_Click()
    If Adodc1.Recordset.AbsolutePosition <> Adodc1.Recordset.RecordCount Then
        Adodc1.Recordset.MoveNext
        edProcura.Text = Adodc1.Recordset.Fields("Código").Value
        btnVoltaReg.Enabled = True
    Else
        btnAvancaReg.Enabled = False
    End If
End Sub

Private Sub btnUltimoReg_Click()
    Adodc1.Recordset.MoveLast
    edProcura.Text = Adodc1.Recordset.Fields("Código").Value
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

Private Sub Form_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case vbKeyEscape
                Unload Me
    End Select
End Sub

Private Sub Form_Load()
    'Habilito ou não os cpos
    ControlaCampos Me
    
    Adodc1.ConnectionString = cStringConnect
    
    If IsLoaded("frmOcorrênciasLista") Then
        Adodc1.RecordSource = frmOcorrênciasLista.Adodc1.RecordSource
    Else
        Adodc1.RecordSource = "Select * From Pessoal_Ocorrências order by Código"
    End If
    
    Adodc1.Refresh
    
    lblOperacao.Caption = "Operação atual : " & cOperacao
    
    If cOperacao = "Incluir" Then
        Adodc1.Recordset.AddNew
    Else
        Adodc1.Recordset.AbsolutePosition = frmOcorrênciasLista.Adodc1.Recordset.AbsolutePosition
    End If
    
    Adodc1.Enabled = (cOperacao = "Visualizar")
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If cOperacao = "Visualizar" Then
        frmOcorrênciasLista.Adodc1.Recordset.AbsolutePosition = Me.Adodc1.Recordset.AbsolutePosition
    End If
End Sub
