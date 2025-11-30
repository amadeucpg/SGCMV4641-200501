VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form frmContratosSalvarDocs 
   Caption         =   "Selecionar documentos."
   ClientHeight    =   2535
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   9570
   Icon            =   "ContratosSalvarDocs.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   2535
   ScaleWidth      =   9570
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BorderStyle     =   0  'None
      Height          =   495
      Left            =   3240
      TabIndex        =   2
      Top             =   1200
      Width           =   2535
      Begin VB.CommandButton Command2 
         Caption         =   "Cancelar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   1320
         TabIndex        =   4
         Top             =   0
         Width           =   1095
      End
      Begin VB.CommandButton Command1 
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
         Height          =   495
         Left            =   120
         TabIndex        =   3
         Top             =   0
         Width           =   1095
      End
   End
   Begin VB.CheckBox chkTodos 
      Caption         =   "Selecionar todos"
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
      Left            =   200
      TabIndex        =   0
      Tag             =   "Controle"
      Top             =   1245
      Width           =   2175
   End
   Begin MSComDlg.CommonDialog dialogo 
      Left            =   6120
      Top             =   1800
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      CancelError     =   -1  'True
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   615
      Left            =   8040
      Top             =   360
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   1085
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sgcs_cem;Persist Security Info=True;User ID=cem_eng_sgcs;Initial Catalog=CEM;Data Source=sisnet"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sgcs_cem;Persist Security Info=True;User ID=cem_eng_sgcs;Initial Catalog=CEM;Data Source=sisnet"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from ContratosAnexos where processoanexo=2872"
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
      Caption         =   "Selecione os documentos que deseja salvar, clique em salvar e escolha o local onde deseja salvar."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   240
      TabIndex        =   1
      Top             =   120
      Width           =   5415
   End
End
Attribute VB_Name = "frmContratosSalvarDocs"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private allowNumericOnly As Boolean
Private frm  As Form

Private Sub chkTodos_Click()
On Error GoTo Errado

    If chkTodos = Checked Then
        For Each Control In Me.Controls
              If TypeOf Control Is CheckBox Then
                If Control.Tag <> "Controle" Then
                    Control.Value = Checked
                Else
                    Control.Caption = "Desmarcar todos"
                End If
            End If
        Next Control
    Else
        For Each Control In Me.Controls
              If TypeOf Control Is CheckBox Then
                If Control.Tag <> "Controle" Then
                    Control.Value = Unchecked
                Else
                    Control.Caption = "Selecionar todos"
                End If
            End If
        Next Control
    End If


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub Command1_Click()
On Error GoTo Errado
Dim Ext As String
Dim str As String
Dim Selecionado As Boolean

    Screen.MousePointer = vbHourglass
    
    
    Selecionado = False
    For Each Control In Me.Controls
        If TypeOf Control Is CheckBox Then
            If (Control.Value = 1) Then
                Selecionado = True
            End If
        End If
    Next Control
    
    If Not Selecionado Then
        MsgBox "Favor selecionar algum arquivo."
        Screen.MousePointer = vbDefault
        Exit Sub
    End If
    
    With dialogo
        .DialogTitle = "Salvar documento selecionado"
        .Flags = cdlOFNExplorer
        .FileName = "x.x"
        .ShowSave
        str = .FileName
    End With
    
    Ext = ParsePath(str)
    
On Error GoTo ErroCopia
    
    For Each Control In Me.Controls
          If TypeOf Control Is CheckBox Then
            If (Control.Value = 1) Then
                If Control.Tag <> "Controle" Then
                    FileCopy Control.Tag, Ext & Control.Caption
                End If
            End If
        End If
    Next Control
    
    MsgBox "Arquivo(s) salvo(s) com sucesso."
    
    Unload Me

Exit_SemErro:
    Screen.MousePointer = vbDefault
    Exit Sub
Errado:
    If Err.Number = 32755 Then
        MsgBox "Operação cancelada pelo usuário."
    Else
        MsgBox Err.Description
    End If
    
    Resume Exit_SemErro
ErroCopia:
    MsgBox "Erro ao copiar o arquivo do servidor." & vbCrLf & "Entre em contato com o administrador do sistema."
    
    Resume Exit_SemErro

End Sub

Private Sub Command2_Click()
On Error GoTo Errado

    Unload Me


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Form_Load()
On Error GoTo Errado
    Dim ctrl As Control
    Dim X
    
    Set frm = Me
    Adodc1.RecordSource = "select * from ContratosAnexos where ProcessoAnexo=" & frmContratosVisual.Adodc1.Recordset!PROCESSO
    Adodc1.Refresh
    If Adodc1.Recordset.RecordCount > 0 Then
        Me.Height = (Adodc1.Recordset.RecordCount * 700) + 2500
        Y = 1500
        Z = 0
        Adodc1.Recordset.MoveFirst
        For i = 0 To Adodc1.Recordset.RecordCount - 1 Step 1
            X = "chkTeste" & i
            l = "line" & i
            Set X = frm.Controls.Add("VB.CheckBox", X)
            Set l = frm.Controls.Add("VB.Line", l)
            X.Caption = Adodc1.Recordset!NomeArquivo
            X.FontBold = True
            X.Tag = Adodc1.Recordset!caminhonovo
            X.ToolTipText = Adodc1.Recordset!caminhonovo
            X.Top = Y
            X.Left = 200
            Y = Y + 500
            X.Width = Len(X.Caption) * 120
            If X.Width > Z Then Z = X.Width
            l.X1 = 100
            l.X2 = Me.Width
            l.Y1 = X.Top + X.Height
            l.Y2 = l.Y1
            X.Visible = True
            l.Visible = True
            Adodc1.Recordset.MoveNext
        Next
        d = i
        Me.Width = Z
        Label1.Width = Z - 700
        Frame1.Left = (Me.Width / 2) - (Frame1.Width / 2)
        Frame1.Top = l.Y2 + 100
    End If


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
End Sub
