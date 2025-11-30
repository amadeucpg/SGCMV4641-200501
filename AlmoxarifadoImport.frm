VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form frmAlmoxarifadoImport 
   Caption         =   "Importação dos cód. do Almoxarifado"
   ClientHeight    =   2955
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6975
   LinkTopic       =   "Form2"
   ScaleHeight     =   2955
   ScaleWidth      =   6975
   StartUpPosition =   2  'CenterScreen
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Text;"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   405
      Left            =   195
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   2  'Snapshot
      RecordSource    =   ""
      Top             =   2445
      Visible         =   0   'False
      Width           =   2145
   End
   Begin MSComctlLib.ProgressBar ProgressBar1 
      Height          =   240
      Left            =   75
      TabIndex        =   7
      Top             =   2025
      Width           =   6690
      _ExtentX        =   11800
      _ExtentY        =   423
      _Version        =   393216
      Appearance      =   1
   End
   Begin VB.TextBox edFiltro 
      Height          =   285
      Left            =   75
      TabIndex        =   6
      Text            =   "1693068"
      Top             =   1590
      Visible         =   0   'False
      Width           =   1800
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   360
      Left            =   4530
      Top             =   2430
      Visible         =   0   'False
      Width           =   2250
      _ExtentX        =   3969
      _ExtentY        =   635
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
   Begin VB.CommandButton btnSair 
      Height          =   375
      Left            =   3540
      Picture         =   "AlmoxarifadoImport.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Cancela"
      Top             =   2460
      Width           =   375
   End
   Begin VB.CommandButton btnOk 
      Height          =   375
      Left            =   3165
      Picture         =   "AlmoxarifadoImport.frx":0102
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Sai salvando"
      Top             =   2460
      Width           =   375
   End
   Begin VB.TextBox edPath 
      Height          =   330
      Left            =   60
      TabIndex        =   2
      Top             =   750
      Width           =   6705
   End
   Begin VB.Label Label1 
      Caption         =   "Máximo ="
      Height          =   240
      Index           =   3
      Left            =   5460
      TabIndex        =   8
      Top             =   1740
      Width           =   1290
   End
   Begin VB.Label Label1 
      Caption         =   "Importar  maiores que:"
      Height          =   240
      Index           =   1
      Left            =   75
      TabIndex        =   5
      Top             =   1305
      Visible         =   0   'False
      Width           =   1770
   End
   Begin VB.Label Label1 
      Caption         =   "Local onde se encontra o arq. MATERIAIS.TXT"
      Height          =   240
      Index           =   0
      Left            =   75
      TabIndex        =   1
      Top             =   495
      Width           =   3825
   End
   Begin VB.Label Label25 
      Caption         =   "CEM - Importação de arquivo TXT"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Left            =   45
      TabIndex        =   0
      Top             =   15
      Width           =   8175
   End
End
Attribute VB_Name = "frmAlmoxarifadoImport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnOk_Click()
On Error GoTo Err_Sub
    If MsgBox("Você deseja realmente executar a importação ?", vbOKCancel, "Atenção, demorado!") = vbCancel Then
        Exit Sub
    End If

    Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
    ProgressBar1.Min = 0
    ProgressBar1.Refresh
    
    Adodc1.ConnectionString = cStringConnect
    
    Data1.Connect = "Text;"
    Data1.DatabaseName = edPath.Text
    Data1.RecordsetType = 2 'Muito importante devido ao erro 3167
    Data1.RecordSource = "MATERIAIS.TXT"
    Data1.Refresh
    
    Set rst = Data1.Database
    
    'If edFiltro.Text <> "" Then
    '    Data1.Recordset.Filter = "LOTE >= " & Val(edFiltro) & ""
    '    Set FilterField = Data1.Recordset.OpenRecordset
    'End If
    
    If Data1.Recordset.RecordCount > 0 Then
        'Estranho mas...
        Data1.Recordset.MoveLast
        Data1.Recordset.MoveFirst
        
        Label1(3).Caption = "Máximo = " & Data1.Recordset.RecordCount
        Label1(3).Refresh
        
        ProgressBar1.Max = Data1.Recordset.RecordCount

        'While Data1.Recordset.AbsolutePosition < Data1.Recordset.RecordCount
        While Not Data1.Recordset.EOF
            ProgressBar1.Value = ProgressBar1.Value + 1
            
            'Não sei pq alguns registros apresentavam o erro 3167 (Recno deleted)
            If Not IsNull(Data1.Recordset(0)) And Data1.Recordset(0) <> "" Then
                Adodc1.RecordSource = "Select * From Almoxarifado Where Lote = " & Data1.Recordset(0)
                Adodc1.Refresh
                
                If Adodc1.Recordset.RecordCount = 0 Then
                    Adodc1.Recordset.AddNew
                    Adodc1.Recordset.Fields("LOTE").Value = Data1.Recordset(0)
                End If
                
                Adodc1.Recordset.Fields("Unidade").Value = Data1.Recordset(1)
                Adodc1.Recordset.Fields("DescriAbreviada").Value = Data1.Recordset(2)
                Adodc1.Recordset.Fields("DescriDetalhada").Value = Data1.Recordset(3)
                Adodc1.Recordset.Update
            End If
            
            Data1.Recordset.MoveNext
        Wend
    End If
    
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
    
    MsgBox "Importação terminada!"
    Unload Me
    
Exit_Sub:
    Exit Sub

Err_Sub:
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
    MsgBox "Erro n. " & Err.Number & "-" & Err.Description & Chr(10) & Chr(13) & _
    "Desculpe-me, mas não encontrei erros ao importar o arquivo MATERIAIS.TXT no caminho especificado" & Chr(10) & Chr(13) & _
    "Progresso: " & ProgressBar1.Value
    Unload Me
    Resume Exit_Sub
    
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
    edPath.Text = App.Path
End Sub
