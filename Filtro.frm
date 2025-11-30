VERSION 5.00
Begin VB.Form frmFiltro 
   Caption         =   "Form1"
   ClientHeight    =   3915
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9420
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   3915
   ScaleWidth      =   9420
   StartUpPosition =   2  'CenterScreen
   Visible         =   0   'False
   Begin VB.TextBox edOrdem 
      Height          =   300
      Left            =   2805
      TabIndex        =   20
      Top             =   3060
      Width           =   5865
   End
   Begin VB.CommandButton btnLimpaOrdem 
      Height          =   375
      Left            =   8730
      Picture         =   "Filtro.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   19
      ToolTipText     =   "Limpa filtro"
      Top             =   3045
      Width           =   375
   End
   Begin VB.ComboBox Combo4 
      Height          =   315
      Left            =   135
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   17
      Top             =   3060
      Width           =   2340
   End
   Begin VB.ComboBox Combo3 
      Enabled         =   0   'False
      Height          =   315
      ItemData        =   "Filtro.frx":0102
      Left            =   4485
      List            =   "Filtro.frx":010C
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   1515
      Width           =   1365
   End
   Begin VB.ComboBox Combo1 
      Height          =   315
      Left            =   150
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   840
      Width           =   2340
   End
   Begin VB.TextBox edConteudo 
      Height          =   285
      Left            =   4500
      TabIndex        =   2
      Top             =   870
      Width           =   4215
   End
   Begin VB.CommandButton btnLimpaFiltro 
      Height          =   375
      Left            =   8760
      Picture         =   "Filtro.frx":011D
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Limpa filtro"
      Top             =   2145
      Width           =   375
   End
   Begin VB.CommandButton btnAdicionaFiltro 
      Height          =   375
      Left            =   8745
      Picture         =   "Filtro.frx":021F
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Adiciona ao filtro"
      Top             =   825
      Width           =   375
   End
   Begin VB.CommandButton btnOk 
      Height          =   375
      Left            =   3960
      Picture         =   "Filtro.frx":0AE9
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Sai salvando"
      Top             =   3495
      Width           =   375
   End
   Begin VB.CommandButton btnSair 
      Height          =   375
      Left            =   4350
      Picture         =   "Filtro.frx":0BEB
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Cancela"
      Top             =   3495
      Width           =   375
   End
   Begin VB.CommandButton btnHelp 
      Height          =   375
      Left            =   4725
      Picture         =   "Filtro.frx":0CED
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Ajuda"
      Top             =   3495
      Width           =   375
   End
   Begin VB.ComboBox Combo2 
      Height          =   315
      ItemData        =   "Filtro.frx":0E5F
      Left            =   2565
      List            =   "Filtro.frx":0E78
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   855
      Width           =   1875
   End
   Begin VB.TextBox edFiltro 
      Height          =   300
      Left            =   150
      TabIndex        =   4
      Top             =   2190
      Width           =   8565
   End
   Begin VB.Label Label7 
      Caption         =   "Será ordenado por"
      Height          =   225
      Left            =   2790
      TabIndex        =   21
      Top             =   2835
      Width           =   1695
   End
   Begin VB.Label Label6 
      Caption         =   "Ordem"
      Height          =   270
      Left            =   135
      TabIndex        =   18
      Top             =   2805
      Width           =   1890
   End
   Begin VB.Label Label5 
      Caption         =   "Operador"
      Height          =   270
      Left            =   4500
      TabIndex        =   16
      Top             =   1260
      Width           =   1185
   End
   Begin VB.Label Label4 
      Caption         =   "Conteúdo"
      Height          =   195
      Left            =   4515
      TabIndex        =   15
      Top             =   585
      Width           =   870
   End
   Begin VB.Label Label3 
      Caption         =   "Filtro"
      Height          =   225
      Left            =   150
      TabIndex        =   14
      Top             =   1965
      Width           =   1695
   End
   Begin VB.Label Label2 
      Caption         =   "Regra"
      Height          =   270
      Left            =   2580
      TabIndex        =   13
      Top             =   585
      Width           =   1695
   End
   Begin VB.Label Label1 
      Caption         =   "Campos"
      Height          =   270
      Left            =   150
      TabIndex        =   12
      Top             =   600
      Width           =   1890
   End
   Begin VB.Label lblCEM 
      Caption         =   "CEM -"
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
      TabIndex        =   6
      Top             =   0
      Width           =   2460
   End
   Begin VB.Label lblOperacao 
      Caption         =   "Operação atual: Filtrar"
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
      Left            =   3240
      TabIndex        =   5
      Top             =   0
      Width           =   4200
   End
End
Attribute VB_Name = "frmFiltro"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnAdicionaFiltro_Click()
    Dim cCampo As String
    Dim cCaracter As String
    Dim cCaracter2 As String
    Dim cOperador As String
    
    'Tento pegar alguns erros de digitação
    If (edConteudo.Text = "") Or (InStr(edConteudo.Text, "'") > 0) Or (InStr(edConteudo.Text, ",") > 0) Then
        MsgBox "Por favor, digite um conteúdo válido"
        Exit Sub
    End If
    
    cCampo = "[" & Combo1.Text & "]"
    Combo3.Enabled = True
    
    If Combo3.Text = "" Then
        edFiltro.Text = ""
    End If
    
    'Tento retirar um erro de digitação (2 espaços)
    edConteudo.Text = Replace(edConteudo.Text, "  ", " ")
    
    If InStr(edConteudo.Text, " ") > 0 Then
        edConteudo.Text = Replace(edConteudo.Text, " ", "%' and " & cCampo & " Like '%")
    End If
    
    cCaracter2 = ""
    Select Case Combo2.Text
        Case "Igual a"
            cCaracter = "='"
        Case "Diferente de"
            cCaracter = "<>'"
        Case "Contenha o texto"
            cCaracter = " Like '%"
            cCaracter2 = "%"
        Case "Maior que"
            cCaracter = ">'"
        Case "Menor que"
            cCaracter = "<'"
        Case "Maior ou igual a"
            cCaracter = ">='"
        Case "Menor ou igual a"
            cCaracter = "<='"
    End Select
 
    If Combo3.Text <> "" Then
        cOperador = Combo3.Text
    End If
    
    If edFiltro.Text = "" Then
        edFiltro.Text = cCampo & cCaracter & edConteudo.Text & cCaracter2 & "'"
    Else
        edFiltro.Text = edFiltro.Text & cOperador & cCampo & cCaracter & edConteudo.Text & cCaracter2 & "'"
    End If
    
    edConteudo.Text = ""
End Sub

Private Sub btnLimpaFiltro_Click()
    edFiltro.Text = ""
    Combo3.Enabled = False
End Sub

Private Sub btnLimpaOrdem_Click()
    edOrdem.Text = ""
End Sub

Private Sub btnOk_Click()
On Error GoTo Err_Proc
    Dim cSQL As String
    Dim oObjetoOri As Object
    Set oObjetoOri = oObjeto
    
    Screen.MousePointer = vbHourglass 'vbDefault vbHourglass

    If edConteudo.Text <> "" Then
        btnAdicionaFiltro_Click
    End If
    If IsLoaded("frmOdsLista") Then
        If edFiltro.Text <> "" Then
            If edOrdem.Text <> "" Then
                cSQL = "SELECT * FROM " & cTabela & " WHERE " & edFiltro.Text & " ORDER BY " & edOrdem.Text
            Else
                cSQL = "SELECT * FROM " & cTabela & " WHERE " & edFiltro.Text & " order by 1"
            End If
            If oObjeto.State = adStateOpen Then oObjeto.Close
            oObjeto.Open cSQL, cnn
        Else
            'oObjeto.Source = cFiltroOriginal
        End If
        
        cFiltro = edFiltro.Text
        cOrdem = edOrdem.Text
        Set frmOdsLista.DataGrid1.DataSource = oObjeto
        Set frmOdsLista.Desc_Servico.DataSource = oObjeto
        frmOdsLista.Text1.Text = oObjeto.RecordCount
    ElseIf IsLoaded("frmContratosListaGerencia") Then
        If edFiltro.Text <> "" Then
            cSQL = contratosCampos & contratosTabela & contratosFiltro & " and " & edFiltro.Text & contratosOrdem
            oObjeto.RecordSource = cSQL
        Else
            oObjeto.RecordSource = cFiltroOriginal
        End If
        
        cFiltro = edFiltro.Text
        cOrdem = edOrdem.Text
        
        oObjeto.Refresh
    
    Else
        If edFiltro.Text <> "" Then
            If edOrdem.Text <> "" Then
                cSQL = "SELECT * FROM " & cTabela & " WHERE " & edFiltro.Text & " ORDER BY " & edOrdem.Text
            Else
                cSQL = "SELECT * FROM " & cTabela & " WHERE " & edFiltro.Text
            End If
            
            oObjeto.RecordSource = cSQL
        Else
            oObjeto.RecordSource = cFiltroOriginal
        End If
        
        cFiltro = edFiltro.Text
        cOrdem = edOrdem.Text
        
        oObjeto.Refresh
    End If
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
    Unload Me
    
Exit_Proc:
    Exit Sub

Err_Proc:
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
    MsgBox "Desculpe-me, mas não consegui filtrar os dados com essas regras"
    'Restauro o objeto original evitando erro no onOpen
    Set oObjeto = oObjetoOri
    Resume Exit_Proc

End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub

Private Sub Combo4_Click()
    If edOrdem.Text = "" Then
        edOrdem.Text = Combo4.Text
    Else
        edOrdem.Text = edOrdem.Text + "," + Combo4.Text
    End If
End Sub

Private Sub edFiltro_LostFocus()
    Combo3.Enabled = (edFiltro.Text <> "")
End Sub

Private Sub Form_Activate()
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case vbKeyEscape
                Unload Me
    End Select
End Sub

Private Sub Form_Load()
    Dim cField As Field
    
    lblCEM.Caption = "CEM - " & cTabela
    edFiltro.Text = cFiltro
    edOrdem.Text = cOrdem
    
    If IsLoaded("frmOdsLista") Then
        For Each cField In oObjeto.Fields
            If cField.Name <> "ID" Then
                Me.Combo1.AddItem (cField.Name)
                Me.Combo4.AddItem (cField.Name)
            End If
        Next cField
    Else
        For Each cField In oObjeto.Recordset.Fields
            If cField.Name <> "ID" Then
                Me.Combo1.AddItem (cField.Name)
                Me.Combo4.AddItem (cField.Name)
            End If
        Next cField
    End If
    
    Me.Combo1.ListIndex = 0
    Me.Combo2.ListIndex = 0
    'Me.Combo4.ListIndex = 0
    Combo3.Enabled = (cFiltro <> "")
End Sub
