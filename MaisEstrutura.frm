VERSION 5.00
Begin VB.Form frmMaisEstrutura 
   Caption         =   "Filtrando Pedidos por mais de uma estrutura"
   ClientHeight    =   2400
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7485
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2400
   ScaleWidth      =   7485
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame3 
      Caption         =   "Titular"
      Height          =   615
      Left            =   6120
      TabIndex        =   15
      Top             =   120
      Width           =   1335
      Begin VB.ComboBox cboResponsavel 
         Height          =   315
         ItemData        =   "MaisEstrutura.frx":0000
         Left            =   120
         List            =   "MaisEstrutura.frx":0002
         Sorted          =   -1  'True
         TabIndex        =   16
         Text            =   "Todos"
         Top             =   240
         Width           =   1095
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Situação"
      Height          =   495
      Left            =   120
      TabIndex        =   9
      Top             =   960
      Width           =   7335
      Begin VB.OptionButton optSituacaoTodas 
         Caption         =   "Todas"
         Height          =   195
         Left            =   150
         TabIndex        =   14
         Top             =   240
         Value           =   -1  'True
         Width           =   855
      End
      Begin VB.OptionButton optConcluidas 
         Caption         =   "Concluídas"
         Height          =   195
         Left            =   2580
         TabIndex        =   13
         Top             =   240
         Width           =   1215
      End
      Begin VB.OptionButton optPendentes 
         Caption         =   "Pendentes"
         Height          =   195
         Left            =   1245
         TabIndex        =   12
         Top             =   240
         Width           =   1095
      End
      Begin VB.OptionButton optPedidosSemOds 
         Caption         =   "Pedidos sem ODS"
         Height          =   195
         Left            =   3840
         TabIndex        =   11
         Top             =   240
         Width           =   1695
      End
      Begin VB.OptionButton optRecusados 
         Caption         =   "Recusados"
         Height          =   195
         Left            =   5760
         TabIndex        =   10
         Top             =   240
         Width           =   1215
      End
   End
   Begin VB.CommandButton btnAplicarFiltro 
      Height          =   615
      Left            =   4080
      Picture         =   "MaisEstrutura.frx":0004
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Sai salvando"
      Top             =   1680
      Width           =   735
   End
   Begin VB.CommandButton btnLimpar 
      Caption         =   "Limpar filtros"
      Height          =   615
      Left            =   2280
      TabIndex        =   7
      Top             =   1680
      Width           =   1095
   End
   Begin VB.Frame Frame9 
      Caption         =   "Estrutura"
      Height          =   615
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   5895
      Begin VB.ComboBox cboEstrutura 
         Enabled         =   0   'False
         Height          =   315
         Index           =   0
         ItemData        =   "MaisEstrutura.frx":0106
         Left            =   480
         List            =   "MaisEstrutura.frx":0108
         Sorted          =   -1  'True
         TabIndex        =   6
         Top             =   240
         Width           =   975
      End
      Begin VB.ComboBox cboEstrutura 
         Enabled         =   0   'False
         Height          =   315
         Index           =   1
         ItemData        =   "MaisEstrutura.frx":010A
         Left            =   1560
         List            =   "MaisEstrutura.frx":010C
         Sorted          =   -1  'True
         TabIndex        =   5
         Top             =   240
         Width           =   975
      End
      Begin VB.ComboBox cboEstrutura 
         Enabled         =   0   'False
         Height          =   315
         Index           =   2
         ItemData        =   "MaisEstrutura.frx":010E
         Left            =   2640
         List            =   "MaisEstrutura.frx":0110
         Sorted          =   -1  'True
         TabIndex        =   4
         Top             =   240
         Width           =   975
      End
      Begin VB.ComboBox cboEstrutura 
         Enabled         =   0   'False
         Height          =   315
         Index           =   3
         ItemData        =   "MaisEstrutura.frx":0112
         Left            =   3720
         List            =   "MaisEstrutura.frx":0114
         Sorted          =   -1  'True
         TabIndex        =   3
         Top             =   240
         Width           =   975
      End
      Begin VB.ComboBox cboEstrutura 
         Enabled         =   0   'False
         Height          =   315
         Index           =   4
         ItemData        =   "MaisEstrutura.frx":0116
         Left            =   4800
         List            =   "MaisEstrutura.frx":0118
         Sorted          =   -1  'True
         TabIndex        =   2
         Top             =   240
         Width           =   975
      End
      Begin VB.CheckBox chkEstrutura 
         Height          =   255
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   255
      End
   End
End
Attribute VB_Name = "frmMaisEstrutura"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnAplicarFiltro_Click()
On Error GoTo Errado
    Dim strFiltro As String
    Dim strData As String
    Dim strDataInicio As String
    Dim strDataFim As String
    Dim strDataInicioAbertura As String
    Dim strDataFimAbertura As String
    Dim strDataInicioConclusao As String
    Dim strDataFimConclusao As String
    Dim strDatamenos30 As String
    
    strTitulo = ""
    
    If IsLoaded("frmOdsLista") Then
        strFiltro = "select * from pedidoslt where liberado <> 0"
    Else
        strFiltro = "select * from pedidoslt where deptosolicitante ='" & cDepPedido & "' and liberado <> 0"
    End If
    
    If chkEstrutura.Value Then
        If cboEstrutura(0) = "" Then
            MsgBox "A primeira estrutura não pode estar em branco."
            Exit Sub
        End If
        strFiltro = strFiltro & " and ("
        If cboEstrutura(0) <> "" Then
            strFiltro = strFiltro & " estrutura='" & cboEstrutura(0) & "'"
            strTitulo = strTitulo & "/Estrutura(s) " & cboEstrutura(0)
        End If
        If cboEstrutura(1) <> "" Then
            strFiltro = strFiltro & " or estrutura='" & cboEstrutura(1) & "'"
            strTitulo = strTitulo & ", " & cboEstrutura(1)
        End If
        If cboEstrutura(2) <> "" Then
            strFiltro = strFiltro & " or estrutura='" & cboEstrutura(2) & "'"
            strTitulo = strTitulo & ", " & cboEstrutura(2)
        End If
        If cboEstrutura(3) <> "" Then
            strFiltro = strFiltro & " or estrutura='" & cboEstrutura(3) & "'"
            strTitulo = strTitulo & ", " & cboEstrutura(3)
        End If
        If cboEstrutura(4) <> "" Then
            strFiltro = strFiltro & " or estrutura='" & cboEstrutura(4) & "'"
            strTitulo = strTitulo & ", " & cboEstrutura(4)
        End If
        strFiltro = strFiltro & ")"
    End If
    
    If cboResponsavel <> "Todos" Then
        strFiltro = strFiltro & " and areaacionada='" & cboResponsavel & "'"
        strTitulo = strTitulo & "/Responsável " & cboResponsavel
    End If
    
    If optPendentes.Value Then
        strFiltro = strFiltro & " and DATARR is null and recusado=0"
        strTitulo = strTitulo & "/Pendentes"
    End If
    
    If optConcluidas.Value Then
        strFiltro = strFiltro & " and datarr is not null and recusado=0"
        strTitulo = strTitulo & "/Concluidas"
    End If
    
    
    If optPedidosSemOds.Value Then
        strFiltro = strFiltro & " and ods_gerada is null and recusado=0"
        strTitulo = strTitulo & "/Sem ODS"
    End If
    
    If optRecusados.Value Then
        strFiltro = strFiltro & " and recusado=1"
        strTitulo = strTitulo & "/Recusados"
    End If
    
    If IsLoaded("frmOdsLista") Then
        strFiltro = strFiltro & " order by emissao"
    Else
        strFiltro = strFiltro & " order by pedido"
    End If
    
    If rstPedidos.State = adStateOpen Then rstPedidos.Close
    
    rstPedidos.Open strFiltro, cnn, adOpenKeyset, adLockOptimistic
    Set frmPedidosLista.dtgPedidos.DataSource = rstPedidos
    Set frmPedidosLista.Text1.DataSource = rstPedidos
    frmPedidosLista.Label1.Caption = "Total de " & rstPedidos.RecordCount & " pedidos"
    
    If Not rstPedidos.EOF Or Not rstPedidos.BOF Then
        rstPedidos.MoveLast
        frmPedidosLista.Caption = "Lista de Pedidos " & "/" & strTitulo
    Else
        MsgBox "Não exitem Pedidos com este filtro."
        'btnLimparFiltros_Click
    End If

    Me.Hide

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnLimpar_Click()

    chkEstrutura.Value = Unchecked
    optSituacaoTodas.Value = Checked

End Sub

Private Sub chkEstrutura_Click()
On Error GoTo Errado
Dim rstCombo As ADODB.Recordset

    If chkEstrutura.Value Then
        Set rstCombo = New ADODB.Recordset
        
        If IsLoaded("frmOdsLista") Then
            rstCombo.Open "select distinct estrutura as usina from pedidoslt where liberado <>0 order by usina", cnn, adOpenStatic, adLockReadOnly
        Else
            rstCombo.Open "select distinct estrutura as usina from pedidoslt where deptosolicitante='" & cDepPedido & "' and liberado <>0 order by usina", cnn, adOpenStatic, adLockReadOnly
        End If
        
        For i = 0 To cboEstrutura.UBound
            cboEstrutura(i).Enabled = True
            cboEstrutura(i).Clear
            rstCombo.MoveFirst
            Do While Not rstCombo.EOF
                If Not IsNull(rstCombo!usina) Then
                    cboEstrutura(i).AddItem rstCombo!usina
                End If
                rstCombo.MoveNext
            Loop
        Next
        rstCombo.Close
        Set rstCombo = Nothing
    Else
        For i = 0 To cboEstrutura.UBound
            cboEstrutura(i).Enabled = False
            cboEstrutura(i).Clear
        Next
    End If
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Form_Load()
Dim rsCombo As New ADODB.Recordset

    optPedidosSemOds = frmPedidosLista.optPedidosSemOds
With rsCombo
    If IsLoaded("frmOdsLista") Then
        .Open "select distinct areaacionada from pedidoslt where liberado <>0 order by areaacionada", cnn, adOpenStatic, adLockReadOnly
    Else
        .Open "select distinct areaacionada from pedidoslt where deptosolicitante='" & cDepPedido & "' and liberado <>0 order by areaacionada", cnn, adOpenStatic, adLockReadOnly
    End If
    
    Do While Not .EOF
        If Not IsNull(!areaacionada) Then
            cboResponsavel.AddItem !areaacionada
        End If
        .MoveNext
    Loop
    .Close
    cboResponsavel.AddItem "Todos"
End With

End Sub
