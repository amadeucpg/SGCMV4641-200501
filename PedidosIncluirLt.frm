VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmPedidosIncluirLt 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Inclusão de pedido"
   ClientHeight    =   6495
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11910
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6495
   ScaleWidth      =   11910
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox cmbOrigemServico 
      DataField       =   "ORIGEM"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      ItemData        =   "PedidosIncluirLt.frx":0000
      Left            =   7560
      List            =   "PedidosIncluirLt.frx":0010
      Sorted          =   -1  'True
      TabIndex        =   42
      ToolTipText     =   "Origem"
      Top             =   3600
      Width           =   2145
   End
   Begin VB.TextBox cmbEstrutura 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   10080
      Locked          =   -1  'True
      TabIndex        =   41
      TabStop         =   0   'False
      Tag             =   "1"
      Top             =   4440
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.CommandButton btnEstrutura 
      Caption         =   "..."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   11175
      TabIndex        =   40
      Top             =   4440
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.TextBox cmbUnidade 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   480
      Locked          =   -1  'True
      TabIndex        =   39
      TabStop         =   0   'False
      Top             =   1560
      Width           =   2295
   End
   Begin MSComCtl2.MonthView MonthView1 
      Height          =   2370
      Left            =   2880
      TabIndex        =   14
      Top             =   1920
      Visible         =   0   'False
      Width           =   2490
      _ExtentX        =   4392
      _ExtentY        =   4180
      _Version        =   393216
      ForeColor       =   -2147483630
      BackColor       =   -2147483633
      Appearance      =   1
      StartOfWeek     =   146276353
      CurrentDate     =   39079
   End
   Begin VB.ComboBox cmbClassificacao 
      Height          =   315
      ItemData        =   "PedidosIncluirLt.frx":0036
      Left            =   4200
      List            =   "PedidosIncluirLt.frx":0043
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Tag             =   "1"
      ToolTipText     =   "Classificação"
      Top             =   3600
      Width           =   2505
   End
   Begin VB.ComboBox cmbPrioridade 
      Height          =   315
      ItemData        =   "PedidosIncluirLt.frx":0071
      Left            =   480
      List            =   "PedidosIncluirLt.frx":007B
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   6
      Tag             =   "1"
      ToolTipText     =   "Prioridade"
      Top             =   3600
      Width           =   2550
   End
   Begin VB.CommandButton btnPesqEquip 
      Caption         =   "..."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   4800
      TabIndex        =   3
      Top             =   1560
      Width           =   495
   End
   Begin VB.CommandButton btnOk 
      Height          =   600
      Left            =   5355
      Picture         =   "PedidosIncluirLt.frx":0098
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Salvar e sair"
      Top             =   5520
      Width           =   600
   End
   Begin VB.CommandButton btnSair 
      Height          =   600
      Left            =   5955
      Picture         =   "PedidosIncluirLt.frx":019A
      Style           =   1  'Graphical
      TabIndex        =   12
      ToolTipText     =   "Sair"
      Top             =   5520
      Width           =   600
   End
   Begin VB.ComboBox cmbInformacao 
      DataField       =   "INFORMACAO"
      Height          =   315
      ItemData        =   "PedidosIncluirLt.frx":029C
      Left            =   3840
      List            =   "PedidosIncluirLt.frx":029E
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Tag             =   "1"
      Top             =   840
      Width           =   4815
   End
   Begin VB.ComboBox cmbAreaAcionada 
      DataField       =   "AREAACIONADA"
      Height          =   315
      ItemData        =   "PedidosIncluirLt.frx":02A0
      Left            =   2040
      List            =   "PedidosIncluirLt.frx":02B0
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Tag             =   "1"
      Top             =   840
      Width           =   1575
   End
   Begin VB.TextBox txtPedido 
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
      DataField       =   "pedido"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   1793
      Locked          =   -1  'True
      TabIndex        =   22
      TabStop         =   0   'False
      Top             =   225
      Width           =   975
   End
   Begin VB.TextBox txtEmissao 
      Alignment       =   2  'Center
      DataField       =   "emissao"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   473
      Locked          =   -1  'True
      TabIndex        =   21
      TabStop         =   0   'False
      Tag             =   "1"
      Top             =   840
      Width           =   1455
   End
   Begin VB.TextBox txtTelefone 
      Alignment       =   2  'Center
      DataField       =   "telefone"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   8670
      Locked          =   -1  'True
      TabIndex        =   20
      TabStop         =   0   'False
      Top             =   840
      Width           =   1455
   End
   Begin VB.TextBox txtRamal 
      Alignment       =   2  'Center
      DataField       =   "ramal"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   10200
      Locked          =   -1  'True
      TabIndex        =   19
      TabStop         =   0   'False
      Top             =   840
      Width           =   1455
   End
   Begin VB.TextBox txtCodEquip 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      DataField       =   "cod_equipa"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   2790
      Locked          =   -1  'True
      TabIndex        =   18
      TabStop         =   0   'False
      Tag             =   "1"
      Top             =   1560
      Width           =   1935
   End
   Begin VB.TextBox txtEquipamento 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      DataField       =   "equipamento"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   5400
      Locked          =   -1  'True
      TabIndex        =   17
      TabStop         =   0   'False
      Tag             =   "1"
      Top             =   1560
      Width           =   6255
   End
   Begin VB.TextBox txtDescricao 
      DataField       =   "descricao"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1035
      Left            =   465
      MultiLine       =   -1  'True
      TabIndex        =   4
      Tag             =   "1"
      Top             =   2280
      Width           =   6255
   End
   Begin VB.TextBox txtSituacao 
      DataField       =   "situacao"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1035
      Left            =   7073
      MultiLine       =   -1  'True
      TabIndex        =   5
      Top             =   2280
      Width           =   4575
   End
   Begin VB.CheckBox chkLiberado 
      Caption         =   "Necessita aquisição de material"
      DataField       =   "liberado"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   600
      Left            =   9960
      TabIndex        =   8
      Top             =   3480
      Width           =   1695
   End
   Begin VB.Frame Frame1 
      Caption         =   "Datas desejadas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   465
      TabIndex        =   0
      Top             =   4080
      Width           =   9375
      Begin VB.CommandButton btnDatapt 
         Caption         =   "..."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   8655
         TabIndex        =   10
         Top             =   240
         Width           =   495
      End
      Begin VB.CommandButton btnDatapi 
         Caption         =   "..."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   3855
         TabIndex        =   9
         Top             =   240
         Width           =   495
      End
      Begin VB.TextBox txtDatapi 
         Alignment       =   2  'Center
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "dd/MM/yyyy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   3
         EndProperty
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   2400
         Locked          =   -1  'True
         TabIndex        =   38
         TabStop         =   0   'False
         Top             =   240
         Width           =   1455
      End
      Begin VB.TextBox txtDatapt 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   7200
         Locked          =   -1  'True
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   240
         Width           =   1455
      End
      Begin VB.Label Label16 
         Caption         =   "Data prevista para inicio"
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
         Left            =   120
         TabIndex        =   16
         Top             =   270
         Width           =   2175
      End
      Begin VB.Label Label17 
         Caption         =   "Data prevista para termino"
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
         Left            =   4800
         TabIndex        =   15
         Top             =   270
         Width           =   2295
      End
   End
   Begin VB.Label Label19 
      Caption         =   "Natureza do serviço"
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
      Left            =   7560
      TabIndex        =   43
      Top             =   3360
      Width           =   1815
   End
   Begin VB.Label Label1 
      Caption         =   "Pedido nº"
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
      Left            =   473
      TabIndex        =   37
      Top             =   240
      Width           =   1215
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Inclusão de novo pedido"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   4500
      TabIndex        =   36
      Top             =   0
      Width           =   3480
   End
   Begin VB.Label Label3 
      Caption         =   "Data de emissão"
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
      Left            =   480
      TabIndex        =   35
      Top             =   600
      Width           =   1455
   End
   Begin VB.Label Label4 
      Caption         =   "Area acionada"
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
      Left            =   2160
      TabIndex        =   34
      Top             =   600
      Width           =   1335
   End
   Begin VB.Label Label5 
      Caption         =   "Informação"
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
      Left            =   3840
      TabIndex        =   33
      Top             =   600
      Width           =   1335
   End
   Begin VB.Label Label6 
      Caption         =   "Telefone"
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
      Left            =   8760
      TabIndex        =   32
      Top             =   600
      Width           =   1335
   End
   Begin VB.Label Label7 
      Caption         =   "Ramal"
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
      Left            =   10440
      TabIndex        =   31
      Top             =   600
      Width           =   1335
   End
   Begin VB.Label Label9 
      Caption         =   "Cod.Equip."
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
      Left            =   3345
      TabIndex        =   30
      Top             =   1320
      Width           =   1335
   End
   Begin VB.Label Label10 
      Caption         =   "Equipamento"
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
      Left            =   5400
      TabIndex        =   29
      Top             =   1320
      Width           =   1335
   End
   Begin VB.Label Label11 
      Caption         =   "Unidade"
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
      Left            =   465
      TabIndex        =   28
      Top             =   1320
      Width           =   975
   End
   Begin VB.Label Label12 
      Caption         =   "Estrutura"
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
      Left            =   10065
      TabIndex        =   27
      Top             =   4200
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.Label Label8 
      Caption         =   "Descrição"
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
      Left            =   525
      TabIndex        =   26
      Top             =   2040
      Width           =   1335
   End
   Begin VB.Label Label13 
      Caption         =   "Situação/Observações"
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
      Left            =   7080
      TabIndex        =   25
      Top             =   2040
      Width           =   2055
   End
   Begin VB.Label Label14 
      Caption         =   "Prioridade"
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
      Left            =   465
      TabIndex        =   24
      Top             =   3360
      Width           =   1455
   End
   Begin VB.Label Label15 
      Caption         =   "Classificação"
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
      Left            =   4185
      TabIndex        =   23
      Top             =   3360
      Width           =   1335
   End
End
Attribute VB_Name = "frmPedidosIncluirLt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim rstCombos As New ADODB.Recordset
Dim strData As String
Private Sub btnDatapi_Click()
On Error GoTo Errado

    txtDatapi_DblClick
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnDatapt_Click()
On Error GoTo Errado

    txtDatapt_DblClick
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnEstrutura_Click()

    frmPesqEstrutura.Show vbModal, Me

End Sub

Private Sub btnOk_Click()
On Error GoTo Errado

    If Not Requerido(Me) Then Exit Sub
    
    If Format(txtDatapt, "######") < Format(txtDatapi, "######") Then
        MsgBox "A data de término do serviço não pode ser menor que a data de inicio."
        txtDatapt.BackColor = 8454143 'amarelo
        txtDatapi.BackColor = 8454143
        txtDatapi.SetFocus
        Exit Sub
    Else
        txtDatapt.BackColor = 16777215 'branco
        txtDatapi.BackColor = 16777215
    End If
    
    Call IncluirPedido
    
    With rstPedidos
       If .State = adStateOpen Then
        .Requery
        .MoveLast
       End If
    End With

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
   
End Sub
Private Sub btnPesqEquip_Click()
On Error GoTo Errado

    
    frmPesqEquipamentoLt.Show vbModal, Me

   
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnSair_Click()
On Error GoTo Errado
    Dim ctl As Control
    Dim lPassou As Boolean

    lPassou = True

    For Each ctl In Me.Controls
      If TypeOf ctl Is TextBox Or TypeOf ctl Is ComboBox Or TypeOf ctl Is CheckBox Then
        If ctl.Name <> "txtEmissao" Then
         If Not IsNull(ctl) Then
            If ctl <> "" Then
                If ctl <> 0 Then
                    lPassou = False
                End If
            End If
         End If
        End If
      End If
    Next ctl
        
    If Not lPassou Then
        If MsgBox("Deseja realmente fechar este formulário e perder as alterações?", vbDefaultButton2 + vbYesNo, "Pergunta") = vbYes Then
            Unload Me
        Else
            Exit Sub
        End If
    Else
        Unload Me
    End If
   
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub



Private Sub cmbInformacao_Click()
On Error GoTo Errado

Dim rst As ADODB.Recordset

    Set rst = New ADODB.Recordset
    rst.Open "select nome,telefone,ramal from usuariosexternos where nome ='" & cmbInformacao & "'", cnn, adOpenStatic, adLockReadOnly
    If Not IsNull(rst!telefone) Then
      txtTelefone = rst!telefone
      txtRamal = rst!ramal
    End If
    rst.Close
    Set rst = Nothing
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
On Error GoTo Errado

    KeyAscii = Asc(UCase(Chr(KeyAscii)))

   
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro


End Sub

Private Sub Form_Load()
On Error GoTo Errado
    
    chkLiberado.Enabled = (nNivelUsuario >= 5)
    txtEmissao = Date
    MonthView1 = Date
    MonthView1.ZOrder
'preenche combo informação
With rstCombos
    .Open "select nome from usuariosexternos where grupo='" & cGrupoUsuario & "'", cnn, adOpenStatic, adLockReadOnly
    .MoveFirst
    cmbInformacao.Clear
    Do While Not .EOF
        cmbInformacao.AddItem !NOME
        .MoveNext
    Loop
    .Close
End With

cmbEstrutura.Text = "UTP"

cmbOrigemServico.Visible = (nNivelUsuario > 3)
Label19.Visible = (nNivelUsuario > 3)
   
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
End Sub

Private Sub IncluirPedido()
On Error GoTo Errado
Dim rstNumeroPed As ADODB.Recordset
Dim rstIncluirPedido As New ADODB.Recordset
Dim intNumPed As Integer

Set rstNumeroPed = New ADODB.Recordset
rstNumeroPed.Open "select max(pedido) from PedidosTermo where deptosolicitante='" & cGrupoUsuario & "'", cnn, adOpenStatic, adLockReadOnly
    
    If IsNull(rstNumeroPed(0)) Then
        intNumPed = 0
    Else
        intNumPed = rstNumeroPed(0)
    End If

With rstIncluirPedido
    If MsgBox("Deseja realmente incluir este novo pedido?", vbDefaultButton2 + vbYesNo, "Pergunta") = vbYes Then
        .Open "PedidosTermo", cnn, adOpenKeyset, adLockOptimistic
            .AddNew
                !pedido = intNumPed + 1
                !emissao = txtEmissao
                !horapedido = Time
                !DEPTOSOLICITANTE = cGrupoUsuario
                !telefone = txtTelefone
                !ramal = txtRamal
                !informacao = cmbInformacao
                !COD_EQUIPA = txtCodEquip
                !equipamento = txtEquipamento
                !estrutura = cmbEstrutura
                !unidade = cmbUnidade
                !DESCRICAO = txtDescricao
                !areaacionada = cmbAreaAcionada
                !Classificacao = cmbClassificacao
                !Prioridade = cmbPrioridade
                !liberado = chkLiberado 'necessita material
                !Situacao = txtSituacao
                !origem = cmbOrigemServico
                !visto = False
                If txtDatapi = "" Or txtDatapt = "" Then
                    !datapi = Null
                    !DATAPT = Null
                Else
                    !datapi = txtDatapi
                    !DATAPT = txtDatapt
                End If
                !criadopor = cUsuario
            .Update
        
        MsgBox "O novo pedido foi criado com sucesso" & _
        vbCrLf & vbCrLf & "O numero dele é " & rstIncluirPedido!pedido
        Unload Me
    Else
        Exit Sub
    End If
End With

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
End Sub

Private Sub MonthView1_DateClick(ByVal DateClicked As Date)
On Error GoTo Errado

    Select Case strData
        Case Is = "Inicio"
            txtDatapi = MonthView1
        Case Is = "Termino"
            txtDatapt = MonthView1
    End Select

    MonthView1.Visible = False
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub txtDatapi_DblClick()
On Error GoTo Errado
   
    strData = "Inicio"
    MonthView1.Left = txtDatapi.Left + 420
    MonthView1.Visible = Not MonthView1.Visible
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub txtDatapt_DblClick()
On Error GoTo Errado

    strData = "Termino"
    MonthView1.Left = txtDatapt.Left + 420
    MonthView1.Visible = Not MonthView1.Visible
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub txtEquipamento_DblClick()
On Error GoTo Errado

    If txtCodEquip = "" Then Exit Sub
    
    frmDetalheEquipamentoLt.Show vbModal, Me
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

