VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmDetalheEquipamentoLt 
   Caption         =   "Equipamento"
   ClientHeight    =   6195
   ClientLeft      =   2385
   ClientTop       =   3615
   ClientWidth     =   7635
   ForeColor       =   &H00FF0000&
   Icon            =   "DetalheEquipamentoLt.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6195
   ScaleWidth      =   7635
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Command1 
      Caption         =   "Ver histórico"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   645
      Left            =   6090
      TabIndex        =   19
      Top             =   2730
      Width           =   1380
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "DetalheEquipamentoLt.frx":08CA
      Height          =   2430
      Left            =   105
      TabIndex        =   18
      Top             =   3675
      Width           =   7365
      _ExtentX        =   12991
      _ExtentY        =   4286
      _Version        =   393216
      AllowUpdate     =   -1  'True
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Caption         =   "Histórico de manutenções no equipamento"
      ColumnCount     =   5
      BeginProperty Column00 
         DataField       =   "pedido"
         Caption         =   "Pedido"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "emissao"
         Caption         =   "Emissão"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column02 
         DataField       =   "datarr"
         Caption         =   "Conclusão"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column03 
         DataField       =   "descricao"
         Caption         =   "Descrição do serviço"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column04 
         DataField       =   "relatorio"
         Caption         =   "Relatório"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            WrapText        =   -1  'True
            ColumnWidth     =   615,118
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   5999,812
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   5999,812
         EndProperty
      EndProperty
   End
   Begin VB.Label lblCodDetalhe3 
      AutoSize        =   -1  'True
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
      Left            =   105
      TabIndex        =   17
      Top             =   3255
      Width           =   90
   End
   Begin VB.Label lblDetalhe3 
      AutoSize        =   -1  'True
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   300
      Left            =   840
      TabIndex        =   16
      Top             =   3255
      Width           =   90
   End
   Begin VB.Label lblDetalhe2 
      AutoSize        =   -1  'True
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   300
      Left            =   840
      TabIndex        =   15
      Top             =   2835
      Width           =   90
   End
   Begin VB.Label lblCodDetalhe2 
      AutoSize        =   -1  'True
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
      Left            =   105
      TabIndex        =   14
      Top             =   2835
      Width           =   90
   End
   Begin VB.Label lblCodDetalhe1 
      AutoSize        =   -1  'True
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
      Left            =   105
      TabIndex        =   13
      Top             =   2415
      Width           =   90
   End
   Begin VB.Label lblDetalhe1 
      AutoSize        =   -1  'True
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   300
      Left            =   840
      TabIndex        =   12
      Top             =   2415
      Width           =   90
   End
   Begin VB.Label lblEquipamento 
      AutoSize        =   -1  'True
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   300
      Left            =   840
      TabIndex        =   11
      Top             =   1995
      Width           =   90
   End
   Begin VB.Label lblCodEquipamento 
      AutoSize        =   -1  'True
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
      Left            =   105
      TabIndex        =   10
      Top             =   1995
      Width           =   90
   End
   Begin VB.Label lblCodUnidade 
      AutoSize        =   -1  'True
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
      Left            =   105
      TabIndex        =   9
      Top             =   1605
      Width           =   90
   End
   Begin VB.Label lblUnidade 
      AutoSize        =   -1  'True
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   300
      Left            =   840
      TabIndex        =   8
      Top             =   1605
      Width           =   90
   End
   Begin VB.Label lblEstrutura 
      AutoSize        =   -1  'True
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   300
      Left            =   840
      TabIndex        =   7
      Top             =   1245
      Width           =   90
   End
   Begin VB.Label lblCodEstrutura 
      AutoSize        =   -1  'True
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
      Left            =   105
      TabIndex        =   6
      Top             =   1245
      Width           =   90
   End
   Begin VB.Label lblArea 
      AutoSize        =   -1  'True
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   300
      Left            =   840
      TabIndex        =   5
      Top             =   885
      Width           =   90
   End
   Begin VB.Label lblCodArea 
      AutoSize        =   -1  'True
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
      Left            =   105
      TabIndex        =   4
      Top             =   885
      Width           =   90
   End
   Begin VB.Label lblCodSistema 
      AutoSize        =   -1  'True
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
      Left            =   105
      TabIndex        =   3
      Top             =   525
      Width           =   90
   End
   Begin VB.Label lblSistema 
      AutoSize        =   -1  'True
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   300
      Left            =   840
      TabIndex        =   2
      Top             =   525
      Width           =   90
   End
   Begin VB.Label lblCodigo 
      AutoSize        =   -1  'True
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
      Left            =   1260
      TabIndex        =   1
      Top             =   0
      Width           =   90
   End
   Begin VB.Label Label1 
      Caption         =   "Código"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   105
      TabIndex        =   0
      Top             =   0
      Width           =   960
   End
End
Attribute VB_Name = "frmDetalheEquipamentoLt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim rs As New ADODB.Recordset
Private Sub Command1_Click()
    
    With Command1
        If .Caption = "Ver histórico" Then
            rs.CursorLocation = adUseClient
            rs.Open "Select pedido,emissao,datarr,descricao,relatorio from PedidosTermo where cod_equipa='" & lblCodigo & "' order by pedido", cnn, adOpenStatic, adLockReadOnly
            If Not rs.EOF Then
                Set DataGrid1.DataSource = rs
            Else
                MsgBox "Não existe registro de pedidos anteriores para este equipamento."
                rs.Close
                Exit Sub
            End If
            .Caption = "Fechar histórico"
        Else
            .Caption = "Ver histórico"
            rs.Close
        End If
    End With
    
    With Me
    If .Height = 6600 Then
        .Height = .Height - 2745
        .Top = .Top + 1372
    Else
        .Height = 6600
        .Top = .Top - 1372
    End If
    End With
    
End Sub

Private Sub Form_Load()

Me.Height = Me.Height - 2745

If IsLoaded("frmPedidosVisualLt") Then lblCodigo = frmPedidosVisualLt.txtCodEquip
If IsLoaded("frmPedidosAlterarLt") Then lblCodigo = frmPedidosAlterarLt.txtCodEquip
If IsLoaded("frmPedidosIncluirLt") Then lblCodigo = frmPedidosIncluirLt.txtCodEquip
If IsLoaded("frmPesqEquipamentolt") Then lblCodigo = frmPesqEquipamentoLt.trvData.SelectedItem.Tag
With rs
    Select Case Len(lblCodigo)
    Case Is = 4 'primeiro nivel
        .Open "select * from EquipamentosPiratininga where codigo= '" & Mid(lblCodigo, 1, 4) & "'", cnn, adOpenStatic, adLockReadOnly
            lblCodSistema = !codigo
            lblSistema.Left = lblCodSistema.Left + lblCodSistema.Width
            lblSistema = !descricao
        .Close
    Case Is = 7 'segundo nivel
        .Open "select * from EquipamentosPiratininga where codigo= '" & Mid(lblCodigo, 1, 4) & "'", cnn, adOpenStatic, adLockReadOnly
            lblCodSistema = !codigo
            lblSistema.Left = lblCodSistema.Left + lblCodSistema.Width
            lblSistema = !descricao
        .Close
        rs.Open "select * from EquipamentosPiratininga where codigo= '" & Mid(lblCodigo, 1, 7) & "'", cnn, adOpenStatic, adLockReadOnly
            lblCodArea = !codigo
            lblArea.Left = lblCodArea.Left + lblCodArea.Width
            lblArea = !descricao
        .Close
    Case Is = 10 'terceiro nivel
        .Open "select * from EquipamentosPiratininga where codigo= '" & Mid(lblCodigo, 1, 4) & "'", cnn, adOpenStatic, adLockReadOnly
            lblCodSistema = !codigo
            lblSistema.Left = lblCodSistema.Left + lblCodSistema.Width
            lblSistema = !descricao
        .Close
        rs.Open "select * from EquipamentosPiratininga where codigo= '" & Mid(lblCodigo, 1, 7) & "'", cnn, adOpenStatic, adLockReadOnly
            lblCodArea = !codigo
            lblArea.Left = lblCodArea.Left + lblCodArea.Width
            lblArea = !descricao
        .Close
        .Open "select * from EquipamentosPiratininga where codigo= '" & Mid(lblCodigo, 1, 10) & "'", cnn, adOpenStatic, adLockReadOnly
            lblCodEstrutura = !codigo
            lblEstrutura.Left = lblCodEstrutura.Left + lblCodEstrutura.Width
            lblEstrutura = !descricao
        .Close
    Case Is = 14
        .Open "select * from EquipamentosPiratininga where codigo= '" & Mid(lblCodigo, 1, 4) & "'", cnn, adOpenStatic, adLockReadOnly
            lblCodSistema = !codigo
            lblSistema.Left = lblCodSistema.Left + lblCodSistema.Width
            lblSistema = !descricao
        .Close
        rs.Open "select * from EquipamentosPiratininga where codigo= '" & Mid(lblCodigo, 1, 7) & "'", cnn, adOpenStatic, adLockReadOnly
            lblCodArea = !codigo
            lblArea.Left = lblCodArea.Left + lblCodArea.Width
            lblArea = !descricao
        .Close
        .Open "select * from EquipamentosPiratininga where codigo= '" & Mid(lblCodigo, 1, 10) & "'", cnn, adOpenStatic, adLockReadOnly
            lblCodEstrutura = !codigo
            lblEstrutura.Left = lblCodEstrutura.Left + lblCodEstrutura.Width
            lblEstrutura = !descricao
        .Close
        .Open "select * from EquipamentosPiratininga where codigo= '" & Mid(lblCodigo, 1, 14) & "'", cnn, adOpenStatic, adLockReadOnly
            lblCodUnidade = !codigo
            lblUnidade.Left = lblCodUnidade.Left + lblCodUnidade.Width
            lblUnidade = !descricao
        .Close
    Case Is = 17 'quarto nivel
        .Open "select * from EquipamentosPiratininga where codigo= '" & Mid(lblCodigo, 1, 4) & "'", cnn, adOpenStatic, adLockReadOnly
            lblCodSistema = !codigo
            lblSistema.Left = lblCodSistema.Left + lblCodSistema.Width
            lblSistema = !descricao
        .Close
        rs.Open "select * from EquipamentosPiratininga where codigo= '" & Mid(lblCodigo, 1, 7) & "'", cnn, adOpenStatic, adLockReadOnly
            lblCodArea = !codigo
            lblArea.Left = lblCodArea.Left + lblCodArea.Width
            lblArea = !descricao
        .Close
        .Open "select * from EquipamentosPiratininga where codigo= '" & Mid(lblCodigo, 1, 10) & "'", cnn, adOpenStatic, adLockReadOnly
            lblCodEstrutura = !codigo
            lblEstrutura.Left = lblCodEstrutura.Left + lblCodEstrutura.Width
            lblEstrutura = !descricao
        .Close
        .Open "select * from EquipamentosPiratininga where codigo= '" & Mid(lblCodigo, 1, 14) & "'", cnn, adOpenStatic, adLockReadOnly
            lblCodUnidade = !codigo
            lblUnidade.Left = lblCodUnidade.Left + lblCodUnidade.Width
            lblUnidade = !descricao
        .Close
        .Open "select * from EquipamentosPiratininga where codigo= '" & Mid(lblCodigo, 1, 17) & "'", cnn, adOpenStatic, adLockReadOnly
            If Not rs.EOF Then
                lblCodEquipamento = !codigo
                lblEquipamento.Left = lblCodEquipamento.Left + lblCodEquipamento.Width
                lblEquipamento = !descricao
            End If
        .Close
    Case Is = 20 'quito nivel
        .Open "select * from EquipamentosPiratininga where codigo= '" & Mid(lblCodigo, 1, 4) & "'", cnn, adOpenStatic, adLockReadOnly
            lblCodSistema = !codigo
            lblSistema.Left = lblCodSistema.Left + lblCodSistema.Width
            lblSistema = !descricao
        .Close
        rs.Open "select * from EquipamentosPiratininga where codigo= '" & Mid(lblCodigo, 1, 7) & "'", cnn, adOpenStatic, adLockReadOnly
            lblCodArea = !codigo
            lblArea.Left = lblCodArea.Left + lblCodArea.Width
            lblArea = !descricao
        .Close
        .Open "select * from EquipamentosPiratininga where codigo= '" & Mid(lblCodigo, 1, 10) & "'", cnn, adOpenStatic, adLockReadOnly
            lblCodEstrutura = !codigo
            lblEstrutura.Left = lblCodEstrutura.Left + lblCodEstrutura.Width
            lblEstrutura = !descricao
        .Close
        .Open "select * from EquipamentosPiratininga where codigo= '" & Mid(lblCodigo, 1, 14) & "'", cnn, adOpenStatic, adLockReadOnly
            lblCodUnidade = !codigo
            lblUnidade.Left = lblCodUnidade.Left + lblCodUnidade.Width
            lblUnidade = !descricao
        .Close
        .Open "select * from EquipamentosPiratininga where codigo= '" & Mid(lblCodigo, 1, 17) & "'", cnn, adOpenStatic, adLockReadOnly
            If Not rs.EOF Then
                lblCodEquipamento = !codigo
                lblEquipamento.Left = lblCodEquipamento.Left + lblCodEquipamento.Width
                lblEquipamento = !descricao
            End If
        .Close
        .Open "select * from EquipamentosPiratininga where codigo= '" & Mid(lblCodigo, 1, 20) & "'", cnn, adOpenStatic, adLockReadOnly
            If Not rs.EOF Then
                lblCodDetalhe1 = !codigo
                lblDetalhe1.Left = lblCodDetalhe1.Left + lblCodDetalhe1.Width
                lblDetalhe1 = !descricao
            End If
        .Close
    Case Is = 23 'sexto nivel
                .Open "select * from EquipamentosPiratininga where codigo= '" & Mid(lblCodigo, 1, 4) & "'", cnn, adOpenStatic, adLockReadOnly
                    lblCodSistema = !codigo
                    lblSistema.Left = lblCodSistema.Left + lblCodSistema.Width
                    lblSistema = !descricao
                .Close
                rs.Open "select * from EquipamentosPiratininga where codigo= '" & Mid(lblCodigo, 1, 7) & "'", cnn, adOpenStatic, adLockReadOnly
                    lblCodArea = !codigo
                    lblArea.Left = lblCodArea.Left + lblCodArea.Width
                    lblArea = !descricao
                .Close
                .Open "select * from EquipamentosPiratininga where codigo= '" & Mid(lblCodigo, 1, 10) & "'", cnn, adOpenStatic, adLockReadOnly
                    lblCodEstrutura = !codigo
                    lblEstrutura.Left = lblCodEstrutura.Left + lblCodEstrutura.Width
                    lblEstrutura = !descricao
                .Close
                .Open "select * from EquipamentosPiratininga where codigo= '" & Mid(lblCodigo, 1, 14) & "'", cnn, adOpenStatic, adLockReadOnly
                    lblCodUnidade = !codigo
                    lblUnidade.Left = lblCodUnidade.Left + lblCodUnidade.Width
                    lblUnidade = !descricao
                .Close
                .Open "select * from EquipamentosPiratininga where codigo= '" & Mid(lblCodigo, 1, 17) & "'", cnn, adOpenStatic, adLockReadOnly
                    If Not rs.EOF Then
                        lblCodEquipamento = !codigo
                        lblEquipamento.Left = lblCodEquipamento.Left + lblCodEquipamento.Width
                        lblEquipamento = !descricao
                    End If
                .Close
                .Open "select * from EquipamentosPiratininga where codigo= '" & Mid(lblCodigo, 1, 20) & "'", cnn, adOpenStatic, adLockReadOnly
                    If Not rs.EOF Then
                        lblCodDetalhe1 = !codigo
                        lblDetalhe1.Left = lblCodDetalhe1.Left + lblCodDetalhe1.Width
                        lblDetalhe1 = !descricao
                    End If
                .Close
                .Open "select * from EquipamentosPiratininga where codigo= '" & Mid(lblCodigo, 1, 23) & "'", cnn, adOpenStatic, adLockReadOnly
                    If Not rs.EOF Then
                        lblCodDetalhe2 = !codigo
                        lblDetalhe2.Left = lblCodDetalhe2.Left + lblCodDetalhe2.Width
                        lblDetalhe2 = !descricao
                    End If
                .Close
    
    Case Is = 26 'setimo nivel
                .Open "select * from EquipamentosPiratininga where codigo= '" & Mid(lblCodigo, 1, 4) & "'", cnn, adOpenStatic, adLockReadOnly
                    lblCodSistema = !codigo
                    lblSistema.Left = lblCodSistema.Left + lblCodSistema.Width
                    lblSistema = !descricao
                .Close
                rs.Open "select * from EquipamentosPiratininga where codigo= '" & Mid(lblCodigo, 1, 7) & "'", cnn, adOpenStatic, adLockReadOnly
                    lblCodArea = !codigo
                    lblArea.Left = lblCodArea.Left + lblCodArea.Width
                    lblArea = !descricao
                .Close
                .Open "select * from EquipamentosPiratininga where codigo= '" & Mid(lblCodigo, 1, 10) & "'", cnn, adOpenStatic, adLockReadOnly
                    lblCodEstrutura = !codigo
                    lblEstrutura.Left = lblCodEstrutura.Left + lblCodEstrutura.Width
                    lblEstrutura = !descricao
                .Close
                .Open "select * from EquipamentosPiratininga where codigo= '" & Mid(lblCodigo, 1, 14) & "'", cnn, adOpenStatic, adLockReadOnly
                    lblCodUnidade = !codigo
                    lblUnidade.Left = lblCodUnidade.Left + lblCodUnidade.Width
                    lblUnidade = !descricao
                .Close
                .Open "select * from EquipamentosPiratininga where codigo= '" & Mid(lblCodigo, 1, 17) & "'", cnn, adOpenStatic, adLockReadOnly
                    If Not rs.EOF Then
                        lblCodEquipamento = !codigo
                        lblEquipamento.Left = lblCodEquipamento.Left + lblCodEquipamento.Width
                        lblEquipamento = !descricao
                    End If
                .Close
                .Open "select * from EquipamentosPiratininga where codigo= '" & Mid(lblCodigo, 1, 20) & "'", cnn, adOpenStatic, adLockReadOnly
                    If Not rs.EOF Then
                        lblCodDetalhe1 = !codigo
                        lblDetalhe1.Left = lblCodDetalhe1.Left + lblCodDetalhe1.Width
                        lblDetalhe1 = !descricao
                    End If
                .Close
                .Open "select * from EquipamentosPiratininga where codigo= '" & Mid(lblCodigo, 1, 23) & "'", cnn, adOpenStatic, adLockReadOnly
                    If Not rs.EOF Then
                        lblCodDetalhe2 = !codigo
                        lblDetalhe2.Left = lblCodDetalhe2.Left + lblCodDetalhe2.Width
                        lblDetalhe2 = !descricao
                    End If
                .Close
                .Open "select * from EquipamentosPiratininga where codigo= '" & Mid(lblCodigo, 1, 26) & "'", cnn, adOpenStatic, adLockReadOnly
                    If Not rs.EOF Then
                        lblCodDetalhe3 = !codigo
                        lblDetalhe3.Left = lblCodDetalhe3.Left + lblCodDetalhe3.Width
                        lblDetalhe3 = !descricao
                    End If
                .Close
    End Select
End With

End Sub

Private Sub Form_Unload(Cancel As Integer)

    If rs.State = adStateOpen Then rs.Close

End Sub
