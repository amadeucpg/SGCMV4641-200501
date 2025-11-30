VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.ocx"
Begin VB.MDIForm frmPrincipal 
   BackColor       =   &H8000000C&
   Caption         =   "SGCM - Sistema de Gerenciamento e Controle da Manutenção "
   ClientHeight    =   8430
   ClientLeft      =   225
   ClientTop       =   555
   ClientWidth     =   14880
   Icon            =   "Principal.frx":0000
   LinkTopic       =   "MDIForm1"
   StartUpPosition =   2  'CenterScreen
   Begin MSComDlg.CommonDialog CommonDialog2 
      Left            =   8880
      Top             =   4080
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSComctlLib.StatusBar sbStatusBar 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   1
      Top             =   8160
      Width           =   14880
      _ExtentX        =   26247
      _ExtentY        =   476
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   3
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Object.Width           =   20585
            Text            =   "Usuário"
            TextSave        =   "Usuário"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   6
            AutoSize        =   2
            TextSave        =   "04/05/2020"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            AutoSize        =   2
            TextSave        =   "07:46"
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSComDlg.CommonDialog dialogIndices 
      Left            =   5040
      Top             =   3720
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      CancelError     =   -1  'True
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   7080
      Top             =   3960
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.PictureBox Picture1 
      Align           =   1  'Align Top
      Height          =   2415
      Left            =   0
      ScaleHeight     =   2355
      ScaleWidth      =   14820
      TabIndex        =   0
      Top             =   0
      Width           =   14880
      Begin VB.Image Image1 
         Height          =   1095
         Left            =   720
         Top             =   600
         Width           =   2535
      End
   End
   Begin VB.Menu mnuFile 
      Caption         =   "&Serviços"
      Begin VB.Menu mnuServODS 
         Caption         =   "&ODS's"
         Begin VB.Menu mnuServODSODSCad 
            Caption         =   "&Cadastros em uso"
         End
         Begin VB.Menu mnuServODSODSRep 
            Caption         =   "ODS's Reprogramadas"
         End
         Begin VB.Menu mnuServODSODSCancel 
            Caption         =   "ODS's Canceladas"
         End
         Begin VB.Menu mnuGuiaEntrega 
            Caption         =   "Guias de Entrega de Serviços"
         End
         Begin VB.Menu mnuServODSEquip 
            Caption         =   "&Equipamentos"
         End
         Begin VB.Menu mnuServODSDiarias 
            Caption         =   "Diárias"
            Visible         =   0   'False
            Begin VB.Menu mnuServODSGrafMRS 
               Caption         =   "Índices de monitoramento"
               Visible         =   0   'False
            End
            Begin VB.Menu mnuServODSDiariasCad 
               Caption         =   "&Cadastros"
            End
            Begin VB.Menu mnuServODSDiariasRel 
               Caption         =   "&Relatórios"
            End
         End
         Begin VB.Menu mnuPreventivas 
            Caption         =   "Preventivas"
         End
      End
      Begin VB.Menu mnuServApropr 
         Caption         =   "&Apropriações"
         Visible         =   0   'False
         Begin VB.Menu mnuServAproprCad 
            Caption         =   "&Cadastros"
         End
         Begin VB.Menu mnuServAproprRel 
            Caption         =   "&Relatórios"
         End
      End
      Begin VB.Menu mnuServJustificativas 
         Caption         =   "&Justificativas"
         Visible         =   0   'False
         Begin VB.Menu mnuServJustificativasCad 
            Caption         =   "&Cadastros"
         End
         Begin VB.Menu mnuServJustificativasRel 
            Caption         =   "Relatórios"
         End
      End
      Begin VB.Menu mnuServPedidos 
         Caption         =   "&Pedidos"
         Begin VB.Menu mnuServSistPedLHT 
            Caption         =   "GPT/GPB"
         End
         Begin VB.Menu mnuServSistPedLO 
            Caption         =   "GPP U.T.Piratininga"
         End
         Begin VB.Menu mnuServPedLT 
            Caption         =   "&Térmicas"
            Visible         =   0   'False
         End
         Begin VB.Menu mnuServSistPedLHB 
            Caption         =   "GPH"
         End
         Begin VB.Menu mnuServSistPiratRel 
            Caption         =   "&Relatórios"
            Visible         =   0   'False
         End
      End
      Begin VB.Menu mnulinha 
         Caption         =   "-"
      End
      Begin VB.Menu mnuCronoGeral 
         Caption         =   "Cronograma Planejadas"
      End
      Begin VB.Menu mnuAtualCrono 
         Caption         =   "Atualizar Cronograma"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuPieIsr 
         Caption         =   "Controle de PIE e ISR"
         Visible         =   0   'False
      End
   End
   Begin VB.Menu mnuHB 
      Caption         =   "&Henry Borden"
      Begin VB.Menu mnuHBODS 
         Caption         =   "ODS"
      End
      Begin VB.Menu mnuHBPEDIDOS 
         Caption         =   "PEDIDOS"
      End
      Begin VB.Menu mnuHBFom 
         Caption         =   "FOM"
      End
      Begin VB.Menu mnuSepara1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuManutencaoPrevHB 
         Caption         =   "Cronograma de Manutenção Preventiva - Henry Borden"
      End
      Begin VB.Menu mnuHBSgqRT 
         Caption         =   "Rotinas de Trabalho - Henry Borden"
      End
   End
   Begin VB.Menu mnuSeguranca 
      Caption         =   "&Segurança"
      Begin VB.Menu mnuServODSODSLTB 
         Caption         =   "L.T.B."
      End
      Begin VB.Menu mnuIsr 
         Caption         =   "I.S.R."
         Enabled         =   0   'False
      End
      Begin VB.Menu mnuPie 
         Caption         =   "P.I.E."
      End
      Begin VB.Menu mnuApr 
         Caption         =   "A.P.R."
         Enabled         =   0   'False
      End
   End
   Begin VB.Menu mnuEstatistica 
      Caption         =   "&Estatisticas"
      Begin VB.Menu mnuIndicess 
         Caption         =   "Indices"
      End
      Begin VB.Menu mnuGraf 
         Caption         =   "Gráficos"
         Begin VB.Menu mnuGrafico 
            Caption         =   "Gráficos IPC"
         End
         Begin VB.Menu mnuGrafAtendimentoPSV 
            Caption         =   "Gráficos Atendimento aos PSV's"
         End
      End
   End
   Begin VB.Menu mnuServCompras 
      Caption         =   "&Compras e Contratos"
      Begin VB.Menu mnuServContratosGerencia 
         Caption         =   "Gerenciar Compras e Contratos em andamento"
      End
      Begin VB.Menu mnuServContratosCad 
         Caption         =   "&Cadastros de Compras e Contratações"
      End
      Begin VB.Menu mnuServComprasCad 
         Caption         =   "&Cadastros Compras Antigas"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuPeqCompras 
         Caption         =   "P. Compras(NF Eletronica) - Consulta"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuFundoFixo 
         Caption         =   "Fundo Fixo"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuPlanejamentoFF 
         Caption         =   "Planejamento do Fundo Fixo"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuListaFechamentos 
         Caption         =   "Fechamentos de caixa"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuJustificativas 
         Caption         =   "Peq Compras Justificativas - Consulta"
         Visible         =   0   'False
         Begin VB.Menu mnuNF 
            Caption         =   "Nota Fiscal"
         End
         Begin VB.Menu mnuDiarias 
            Caption         =   "Diárias"
         End
         Begin VB.Menu mnuBVP 
            Caption         =   "BVP's"
         End
      End
   End
   Begin VB.Menu mnuListaRecibos 
      Caption         =   " Recibos de Adiantamento"
      Visible         =   0   'False
      Begin VB.Menu mnuConsultas 
         Caption         =   "Consultas"
         Begin VB.Menu mnuServAlmoxarifadoCons 
            Caption         =   "&Materiais"
         End
         Begin VB.Menu mnuServAlmoxarifadoImport 
            Caption         =   "&Fornecedores"
         End
      End
      Begin VB.Menu mnuServContratosCadObsoletos 
         Caption         =   "Cadastros obsoletos(> 5 anos)"
      End
      Begin VB.Menu mnuServContratosRel 
         Caption         =   "&Relatórios"
         Visible         =   0   'False
      End
   End
   Begin VB.Menu mnuFerr 
      Caption         =   "Controle &Ferramentas"
      Visible         =   0   'False
      Begin VB.Menu mnuFerrInstr 
         Caption         =   "&Instrumentos"
         Begin VB.Menu mnuFerrInstrCad 
            Caption         =   "&Cadastros"
         End
         Begin VB.Menu mnuFerrInstrRel 
            Caption         =   "&Relatórios"
            Begin VB.Menu mnuFerrInstrRelDataAfericao 
               Caption         =   "Data de Aferição Vencida"
            End
            Begin VB.Menu mnuFerrInstrRelInstrCod 
               Caption         =   "Instrumentos por Código"
            End
            Begin VB.Menu mnuFerrInstrRelMovEst 
               Caption         =   "Movimentação por Estado"
            End
            Begin VB.Menu mnuFerrInstrRelMovInstr 
               Caption         =   "Movimentação por Instrumento"
            End
         End
      End
      Begin VB.Menu mnuFerrCat 
         Caption         =   "&Categorias"
         Begin VB.Menu mnuFerrCatCad 
            Caption         =   "&Cadastro"
         End
         Begin VB.Menu mnuFerrCatRel 
            Caption         =   "&Relatórios"
         End
      End
   End
   Begin VB.Menu mnuSGQ 
      Caption         =   "S&GQ"
      Visible         =   0   'False
   End
   Begin VB.Menu mnuInfCom 
      Caption         =   "&Informações Comerciais"
      Visible         =   0   'False
      Begin VB.Menu mnuInfComCli 
         Caption         =   "&Clientes"
         Begin VB.Menu mnuInfComCliCad 
            Caption         =   "&Cadastro"
         End
         Begin VB.Menu mnuInfComCliRel 
            Caption         =   "&Relatórios"
            Enabled         =   0   'False
         End
      End
      Begin VB.Menu mnuInfComOrc 
         Caption         =   "&Orçamentos"
         Begin VB.Menu mnuInfComOrcCad 
            Caption         =   "&Cadastro"
         End
         Begin VB.Menu mnuInfComOrcRel 
            Caption         =   "&Relatórios"
            Enabled         =   0   'False
         End
      End
   End
   Begin VB.Menu mnuConfPessoal 
      Caption         =   "&Pessoal"
      Visible         =   0   'False
      Begin VB.Menu mnuConfPessoalCad 
         Caption         =   "&Cadastro"
      End
      Begin VB.Menu mnuConfPessoalRel 
         Caption         =   "&Relatórios"
         Begin VB.Menu mnuConfPessoalRelCadastro 
            Caption         =   "Cadas&tro"
         End
         Begin VB.Menu mnuConfPessoalRelPresenca 
            Caption         =   "&Lista de Presença"
         End
         Begin VB.Menu mnuConfPessoalRelFerias 
            Caption         =   "Férias"
         End
         Begin VB.Menu mnuConf111 
            Caption         =   "-"
         End
      End
      Begin VB.Menu mnuConfPessoalApont 
         Caption         =   "&Apontamentos"
         Begin VB.Menu mnuConfPessoalApontCad 
            Caption         =   "&Cadastro"
         End
         Begin VB.Menu mnuConfPessoalApontCadOcorr 
            Caption         =   "&Cód. Ocorrências"
         End
      End
      Begin VB.Menu mnuConfPessoalApontRel 
         Caption         =   "&Relatórios"
         Begin VB.Menu mnuConfPessoalApontRelApont 
            Caption         =   "&Apontamentos"
         End
         Begin VB.Menu mnuConfPessoalApontRelArea 
            Caption         =   "A&pontamentos por Área"
         End
      End
      Begin VB.Menu mnuControleHE 
         Caption         =   "Controle de Horas-Extras"
      End
   End
   Begin VB.Menu mnuUtilidades 
      Caption         =   "&Utilidades"
      Begin VB.Menu mnuCalendarioMes 
         Caption         =   "Calendário"
      End
      Begin VB.Menu mnuCalendario 
         Caption         =   "Calendário Anual"
      End
      Begin VB.Menu mnuCalculadora 
         Caption         =   "Calculadora"
      End
   End
   Begin VB.Menu mnuConf 
      Caption         =   "&Configurações"
      Begin VB.Menu mnuConfUser 
         Caption         =   "&Usuários"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuConfUserCad 
         Caption         =   "Usuário"
      End
      Begin VB.Menu mnuConfAlterarSenha 
         Caption         =   "Alterar Senha"
      End
      Begin VB.Menu mnuConfComandos 
         Caption         =   "&Comandos"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuConfLocal 
         Caption         =   "Local"
      End
      Begin VB.Menu mnuAdministrador 
         Caption         =   "Administrador"
      End
   End
   Begin VB.Menu mnuHelpAbout 
      Caption         =   "Sobre "
   End
   Begin VB.Menu mnuSair 
      Caption         =   "Sai&r"
   End
End
Attribute VB_Name = "frmPrincipal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub MDIForm_Load()
On Error GoTo Errado
    Dim i As Integer
    Dim cChave As String
    
    Me.Caption = Me.Caption & " - Versão " & App.Major & "." & App.Minor & "." & App.Revision
        
    
    mnuFundoFixo.Enabled = Not cUsuarioExterno
    mnuConfPessoal.Enabled = Not cUsuarioExterno
    mnuControleHE.Enabled = Not cUsuarioExterno
    mnuSGQ.Enabled = Not cUsuarioExterno
    mnuIndicess.Enabled = Not cUsuarioExterno
    mnuGrafico.Enabled = Not cUsuarioExterno
    mnuPeqCompras.Enabled = Not cUsuarioExterno
    
    If RegUsusario = 1 Then mnuPeqCompras.Enabled = True
    
    sbStatusBar.Panels(1).Text = "Usuário: " & cNomeUsuario
    
    'Registra o evento
    DataAtual = Month(Date) & "/" & Day(Date) & "/" & Year(Date)
    cnn.Execute "insert into LogEventos(Formulario,Operacao,Data,Hora,Usuario,Evento) values('" & Me.Name & _
                    "','Entrar','" & DataAtual & "','" & Time & "'" & _
                    ",'" & cNomeUsuario & "', 'Entrou no sistema')"


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub MDIForm_QueryUnload(Cancel As Integer, UnloadMode As Integer)
On Error GoTo Errado
    Dim rst As New ADODB.Recordset
    
    If cUsuarioExterno Then
        rst.Open "select * from UsuariosExternos where registro=" & RegUsusario & _
                    " and senha='" & cSenha & "'", cnn, adOpenKeyset, adLockOptimistic
    Else
        rst.Open "SELECT * " & _
        "FROM PESSOAL WHERE NOME =" & "'" & cNomeUsuario & "'", cnn, adOpenKeyset, adLockPessimistic
    End If

    rst!ONLINE = False
    rst.Update
    rst.Close
    
    'Registra o evento
    DataAtual = Month(Date) & "/" & Day(Date) & "/" & Year(Date)
    cnn.Execute "insert into LogEventos(Formulario,Operacao,Data,Hora,Usuario,Evento) values('" & Me.Name & _
                    "','Sair','" & DataAtual & "','" & Time & "'" & _
                    ",'" & cNomeUsuario & "', 'Saiu do sistema')"

    Dim i As Integer
    
    For i = Forms.Count - 1 To 0 Step -1
         Unload Forms(i)
    Next i

    If cnnFom.State = adStateOpen Then cnnFom.Close
    If cnn.State = adStateOpen Then cnn.Close

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub MDIForm_Resize()
On Error GoTo Errado
Dim foto
Dim Quant_Arquivos

    Quant_Arquivos = ContarArquivo("\\172.16.4.186\manutencao\Imagens\usinas\", False) - 1

    Randomize
    foto = Int((Quant_Arquivos * Rnd()) + 1)

    If (foto <= Quant_Arquivos And foto > 0) Then
        Image1.Picture = LoadPicture("\\172.16.4.186\manutencao\Imagens\usinas\" & foto & ".jpg")
    End If
    
    With Picture1
        .Cls
        .Visible = True
        .AutoRedraw = True
        .BackColor = &H8000000C
        .Height = Me.Height
    End With
    'Para centralizar a imagem no fundo
    With Image1
        .Top = Picture1.Height / 2 - Image1.Height / 2
        .Left = Picture1.Width / 2 - Image1.Width / 2
        'ou expandir a imagem por todo o fundo
        .Stretch = True
        .Top = 0
        .Left = 0
        .Height = Picture1.Height
        .Width = Picture1.Width
    End With
    
    Picture1.PaintPicture Image1, Image1.Left, Image1.Top, Image1.Width, Image1.Height
    frmPrincipal.Picture = Picture1.Image
    Picture1.Visible = False

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub mnuAdministrador_Click()
On Error GoTo Errado
Dim rst As New ADODB.Recordset

    pwd = InputBox("Digite a senha de administração.")
    
    If pwd = 4321 Then
        ContandoParaDerrubar = 1
        rst.Open "tbDerruba", cnn, adOpenKeyset, adLockOptimistic
        rst!derruba = True
        rst.Update
        rst.Close
    Else
        MsgBox "Senha incorreta"
    End If

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub mnuBVP_Click()

    TipoGasto = "BVP"
    frmListaJustificativaGastos.Show vbModal, Me

End Sub

Private Sub mnuCalculadora_Click()
Dim X As Double

    X = Shell("calc", vbNormalFocus)
    
End Sub

Private Sub mnuCalendario_Click()

    'frmCalendario.Show
    frmCalendarioAnual.Show

End Sub

Private Sub mnuCalendarioMes_Click()

    frmCalendario.Show

End Sub

Private Sub mnuConfAlterarSenha_Click()

    frmAlterarSenha.Show vbModal, Me

End Sub

Private Sub mnuConfComandos_Click()

        frmComandosLista.Show vbModal, Me
        
End Sub

Private Sub mnuConfLocal_Click()
On Error GoTo Errado

    MsgBox "O aplicativo está sendo executado no endereço:" & vbCrLf & " '' " & App.Path & " ''"

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub mnuConfPessoalApontCad_Click()

    If VerComando(frmPessoalApontamentosLista.Name & ".Open", "V", True) Then
        frmPessoalApontamentosLista.Show vbModal, Me
    End If
    
End Sub

Private Sub mnuConfPessoalApontCadOcorr_Click()

    If VerComando(frmPessoalOcorrenciasLista.Name & ".Open", "V", True) Then
        frmPessoalOcorrenciasLista.Show vbModal, Me
    End If
    
End Sub

Private Sub mnuConfPessoalCad_Click()

        frmPessoalLista.Show vbModal, Me
    
End Sub

Private Sub mnuConfPessoalHorasCad_Click()
    If VerComando(frmPessoalCHorasLista.Name & ".Open", "V", True) Then
        frmPessoalCHorasLista.Show vbModal, Me
    End If
End Sub

Private Sub mnuControleAdiantamentos_Click()

    frmListaRecibos.Show vbModal, Me

End Sub

Private Sub mnuConfUserCad_Click()

    frmUsuario.Show vbModal, Me

End Sub

Private Sub mnuControleHE_Click()
    
    rstAutorizaHe.Open "select * from autorizaHE", cnn, adOpenKeyset, adLockOptimistic
    
    frmAutorizaHE.Show vbModal, Me

End Sub

Private Sub mnuCronoGeral_Click()
On Error GoTo Err_Sub

    OpenIt Me, "\\172.16.4.186\Manutencao\CronogramaGeral\Cronograma Macro.pdf"

'    With CommonDialog1
'
'        .CancelError = True
'        .InitDir = "\\sisarq\Manutencao\CronogramaGeral"
'        .ShowOpen
'        OpenIt Me, .FileName
'    End With
   
Exit_Sub:
    Exit Sub

Err_Sub:
    Select Case Err.Number
        Case 53
            cErro = "Desculpe-me, mas não encontrei o aplicativo "
        Case 32755
            cErro = "Operação cancelada."
        Case Else
            cErro = Err.Description
    End Select
    
    MsgBox cErro
    Resume Exit_Sub

End Sub

Private Sub mnuDiarias_Click()

    TipoGasto = "Diárias"
    frmListaJustificativaGastos.Show vbModal, Me

End Sub

Private Sub mnuFerrCatCad_Click()
    If VerComando(frmCategorias.Name & ".Open", "V", True) Then
        frmCategorias.Show vbModal, Me
    End If
End Sub

Private Sub mnuHBFom_Click()

    strTipoLista = "(destaque <> 1)" 'normais
    strCaptionLista = "FOM "
    
    frmFomLista.Show

End Sub

Private Sub mnuGrafAtendimentoPSV_Click()

    frmAguardeGrafPedidos.Show vbModal, Me

End Sub

Private Sub mnuGrafico_Click()

    frmParametrosGrafico.Show vbModal, Me

End Sub

Private Sub mnuGuiaEntrega_Click()
On Error GoTo Errado

    cCampos = "SELECT ods.*, relatorioods.* "
    cTabela = "FROM RelatorioOds INNER JOIN ODS ON RelatorioOds.Ods = ODS.ODS "
    cFiltro = ""
    cOrdem = "ORDER BY DATA"
    

    rstGuiaEntrega.Open cCampos + cTabela + cFiltro + cOrdem, cnn, adOpenStatic, adLockReadOnly
    
    If Not rstGuiaEntrega.EOF Then rstGuiaEntrega.MoveLast
    
    frmGuiasLista.Show vbModal, Me

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub


Private Sub mnuHBODS_Click()

    limite = TrataDatas(DateAdd("d", -1460, Date))
    
    strTipoLista = "(destaque <> 1) and (pedd >'" & limite & "' or fecha is null) "
    strLocal = "Henry Borden"
    strCaptionLista = "ODS - Henry Borden "
    
    frmOdsLista.Show

End Sub

Private Sub mnuHBPEDIDOS_Click()
On Error GoTo Errado

    cDepPedido = "OPH"
    With rstPedidos
        If .State = adStateOpen Then .Close
   
        .CursorLocation = adUseClient
        .Open "Select * from pedidoslt where deptosolicitante ='" & cDepPedido & "' and liberado <>0 order by pedido", cnn, adOpenKeyset, adLockOptimistic
        If Not .EOF Or Not .BOF Then
         .MoveLast
        Else
         MsgBox "Não existem pedidos para serem exibidos"
         Exit Sub
        End If
   End With

    frmPedidosLista.Show
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub mnuHBSgqRT_Click()
On Error GoTo Errado

    With CommonDialog2
        .CancelError = True
        .InitDir = "\\192.168.17.2\Documentos\Documentos Sistema de Gestão"
        .ShowOpen
        OpenIt Me, .FileName
    End With

Exit_SemErro:
    Exit Sub
Errado:
    If Err.Number = 32755 Then
    Else
        MsgBox Err.Description
    End If
    
    Resume Exit_SemErro

End Sub

Private Sub mnuHBSgqUsuarios_Click()

    strTipoLista = "UsuariosOs"

    frmUsuariosFomLista.Show vbModal, Me

End Sub

Private Sub mnuHBSgqUsuariosFacp_Click()

    strTipoLista = "UsuariosFacp"
    
    frmUsuariosFomLista.Show vbModal, Me

End Sub

Private Sub mnuIndiceArea_Click()

    frmParametroIndicesArea.Show vbModal, Me
    
End Sub

Private Sub mnuIndices_Click()

    frmParametroIndicesNew.Show vbModal, Me
    'frmParametroIndices.Show vbModal, Me

End Sub

Private Sub mnuIndiceTurma_Click()

    frmParametroIndicesTurma.Show vbModal, Me

End Sub

Private Sub mnuIndicess_Click()
On Error GoTo Err_Sub

    With dialogIndices
        .CancelError = True
        .InitDir = "\\172.16.4.186\Manutencao\Indices"
        .ShowOpen
    
        OpenIt Me, .FileName
    End With
   
Exit_Sub:
    Exit Sub

Err_Sub:
    Select Case Err.Number
        Case 53
            cErro = "Desculpe-me, mas não encontrei o aplicativo " & DataGrid2.Columns(2).Text
            MsgBox cErro
        Case 32755
            cErro = "Operação cancelada."
        Case Else
            cErro = Err.Description
            MsgBox cErro
    End Select
    
    Resume Exit_Sub

End Sub

Private Sub mnuListaFechamentos_Click()

    frmListaFechamentos.Show vbModal, Me

End Sub

Private Sub mnuListaRecibos_Click()

    frmListaRecibos.Show vbModal, Me

End Sub

Private Sub mnuManutencaoPrevHB_Click()
On Error GoTo Errado

    With CommonDialog1
        .CancelError = True
        .InitDir = "\\192.168.17.2\Cronogramas de Manutencao Preventiva"
        .ShowOpen
        OpenIt Me, .FileName
    End With

Exit_SemErro:
    Exit Sub
Errado:
    If Err.Number = 32755 Then
    Else
        MsgBox Err.Description
    End If
    
    Resume Exit_SemErro

End Sub

Private Sub mnuNF_Click()

    TipoGasto = "Nota Fiscal"
    frmListaJustificativaGastos.Show vbModal, Me

End Sub

Private Sub mnuPeqCompras_Click()

    frmPeqComprasLista.Show
    
End Sub

Private Sub mnuPie_Click()

    rsRelat.Open "select * from pie", cnn, adOpenStatic, adLockReadOnly
    Set rptPIE.DataSource = rsRelat
    rptPIE.Show vbModal, Me
    rsRelat.Close

End Sub

Private Sub mnuPieIsr_Click()
On Error GoTo Err_Sub

    OpenIt Me, "\\172.16.4.186\Manutencao\Controle_Pie_Isr\PIE's e ISR's 2011 controle.xls"
 
Exit_Sub:
    Exit Sub
Err_Sub:
    Select Case Err.Number
        Case 53
            cErro = "Desculpe-me, mas não encontrei o aplicativo "
        Case 32755
            cErro = "Operação cancelada."
        Case Else
            cErro = Err.Description
    End Select
    
    MsgBox cErro
    Resume Exit_Sub

End Sub

Private Sub mnuPlanejamentoFF_Click()

    frmFundoFixo.Show vbModal, Me

End Sub

Private Sub mnuPreventivas_Click()

    frmPreventivasLista.Show vbModal, Me

End Sub

Private Sub mnuSair_Click()
    If MsgBox("Você deseja realmente sair deste banco de dados", vbOKCancel, "Atenção!") = vbOK Then
        Unload Me
    End If
End Sub
Private Sub mnuHelpAbout_Click()
    frmSobre.Show vbModal, Me
End Sub

Private Sub mnuServAlmoxarifadoCons_Click()
On Error GoTo Errado

    strTipoLista = "Materiais"
    frmLista.Show vbModal, Me

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub mnuServAlmoxarifadoImport_Click()
On Error GoTo Errado
    
    strTipoLista = "EmpresaContratada"
    frmLista.Show vbModal, Me

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub mnuServAproprCad_Click()

    If VerComando(frmAH.Name & ".Open", "V", True) Then
        frmAH.Show vbModal, Me
    End If
    
End Sub

Private Sub mnuServComprasCad_Click()
    'If VerComando(frmComprasLista.Name & ".Open", "V", True) Then
        frmComprasLista.Show
    'End If
End Sub

Private Sub mnuServContratosCad_Click()
                
    strTipoListaContratos = "and ([INÍCIO DO PROCESSO] > '" & Format(DateAdd("yyyy", -20, Date), "mm/dd/yyyy") & "') "
    contratosGerencia = False
    frmContratosListaGerencia.Show
    
End Sub

Private Sub mnuServContratosCadObsoletos_Click()

    strTipoLista = "and ([INÍCIO DO PROCESSO]<='" & Format(DateAdd("yyyy", -20, Date), "mm/dd/yyyy") & "') "
    frmContratosLista.Show vbModal, Me

End Sub

Private Sub mnuServContratosGerencia_Click()

    strTipoListaContratos = "and ([INÍCIO DO PROCESSO] > '" & Format(DateAdd("yyyy", -20, Date), "mm/dd/yyyy") & "') "
    contratosGerencia = True
    frmContratosListaGerencia.Show
    
End Sub

Private Sub mnuServODSEquip_Click()

    frmPesqEquipamento.Show vbModal, Me

End Sub

Private Sub mnuServODSODSCad_Click()

    limite = TrataDatas(DateAdd("d", -1460, Date))
    
    strTipoLista = "(destaque <> 1) and (pedd >'" & limite & "' or fecha is null) "
    strCaptionLista = "ODS "
    strLocal = ""
    frmOdsLista.Show
    
End Sub

Private Sub mnuServODSODSLTBCad_Click()
    If VerComando(frmLTBLista.Name & ".Open", "V", True) Then
        frmLTBLista.Show vbModal, Me
    End If
End Sub

Private Sub mnuServODSODSCancel_Click()

    strTipoLista = "(destaque = 1)" 'canceladas
    strCaptionLista = "ODS's Canceladas "
    
    'If VerComando(frmOdsLista.Name & ".Open", "V", True) Then
        frmOdsLista.Show vbModal, Me
    'End If

End Sub

Private Sub mnuServODSODSLTB_Click()
        
        frmLTBLista.Show vbModal, Me

End Sub

Private Sub mnuServODSODSRep_Click()

    frmAlteracoesOds.Show vbModal, Me

End Sub

Private Sub mnuServPedLT_Click()
On Error GoTo Errado

    cCampos = "Select * "
    cTabela = "from PedidosTermo "
    cFiltro = "where emissao >'" & Format(DateAdd("yyyy", -3, Date), "mm/dd/yyyy") & "'"
    cOrdem = " order by pedido"
    
    With rstPedidos
        If .State = adStateOpen Then .Close
        .CursorLocation = adUseClient
        .Open cCampos & cTabela & cFiltro & cOrdem, cnn, adOpenKeyset, adLockOptimistic
        
        If Not .EOF Or Not .BOF Then
         .MoveLast
        Else
         MsgBox "Não existem pedidos para serem exibidos"
         Exit Sub
        End If
        
    End With
    
    frmPedidosListaLt.Show vbModal
    
Exit_SemErro:
    Exit Sub
Errado:

    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub mnuServSistPedLHB_Click()
On Error GoTo Errado

    cDepPedido = "OPH"
    With rstPedidos
        If .State = adStateOpen Then .Close
   
        .CursorLocation = adUseClient
        .Open "Select * from pedidoslt where deptosolicitante ='" & cDepPedido & "' and liberado <>0 order by pedido", cnn, adOpenKeyset, adLockOptimistic
        If Not .EOF Or Not .BOF Then
         .MoveLast
        Else
         MsgBox "Não existem pedidos para serem exibidos"
         Exit Sub
        End If
   End With

    frmPedidosLista.Show
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub mnuServSistPedLHT_Click()
On Error GoTo Errado

     cDepPedido = "OPT"
     
     With rstPedidos
         If .State = adStateOpen Then .Close
    
         .CursorLocation = adUseClient
         .Open "Select * from pedidoslt where deptosolicitante ='" & cDepPedido & "' and liberado <>0 order by pedido", cnn, adOpenKeyset, adLockOptimistic
         
         If Not .EOF Or Not .BOF Then
          .MoveLast
         Else
          MsgBox "Não existem pedidos para serem exibidos"
          Exit Sub
         End If
    End With

    frmPedidosLista.Show

    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub mnuServSistPedLO_Click()
On Error GoTo Errado

    cDepPedido = "GPP"
    
    With rstPedidos
        If .State = adStateOpen Then .Close
   
        .CursorLocation = adUseClient
        .Open "Select * from pedidoslt where deptosolicitante ='" & cDepPedido & "' and liberado <> 0 order by pedido", cnn, adOpenKeyset, adLockOptimistic
        If Not .EOF Or Not .BOF Then
         .MoveLast
        Else
         MsgBox "Não existem pedidos para serem exibidos"
         Exit Sub
        End If
   End With

    frmPedidosLista.Show
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub
Private Sub mnuSGQ_Click()
'Tratamento de erros
On Error GoTo Errado

    Dim hwnd As Long
    Dim permitir As Boolean
    
    'Verificar se tem permissão para usar
    permitir = False
    If RegUsusario = 1101 Then permitir = True
    If RegUsusario = 1114 Then permitir = True
    If RegUsusario = 1151 Then permitir = True
    If RegUsusario = 1195 Then permitir = True
    If RegUsusario = 1211 Then permitir = True
    If RegUsusario = 1218 Then permitir = True
    If RegUsusario = 1219 Then permitir = True
    If RegUsusario = 1223 Then permitir = True
    If RegUsusario = 1526 Then permitir = True
    
    If Not permitir Then
        MsgBox "Voce não tem permissão para utilizar este aplicativo." & vbCrLf & "Por favor contate o Gestor da Qualidade."
        Exit Sub
    End If
    
    hwnd = Shell("\\172.16.4.186\tem\sistemas$\SGQ.exe " & RegUsusario)

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

