VERSION 5.00
Begin VB.Form frmContratosEncaminhamento 
   Caption         =   "Encaminhamento de Processos"
   ClientHeight    =   3780
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   9240
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   3780
   ScaleWidth      =   9240
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnCancelar 
      Caption         =   "Cancelar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   4733
      TabIndex        =   8
      Top             =   3240
      Width           =   1335
   End
   Begin VB.CommandButton btnEnviar 
      Caption         =   "Enviar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3173
      TabIndex        =   7
      Top             =   3240
      Width           =   1335
   End
   Begin VB.TextBox txtDetalhe 
      Height          =   2415
      Left            =   120
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   6
      Top             =   720
      Width           =   9015
   End
   Begin VB.TextBox txtNomeUsuario 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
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
      Left            =   5400
      TabIndex        =   4
      Text            =   "usuário"
      Top             =   0
      Width           =   3615
   End
   Begin VB.TextBox txtData 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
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
      Left            =   3480
      TabIndex        =   3
      Text            =   "Data"
      Top             =   0
      Width           =   1575
   End
   Begin VB.TextBox txtProcesso 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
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
      Left            =   1680
      TabIndex        =   0
      Text            =   "Processo"
      Top             =   0
      Width           =   855
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Label2"
      Height          =   195
      Left            =   120
      TabIndex        =   5
      Top             =   480
      Width           =   480
   End
   Begin VB.Label Label1 
      Caption         =   "Data: "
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
      Left            =   2760
      TabIndex        =   2
      Top             =   0
      Width           =   660
   End
   Begin VB.Label Label25 
      Caption         =   "Processo nº: "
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
      Left            =   120
      TabIndex        =   1
      Top             =   0
      Width           =   1620
   End
End
Attribute VB_Name = "frmContratosEncaminhamento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnCancelar_Click()
On Error GoTo Errado

    Unload Me

Exit_SemErro:
    Screen.MousePointer = vbDefault
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnEnviar_Click()
On Error GoTo Errado

    Dim rstAnexos As New ADODB.Recordset

    Screen.MousePointer = vbHourglass
        
    DataAtual = Month(Date) & "/" & Day(Date) & "/" & Year(Date)
        
    With frmContratosVisual
        Select Case strContratosEtapa
            Case Is = "Encaminhar para Coordenador" 'Etapa 1
                strMailPara = "mailto:?"
                strMailAssunt = "subject=Processo nº:-" & txtProcesso
                strMailTexto = "&body=Prezado,%0A%0AO processo supracitado referente a: " & _
                        .Adodc1.Recordset!objeto & ",%0A Está pronto para encaminhamento á Gerência.%0A%0A" & _
                        txtDetalhe & "%0A%0AAtenciosamente,%0A%0A%0A"
                
                
                ShellExecute hwnd, "open", strMailPara & strMailAssunt & strMailTexto, vbNullString, vbNullString, 5
                
                .Adodc1.Recordset!DataEnvioDoc = Date
                'Registra o evento
                cnn.Execute "insert into LogEventos(Formulario,Numero,Data,Hora,Usuario,Evento,Detalhe) values('frmContratosVisual'," & txtProcesso & _
                            ",'" & DataAtual & "','" & Time & "'" & _
                            ",'" & cNomeUsuario & "', 'Processo encaminhado ao Coordenador','" & txtDetalhe & "')"
            Case Is = "Devolver Gestor" 'Etapa 2 devolução
                strMailPara = "mailto:?"
                strMailAssunt = "subject=Processo nº:-" & txtProcesso & " - Devolvido para correções"
                strMailTexto = "&body=Prezado,%0A%0AO processo supracitado referente a: " & _
                        .Adodc1.Recordset!objeto & ",%0A Foi devolvido para as seguintes correções:%0A" & txtDetalhe & "%0A%0AAtenciosamente,%0A%0A%0A"
                
                
                ShellExecute hwnd, "open", strMailPara & strMailAssunt & strMailTexto, vbNullString, vbNullString, 5
                
                .Adodc1.Recordset!DataEnvioDoc = Null
                'Registra o evento
                cnn.Execute "insert into LogEventos(Formulario,Numero,Data,Hora,Usuario,Evento,Detalhe) values('frmContratosVisual'," & txtProcesso & _
                            ",'" & DataAtual & "','" & Time & "'" & _
                            ",'" & cNomeUsuario & "', 'Devolvido ao gestor para correções','" & txtDetalhe & "')"
            Case Is = "Enviar Gerencia" 'etapa 2 envio
                  'A
                If (dtRetornoPrd = "" And dtRetornoDiretoria = "") Then
                    strMailPara = "mailto:?"
                    strMailAssunt = "subject=Processo nº:-" & txtProcesso
                    strMailTexto = "&body=Prezado,%0A%0AO processo supracitado referente a: " & _
                                .Adodc1.Recordset!objeto & ",%0A Está pronto para encaminhamento ao PJ.%0A%0A%0AAtenciosamente,%0A%0A%0A"
                    
                   
                    ShellExecute hwnd, "open", strMailPara & strMailAssunt & strMailTexto, vbNullString, vbNullString, 5
                    
                    .Adodc1.Recordset!DataEmissaoDoc = Date
                   'Registra o evento
                    cnn.Execute "insert into LogEventos(Formulario,Numero,Data,Hora,Usuario,Evento,Detalhe) values('frmContratosVisual'," & txtProcesso & _
                                    ",'" & DataAtual & "','" & Time & "'" & _
                                    ",'" & cNomeUsuario & "', 'Processo encaminhado ao Gerente','" & txtDetalhe & "')"
                End If
                'B
                If (dtRetornoPrd <> "" And dtRetornoDiretoria = "") Then
                    strMailPara = "mailto:?"
                    strMailAssunt = "subject=Processo nº:-" & txtProcesso & " - Correção conforme Parecer Jurídico"
                    strMailTexto = "&body=Prezado,%0A%0AO processo supracitado referente a: " & _
                                .Adodc1.Recordset!objeto & ",%0A Foi corrigido conforme parecer jurídico e está pronto para encaminhamento.%0A%0A%0AAtenciosamente,%0A%0A%0A"
                   
                    ShellExecute hwnd, "open", strMailPara & strMailAssunt & strMailTexto, vbNullString, vbNullString, 5
                    
                    .Adodc1.Recordset!DataEmissaoDoc = Date
                  'Registra o evento
                    cnn.Execute "insert into LogEventos(Formulario,Numero,Data,Hora,Usuario,Evento,Detalhe) values('frmContratosVisual'," & txtProcesso & _
                                    ",'" & DataAtual & "','" & Time & "'" & _
                                    ",'" & cNomeUsuario & "', 'Documentos corrigidos conforme parecer jurídico e encaminhados ao Gerente','" & txtDetalhe & "')"
                End If
                'C
                If (dtRetornoPrd <> "" And dtRetornoDiretoria <> "") Then
                    strMailPara = "mailto:?"
                    strMailAssunt = "subject=Processo nº:-" & txtProcesso & " - Correção por solicitação da Diretoria"
                    strMailTexto = "&body=Prezado,%0A%0AO processo supracitado referente a: " & _
                                .Adodc1.Recordset!objeto & ",%0A Foi corrigido conforme solicitado pela Diretoria e está pronto para encaminhamento.%0A%0A%0AAtenciosamente,%0A%0A%0A"
                   
                    ShellExecute hwnd, "open", strMailPara & strMailAssunt & strMailTexto, vbNullString, vbNullString, 5
                    
                    .Adodc1.Recordset!DataEmissaoDoc = Date
                    'Registra o evento
                    cnn.Execute "insert into LogEventos(Formulario,Numero,Data,Hora,Usuario,Evento,Detalhe) values('frmContratosVisual'," & txtProcesso & _
                                    ",'" & DataAtual & "','" & Time & "'" & _
                                    ",'" & cNomeUsuario & "', 'Documentos corrigidos conforme solicitação da Diretoria e encaminhados ao Gerente','" & txtDetalhe & "')"
                End If
            Case Is = "Devolver Coordenador" 'etapa 3 devolução
                strMailPara = "mailto:?"
                strMailAssunt = "subject=Processo nº:-" & txtProcesso & " - Devolvido para correções"
                strMailTexto = "&body=Prezado,%0A%0AO processo supracitado referente a: " & _
                        .Adodc1.Recordset!objeto & ",%0A Foi devolvido para as seguintes correções:%0A" & txtDetalhe & "%0A%0AAtenciosamente,%0A%0A%0A"
                
                
                ShellExecute hwnd, "open", strMailPara & strMailAssunt & strMailTexto, vbNullString, vbNullString, 5
                
                .Adodc1.Recordset!DataEmissaoDoc = Null
                'Registra o evento
                cnn.Execute "insert into LogEventos(Formulario,Numero,Data,Hora,Usuario,Evento,Detalhe) values('frmContratosVisual'," & txtProcesso & _
                            ",'" & DataAtual & "','" & Time & "'" & _
                            ",'" & cNomeUsuario & "', 'Devolvido ao coordenador para correções','" & txtDetalhe & "')"
            Case Is = "Enviar ao PJ" 'etapa 3 envio
            
                rstAnexos.Open "select * from ContratosAnexos where ProcessoAnexo =" & txtProcesso, cnn, adOpenStatic, adLockReadOnly
                strMailAnexos = ""
                
                If rstAnexos.RecordCount > 0 Then
                    strSegueAnexo = "Segue em anexo os documentos."
                    If Not rstAnexos.EOF Then
                        rstAnexos.MoveFirst
                        For i = 1 To rstAnexos.RecordCount Step 1
                            strMailAnexos = strMailAnexos & "&attach=" & rstAnexos!caminhonovo
                            rstAnexos.MoveNext
                        Next
                    End If
                    rstAnexos.Close
                Else
                    MsgBox "Não existem anexos a este processo." & vbCrLf & "Favor anexar os documentos antes de enviar o e-mail.", vbInformation, "Aviso"
                    Exit Sub
                    rstAnexos.Close
                End If
            
                strMailPara = "mailto:juridico@emae.com.br?"
                strMailAssunt = "subject=Solicitação de Avaliação Juridica para Aquisição ref. ao Processo nº:-" & txtProcesso
                strMailTexto = "&body=Prezados,%0A%0ASolicitamos a este departamento a avaliação juridica para aquisição." & _
                            "%0A%0A" & .Adodc1.Recordset!objeto & "%0AObservações:" & txtDetalhe & "%0A" & strSegueAnexo & "%0A%0AAtenciosamente,%0A%0A%0A"
               
                ShellExecute hwnd, "open", strMailPara & strMailAssunt & strMailTexto & strMailAnexos, vbNullString, vbNullString, 5
                
                .Adodc1.Recordset!DataEnvioPJ = Date
                'Registra o evento
                cnn.Execute "insert into LogEventos(Formulario,Numero,Data,Hora,Usuario,Evento,Detalhe) values('frmContratosVisual'," & txtProcesso & _
                                ",'" & DataAtual & "','" & Time & "'" & _
                                ",'" & cNomeUsuario & "', 'Processo encaminhado ao PJ','" & txtDetalhe & "')"
                                    
            Case Is = "Devolvido pela gerencia" 'etapa 5 devolução
                strMailPara = "mailto:?"
                strMailAssunt = "subject=Processo nº:-" & txtProcesso & " - Devolvido para correções"
                strMailTexto = "&body=Prezado,%0A%0AO processo supracitado referente a: " & _
                        .Adodc1.Recordset!objeto & ",%0A Foi devolvido para as seguintes correções:%0A" & txtDetalhe & "%0A%0AAtenciosamente,%0A%0A%0A"
                
                ShellExecute hwnd, "open", strMailPara & strMailAssunt & strMailTexto, vbNullString, vbNullString, 5
                
                .Adodc1.Recordset!DataEmissaoDoc = Null
                'Registra o evento
                cnn.Execute "insert into LogEventos(Formulario,Numero,Data,Hora,Usuario,Evento,Detalhe) values('frmContratosVisual'," & txtProcesso & _
                            ",'" & DataAtual & "','" & Time & "'" & _
                            ",'" & cNomeUsuario & "', 'Devolvido ao coordenador para correções','" & txtDetalhe & "')"
            Case Is = "Enviar para a diretoria" 'etapa 5 envio
                If MsgBox("Toda documentação foi anexada ao processo para envio à Diretoria?", vbYesNo) = vbYes Then
                    strMailPara = "mailto:?"
                    strMailAssunt = "subject=Encaminhamento para avaliação e aprovação do Processo nº:-" & txtProcesso
                    strMailTexto = "&body=Prezado Dr. Max,%0A%0AO processo supracitado referente a:-" & _
                                "%0A%0A" & .Adodc1.Recordset!objeto & "%0A%0AEstá a sua disposição para análise.%0A" & txtDetalhe & "%0AAtenciosamente,%0A%0A%0A"
                   
                    ShellExecute hwnd, "open", strMailPara & strMailAssunt & strMailTexto, vbNullString, vbNullString, 5
                    
                    .Adodc1.Recordset!DataEnvioDiretoria = Date
                    .Adodc1.Recordset.Update
                    'Registra o evento
                    cnn.Execute "insert into LogEventos(Formulario,Numero,Data,Hora,Usuario,Evento,Detalhe) values('frmContratosVisual'," & txtProcesso & _
                                    ",'" & DataAtual & "','" & Time & "'" & _
                                    ",'" & cNomeUsuario & "', 'Processo encaminhado a Diretoria','" & txtDetalhe & "')"
                End If
            Case Is = "Devolvido pela diretoria" 'etapa 6 devolução
                strMailPara = "mailto:?"
                strMailAssunt = "subject=Processo nº:-" & txtProcesso & " - Devolvido para correções"
                strMailTexto = "&body=Prezado,%0A%0AO processo supracitado referente a: " & _
                        .Adodc1.Recordset!objeto & ",%0A Foi devolvido para as seguintes correções:%0A" & txtDetalhe & "%0A%0A%0A"
                
                ShellExecute hwnd, "open", strMailPara & strMailAssunt & strMailTexto, vbNullString, vbNullString, 5
                
                .Adodc1.Recordset!DataEnvioDiretoria = Null
                'Registra o evento
                cnn.Execute "insert into LogEventos(Formulario,Numero,Data,Hora,Usuario,Evento,Detalhe) values('frmContratosVisual'," & txtProcesso & _
                                ",'" & DataAtual & "','" & Time & "'" & _
                                ",'" & cNomeUsuario & "', 'Devolvido pela Diretoria para correções.','" & txtDetalhe & "')"
           Case Is = "Enviar da diretoria" 'etapa 6 envio
                strMailPara = "mailto:?"
                strMailAssunt = "subject=Processo nº:-" & txtProcesso & " - Aprovado"
                strMailTexto = "&body=Prezado,%0A%0AO processo supracitado referente a: " & _
                        .Adodc1.Recordset!objeto & ",%0A Foi aprovado por esta Diretoria.%0A" & txtDetalhe & "%0A%0AAtenciosamente,%0A%0A%0A"
                
                ShellExecute hwnd, "open", strMailPara & strMailAssunt & strMailTexto, vbNullString, vbNullString, 5
                
                .Adodc1.Recordset!DataRetornoDiretoria = Date
                'Registra o evento
                cnn.Execute "insert into LogEventos(Formulario,Numero,Data,Hora,Usuario,Evento,Detalhe) values('frmContratosVisual'," & txtProcesso & _
                                ",'" & DataAtual & "','" & Time & "'" & _
                                ",'" & cNomeUsuario & "', 'Processo aprovado pela Diretoria.','" & txtDetalhe & "')"
            Case Is = "Devolvido pelo Suprimentos" 'etapa 7 devolução
                strMailPara = "mailto:?"
                strMailAssunt = "subject=Processo nº:-" & txtProcesso & " - Devolvido para correções"
                strMailTexto = "&body=Prezado,%0A%0AO processo supracitado referente a: " & _
                        .Adodc1.Recordset!objeto & ",%0A Foi devolvido para as seguintes correções:%0A" & txtDetalhe & "%0A%0AAtenciosamente,%0A%0A%0A"
                
                
                ShellExecute hwnd, "open", strMailPara & strMailAssunt & strMailTexto, vbNullString, vbNullString, 5
                
                .Adodc1.Recordset!DataEmissaoDoc = Null
                'Registra o evento
                cnn.Execute "insert into LogEventos(Formulario,Numero,Data,Hora,Usuario,Evento,Detalhe) values('frmContratosVisual'," & txtProcesso & _
                            ",'" & DataAtual & "','" & Time & "'" & _
                            ",'" & cNomeUsuario & "', 'Devolvido ao coordenador para correções','" & txtDetalhe & "')"
            Case Is = "Enviar para suprimentos" 'etapa 7 envio
                strMailPara = "mailto:?"
                strMailAssunt = "subject=Processo nº:-" & txtProcesso
                
                rstAnexos.Open "select * from ContratosAnexos where ProcessoAnexo =" & txtProcesso, cnn, adOpenStatic, adLockReadOnly
                strMailAnexos = ""
                
                If rstAnexos.RecordCount > 0 Then
                    strSegueAnexo = "Segue em anexo os documentos."
                    If Not rstAnexos.EOF Then
                        rstAnexos.MoveFirst
                        For i = 1 To rstAnexos.RecordCount Step 1
                            strMailAnexos = strMailAnexos & "&attach=" & rstAnexos!caminhonovo
                            rstAnexos.MoveNext
                        Next
                    End If
                    rstAnexos.Close
                End If
                
               strMailTexto = "&body=Prezado,%0A%0ASolicitamos as providências desse Departamento na realizaçõa do processo supracitado." & _
                                "%0A" & txtDetalhe & "%0A" & strSegueAnexo & "%0A%0A%0AAtenciosamente,%0A%0A%0A"
                                
                
                ShellExecute hwnd, "open", strMailPara & strMailAssunt & strMailTexto & strMailAnexos, vbNullString, vbNullString, 5
                
                .Adodc1.Recordset!DataEnvioAS = Date
                'Registra o evento
                cnn.Execute "insert into LogEventos(Formulario,Numero,Data,Hora,Usuario,Evento,Detalhe) values('frmContratosVisual'," & txtProcesso & _
                                ",'" & DataAtual & "','" & Time & "'" & _
                                ",'" & cNomeUsuario & "', 'Processo encaminhado para Suprimentos.','" & txtDetalhe & "')"
            Case Is = "Devolver Interno AS" 'Etapa 8
                strMailPara = "mailto:?"
                strMailAssunt = "subject=Processo nº:-" & txtProcesso & " - Devolvido para correções"
                strMailTexto = "&body=Prezado,%0A%0AO processo supracitado referente a: " & _
                        .Adodc1.Recordset!objeto & ",%0A%0A Foi devolvido para as seguintes correções:%0A" & txtDetalhe & "%0A%0A%0A%0A"
                
                ShellExecute hwnd, "open", strMailPara & strMailAssunt & strMailTexto, vbNullString, vbNullString, 5
                
                .Adodc1.Recordset!DataEnvioAS = Null
                'Registra o evento
                cnn.Execute "insert into LogEventos(Formulario,Numero,Data,Hora,Usuario,Evento,Detalhe) values('frmContratosVisual'," & txtProcesso & _
                            ",'" & DataAtual & "','" & Time & "'" & _
                            ",'" & cNomeUsuario & "', 'Devolvido ao coordenador para correções','" & txtDetalhe & "')"
            Case Is = "Encaminhar Interno AS" 'Etapa 8
                strMailPara = "mailto:?"
                strMailAssunt = "subject=Processo nº:-" & txtProcesso & " - Incluir Processo no GPL"
                strMailTexto = "&body=Prezado,%0A%0AIncluir o processo supracitado no GPL." & _
                        "%0A%0AObservações:%0A" & txtDetalhe & "%0A%0A%0A%0A"
                
                ShellExecute hwnd, "open", strMailPara & strMailAssunt & strMailTexto, vbNullString, vbNullString, 5
                
                .Adodc1.Recordset!DataIntAS = Date
                'Registra o evento
                cnn.Execute "insert into LogEventos(Formulario,Numero,Data,Hora,Usuario,Evento,Detalhe) values('frmContratosVisual'," & txtProcesso & _
                            ",'" & DataAtual & "','" & Time & "'" & _
                            ",'" & cNomeUsuario & "', 'Processo encaminhado para inclusão no GPL','" & txtDetalhe & "')"
            Case Is = "Devolver gpl" 'etapa 9 devolução
                strMailPara = "mailto:?"
                strMailAssunt = "subject=Processo nº:-" & txtProcesso & " - Devolvido para correções"
                strMailTexto = "&body=Prezado,%0A%0AO processo supracitado referente a: " & _
                        .Adodc1.Recordset!objeto & ",%0A Foi devolvido para as seguintes correções:%0A" & txtDetalhe & "%0A%0AAtenciosamente,%0A%0A%0A"
                
                
                ShellExecute hwnd, "open", strMailPara & strMailAssunt & strMailTexto, vbNullString, vbNullString, 5
                
                .Adodc1.Recordset!DataEnvioAS = Null
                'Registra o evento
                cnn.Execute "insert into LogEventos(Formulario,Numero,Data,Hora,Usuario,Evento, Detalhe) values('frmContratosVisual'," & txtProcesso & _
                            ",'" & DataAtual & "','" & Time & "'" & _
                            ",'" & cNomeUsuario & "', 'Devolvido pelo Suprimentos para correções', '" & txtDetalhe & "')"
            Case Is = "Incluir GPL" 'etapa 9 envio
                strMailPara = "mailto:?"
                strMailAssunt = "subject=Processo nº:-" & txtProcesso & " - Incluido no GPL"
                strMailTexto = "&body=Prezado,%0A%0AProcesso supracitado incluído no GPL." & _
                                "%0A%0A%0AAtenciosamente,%0A%0A%0A"
                
                ShellExecute hwnd, "open", strMailPara & strMailAssunt & strMailTexto, vbNullString, vbNullString, 5
                
                .Adodc1.Recordset!DataInclusaoGpl = Date
                'Registra o evento
                cnn.Execute "insert into LogEventos(Formulario,Numero,Data,Hora,Usuario,Evento,Detalhe) values('frmContratosVisual'," & txtProcesso & _
                                ",'" & DataAtual & "','" & Time & "'" & _
                                ",'" & cNomeUsuario & "', 'Processo incluido no GPL.','" & txtDetalhe & "')"
            Case Is = "Concluido GPL" 'etapa 10
                strMailPara = "mailto:?"
                strMailAssunt = "subject=Processo nº:-" & txtProcesso & " - Concluído no GPL"
                strMailTexto = "&body=Prezado,%0A%0AProcesso supracitado foi concluído no GPL." & _
                                "%0A%0A%0AAtenciosamente,%0A%0A%0A"
                
                ShellExecute hwnd, "open", strMailPara & strMailAssunt & strMailTexto, vbNullString, vbNullString, 5
                
                .Adodc1.Recordset!DataConclusaoLicitacao = Date
                'Registra o evento
                cnn.Execute "insert into LogEventos(Formulario,Numero,Data,Hora,Usuario,Evento,Detalhe) values('frmContratosVisual'," & txtProcesso & _
                                ",'" & DataAtual & "','" & Time & "'" & _
                                ",'" & cNomeUsuario & "', 'Processo concluido no GPL.','" & txtDetalhe & "')"
            Case Is = "Autoriza Inicio" 'etapa 11
                If MsgBox("A Autorização de Início foi anexada ao processo?", vbYesNo) = vbYes Then
                    rstAnexos.Open "select * from ContratosAnexos where ProcessoAnexo =" & txtProcesso, cnn, adOpenStatic, adLockReadOnly
                    strMailAnexos = ""
                    
                    If rstAnexos.RecordCount > 0 Then
                        strSegueAnexo = "Segue em anexo os documentos."
                        If Not rstAnexos.EOF Then
                            rstAnexos.MoveFirst
                            For i = 1 To rstAnexos.RecordCount Step 1
                                strMailAnexos = strMailAnexos & "&attach=" & rstAnexos!caminhonovo
                                rstAnexos.MoveNext
                            Next
                        End If
                        rstAnexos.Close
                    End If
                    
                
                    strMailPara = "mailto:?"
                    strMailAssunt = "subject=Processo nº:-" & txtProcesso & " - Autorização de Início emitida."
                    strMailTexto = "&body=Prezado,%0A%0ASegue anexa a autorização de início para inclusão no GPL." & _
                                "%0A%0AAtenciosamente,%0A%0A%0A"
                    
                   
                    ShellExecute hwnd, "open", strMailPara & strMailAssunt & strMailTexto & strMailAnexos, vbNullString, vbNullString, 5
                    
                    .Adodc1.Recordset![AUTORIZAÇÃO DE INÍCIO] = Date
                    'Registra o evento
                    cnn.Execute "insert into LogEventos(Formulario,Numero,Data,Hora,Usuario,Evento,Detalhe) values('frmContratosVisual'," & txtProcesso & _
                                    ",'" & DataAtual & "','" & Time & "'" & _
                                    ",'" & cNomeUsuario & "', 'Autorização de inicio emitida.','" & txtDetalhe & "')"
                End If
        End Select
        .Adodc1.Recordset.Update
        Unload Me
    End With

Exit_SemErro:
    Screen.MousePointer = vbDefault
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Form_Load()
On Error GoTo Errado
    
    txtData = Date
    txtProcesso = frmContratosVisual.Adodc1.Recordset!processo
    txtNomeUsuario = cNomeUsuario

    Select Case strContratosEtapa
        Case Is = "Encaminhar para Coordenador" 'etapa 1
            Label2 = "Digite abaixo as observações que deseja encaminhar para a próxima etapa ou deixa em branco."
        Case Is = "Devolver Gestor" 'etapa 2 devolução
            Label2 = "Descreva abaixo as correções a serem realizadas."
            Me.Caption = "Devolução para correções"
        Case Is = "Enviar Gerencia" 'etapa 2 envio
            Label2 = "Digite abaixo as observações que deseja encaminhar para a próxima etapa ou deixa em branco."
        Case Is = "Devolver Coordenador" 'etapa 3 devolução
            Label2 = "Descreva abaixo as correções a serem realizadas."
            Me.Caption = "Devolução para correções"
        Case Is = "Enviar ao PJ" 'etapa 3 envio
            Label2 = "Digite abaixo as observações que deseja encaminhar para a próxima etapa ou deixa em branco."
        Case Is = "Devolvido pela gerencia" 'etapa 5 devolução
            Label2 = "Descreva abaixo as correções a serem realizadas."
            Me.Caption = "Devolução para correções"
        Case Is = "Enviar para a diretoria" 'etapa 5 envio
            Label2 = "Digite abaixo as observações que deseja encaminhar para a próxima etapa ou deixa em branco."
        Case Is = "Devolvido pela diretoria" 'etapa 6 devolução
            Label2 = "Descreva abaixo as correções a serem realizadas."
            Me.Caption = "Devolução para correções"
        Case Is = "Enviar da diretoria" 'etapa 6 envio
            Label2 = "Digite abaixo as observações que deseja encaminhar para a próxima etapa ou deixa em branco."
        Case Is = "Devolvido pelo Suprimentos" 'etapa 7 devolução
            Label2 = "Descreva abaixo as correções a serem realizadas."
            Me.Caption = "Devolução para correções"
        Case Is = "Enviar para suprimentos" 'etapa 7 envio
            Label2 = "Digite abaixo as observações que deseja encaminhar para a próxima etapa ou deixa em branco."
        Case Is = "Devolver Interno AS" 'Etapa 8
            Label2 = "Descreva abaixo as correções a serem realizadas."
            Me.Caption = "Devolução para correções"
        Case Is = "Encaminhar Interno AS" 'Etapa 8
            Label2 = "Digite abaixo as observações que deseja encaminhar para a próxima etapa ou deixa em branco."
        Case Is = "Devolver gpl" 'etapa 9 devolução
            Label2 = "Descreva abaixo as correções a serem realizadas."
            Me.Caption = "Devolução para correções"
        Case Is = "Incluir GPL" 'etapa 9 envio
            Label2 = "Digite abaixo as observações que deseja encaminhar para a próxima etapa ou deixa em branco."
        Case Is = "Concluido GPL" 'etapa 10
            Label2 = "Digite abaixo as observações que deseja encaminhar para a próxima etapa ou deixa em branco."
        Case Is = "Autoriza Inicio" 'etapa 11
            Label2 = "Digite abaixo as observações que deseja encaminhar para a próxima etapa ou deixa em branco."
    End Select

Exit_SemErro:
    Screen.MousePointer = vbDefault
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
