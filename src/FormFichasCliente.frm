VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} FormFichasCliente 
   Caption         =   "Prontuário, Anamneses & Termos do Cliente (TCLE)"
   ClientHeight    =   8904.001
   ClientLeft      =   91
   ClientTop       =   406
   ClientWidth     =   11620
   OleObjectBlob   =   "FormFichasCliente.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "FormFichasCliente"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private bBloqEventos As Boolean
Private mPastaUltimoKit As String
Private mIdVendaAtual As Long
Private mIdCliAtual As Long
Private mServicosAtual As String
Private mPendenciasAtual As String

Private Sub UserForm_Initialize()
    bBloqEventos = True
    Me.Caption = "Prontuário, Anamneses & Termos do Cliente (TCLE)"
    Me.BackColor = &HEFF4F7 ' RGB(247, 244, 239) Cream

    On Error Resume Next
    Call ModRelatorios.CarregarLogoEmImage(Me.ImgLogo)
    On Error GoTo 0

    If Trim(ModSeguranca.vUsuarioAtivo) = "" Then Call ModSeguranca.InicializarSessaoPadrao
    Me.LblOperador.Caption = "Operador: " & ModSeguranca.vNomeOperador

    Call CarregarCatalogoNaLista
    Call CarregarComboVendas
    Call CarregarComboClientes("")

    bBloqEventos = False

    If ModFichas.gFichasInitVenda > 0 Then
        Me.OptPorVenda.Value = True
        Call SelecionarVendaNoCombo(ModFichas.gFichasInitVenda)
    ElseIf ModFichas.gFichasInitCliente > 0 Then
        Me.OptPorCliente.Value = True
        Call SelecionarClienteNoCombo(ModFichas.gFichasInitCliente)
    ElseIf Me.CboVendas.ListCount > 0 Then
        Me.OptPorVenda.Value = True
        Me.CboVendas.ListIndex = 0
    Else
        Me.OptPorCliente.Value = True
    End If
    Call AtualizarEstadoModo
End Sub

Private Sub CarregarCatalogoNaLista()
    Dim col As Collection, itm As Variant
    Set col = ModFichas.ListarCatalogoDocumentos()
    Me.LstDocs.Clear
    For Each itm In col
        If CStr(itm) = "00_CHECKLIST_CAPA" Then
            Me.LstDocs.AddItem "00_CHECKLIST_CAPA  (Capa Resumo + Checklist do Prontuário)"
        Else
            Me.LstDocs.AddItem CStr(itm)
        End If
    Next itm
End Sub

Private Function ExtrairNomeDocItem(ByVal textoItem As String) As String
    If Left$(textoItem, 17) = "00_CHECKLIST_CAPA" Then
        ExtrairNomeDocItem = "00_CHECKLIST_CAPA"
    Else
        ExtrairNomeDocItem = Trim(textoItem)
    End If
End Function

Private Sub CarregarComboVendas()
    Me.CboVendas.Clear
    Dim wsV As Worksheet, ultV As Long, r As Long, cnt As Long
    Set wsV = ThisWorkbook.Sheets("VENDAS")
    ultV = wsV.Cells(wsV.Rows.Count, "A").End(xlUp).Row
    cnt = 0
    For r = ultV To 2 Step -1
        Dim idV As Long, stV As String, dtTxt As String, nomC As String
        idV = val(wsV.Cells(r, "A").Value)
        stV = UCase(Trim(wsV.Cells(r, "L").Text))
        If idV > 0 And stV <> "CANCELADA" Then
            dtTxt = Format(wsV.Cells(r, "B").Value, "dd/mm/yyyy")
            nomC = Trim(wsV.Cells(r, "D").Text)
            Me.CboVendas.AddItem "#" & Format(idV, "0000") & " | " & dtTxt & " | " & nomC
            cnt = cnt + 1
            If cnt >= 80 Then Exit For
        End If
    Next r
End Sub

Private Sub CarregarComboClientes(ByVal filtro As String)
    Me.CboClientes.Clear
    Dim wsC As Worksheet, ultC As Long, r As Long, fU As String
    Set wsC = ThisWorkbook.Sheets("CLIENTES")
    ultC = wsC.Cells(wsC.Rows.Count, "A").End(xlUp).Row
    fU = UCase(Trim(filtro))
    For r = 2 To ultC
        Dim idC As Long, nomC As String, cpfC As String
        idC = val(wsC.Cells(r, "A").Value)
        nomC = Trim(wsC.Cells(r, "B").Text)
        cpfC = Trim(wsC.Cells(r, "C").Text)
        If idC > 0 And nomC <> "" Then
            If fU = "" Or InStr(1, nomC, fU, vbTextCompare) > 0 Or InStr(1, cpfC, fU, vbTextCompare) > 0 Then
                Me.CboClientes.AddItem Format(idC, "000") & " | " & nomC & IIf(cpfC <> "", " (" & cpfC & ")", " (SEM CPF)")
            End If
        End If
    Next r
    If Me.CboClientes.ListCount > 0 Then Me.CboClientes.ListIndex = 0
End Sub

Private Sub SelecionarVendaNoCombo(ByVal idVenda As Long)
    Dim alvo As String, i As Long
    alvo = "#" & Format(idVenda, "0000") & " |"
    For i = 0 To Me.CboVendas.ListCount - 1
        If Left$(Me.CboVendas.List(i), Len(alvo)) = alvo Then
            Me.CboVendas.ListIndex = i
            Exit Sub
        End If
    Next i
End Sub

Private Sub SelecionarClienteNoCombo(ByVal idCli As Long)
    Dim alvo As String, i As Long
    alvo = Format(idCli, "000") & " |"
    For i = 0 To Me.CboClientes.ListCount - 1
        If Left$(Me.CboClientes.List(i), Len(alvo)) = alvo Then
            Me.CboClientes.ListIndex = i
            Exit Sub
        End If
    Next i
End Sub

Private Sub OptPorVenda_Click()
    If Not bBloqEventos Then Call AtualizarEstadoModo
End Sub

Private Sub OptPorCliente_Click()
    If Not bBloqEventos Then Call AtualizarEstadoModo
End Sub

Private Sub TxtBuscaCli_Change()
    If bBloqEventos Then Exit Sub
    Call CarregarComboClientes(Me.TxtBuscaCli.Text)
    If Me.OptPorCliente.Value Then Call AplicarSelecaoCliente
End Sub

Private Sub CboVendas_Change()
    If Not bBloqEventos And Me.OptPorVenda.Value Then Call AplicarSelecaoVenda
End Sub

Private Sub CboClientes_Change()
    If Not bBloqEventos And Me.OptPorCliente.Value Then Call AplicarSelecaoCliente
End Sub

Private Sub AtualizarEstadoModo()
    Dim porVenda As Boolean
    porVenda = Me.OptPorVenda.Value
    Me.CboVendas.Enabled = porVenda
    Me.TxtBuscaCli.Enabled = Not porVenda
    Me.CboClientes.Enabled = Not porVenda
    If porVenda Then
        Call AplicarSelecaoVenda
    Else
        Call AplicarSelecaoCliente
    End If
End Sub

Private Sub LimparSelecaoLista()
    Dim i As Long
    For i = 0 To Me.LstDocs.ListCount - 1
        Me.LstDocs.Selected(i) = False
    Next i
End Sub

Private Sub AplicarSelecaoVenda()
    mIdVendaAtual = 0: mIdCliAtual = 0: mServicosAtual = "": mPendenciasAtual = ""
    If Me.CboVendas.ListIndex < 0 Then Exit Sub

    Dim txt As String, idV As Long
    txt = Me.CboVendas.Text
    idV = val(mid$(txt, 2, 4))
    If idV <= 0 Then Exit Sub
    mIdVendaAtual = idV

    Dim wsV As Worksheet, linV As Range
    Set wsV = ThisWorkbook.Sheets("VENDAS")
    Set linV = wsV.Range("A:A").Find(What:=idV, LookIn:=xlValues, LookAt:=xlWhole)
    If linV Is Nothing Then Exit Sub

    mIdCliAtual = val(linV.Offset(0, 2).Value)
    Dim dictSel As Object
    Call ModFichas.MapearDocumentosDaVenda(idV, dictSel, mServicosAtual, mPendenciasAtual)

    Call LimparSelecaoLista
    Dim i As Long, nm As String
    For i = 0 To Me.LstDocs.ListCount - 1
        nm = ExtrairNomeDocItem(Me.LstDocs.List(i))
        If dictSel.Exists(nm) Then Me.LstDocs.Selected(i) = True
    Next i
    Call AtualizarResumoVisual
End Sub

Private Sub AplicarSelecaoCliente()
    mIdVendaAtual = 0: mIdCliAtual = 0: mServicosAtual = "Avaliação Diagnóstica (2h) / Pré-Atendimento": mPendenciasAtual = ""
    If Me.CboClientes.ListIndex < 0 Then
        Call AtualizarResumoVisual
        Exit Sub
    End If
    mIdCliAtual = val(Left$(Me.CboClientes.Text, InStr(Me.CboClientes.Text, "|") - 1))

    Call LimparSelecaoLista
    Dim i As Long, nm As String
    For i = 0 To Me.LstDocs.ListCount - 1
        nm = ExtrairNomeDocItem(Me.LstDocs.List(i))
        If nm = "00_CHECKLIST_CAPA" Or nm = "FICHA DE ANAMNESE FACIAL.pdf" Or _
           nm = "09_Ficha_Avaliacao_e_Indicacao_Dra_Rozi.docx" Or nm = "Termo de uso de imagem.pdf" Then
            Me.LstDocs.Selected(i) = True
        End If
    Next i
    Call AtualizarResumoVisual
End Sub

Private Sub AtualizarResumoVisual()
    If mIdCliAtual <= 0 Then
        Me.LblResumoCli.Caption = "Selecione uma venda ou cliente acima."
        Me.LblAlertaTCLE.Caption = ""
        Exit Sub
    End If

    Dim wsC As Worksheet, r As Long, ultC As Long, nom As String, cpf As String, tel As String, rg As String
    Set wsC = ThisWorkbook.Sheets("CLIENTES")
    ultC = wsC.Cells(wsC.Rows.Count, "A").End(xlUp).Row
    For r = 2 To ultC
        If val(wsC.Cells(r, "A").Value) = mIdCliAtual Then
            nom = Trim(wsC.Cells(r, "B").Text)
            cpf = Trim(wsC.Cells(r, "C").Text)
            tel = Trim(wsC.Cells(r, "D").Text)
            rg = Trim(wsC.Cells(r, "J").Text)
            Exit For
        End If
    Next r

    Me.LblResumoCli.Caption = "Paciente: " & nom & "  |  CPF: " & IIf(cpf <> "", cpf, "(FALTANDO!)") & _
                              "  |  RG: " & IIf(rg <> "", rg, "(não inf.)") & "  |  Tel: " & IIf(tel <> "", tel, "-") & vbCrLf & _
                              "Atendimento: " & IIf(mServicosAtual <> "", mServicosAtual, "Somente Produtos / Geral")

    Dim alertas As String
    alertas = ""
    If cpf = "" Then alertas = "[!] Cadastro sem CPF — solicitar documento na recepção."
    If mPendenciasAtual <> "" Then
        If alertas <> "" Then alertas = alertas & vbCrLf
        alertas = alertas & "[!] Sem TCLE aprovado ainda na pasta para: " & mPendenciasAtual
    End If
    Me.LblAlertaTCLE.Caption = alertas
End Sub

Private Sub BtSelPadrao_Click()
    If Me.OptPorVenda.Value Then Call AplicarSelecaoVenda Else Call AplicarSelecaoCliente
End Sub

Private Sub BtLimpar_Click()
    Call LimparSelecaoLista
End Sub

Private Sub BtGerarKit_Click()
    If mIdCliAtual <= 0 Then
        MsgBox "Selecione uma venda ou cliente antes de gerar o Kit.", vbExclamation, "Fichas e TCLEs"
        Exit Sub
    End If

    Dim colSel As New Collection, i As Long
    For i = 0 To Me.LstDocs.ListCount - 1
        If Me.LstDocs.Selected(i) Then
            colSel.Add ExtrairNomeDocItem(Me.LstDocs.List(i))
        End If
    Next i

    If colSel.Count = 0 Then
        MsgBox "Marque pelo menos 1 ficha ou termo na lista.", vbExclamation, "Nada Selecionado"
        Exit Sub
    End If

    Application.StatusBar = "Gerando Kit de Prontuário e PDFs do cliente... Aguarde..."
    Me.MousePointer = fmMousePointerHourGlass
    DoEvents

    Dim pastaGerada As String
    pastaGerada = ModFichas.GerarKitDocumentos(mIdVendaAtual, mIdCliAtual, colSel, mServicosAtual, mPendenciasAtual, False)

    Me.MousePointer = fmMousePointerDefault
    Application.StatusBar = False

    If pastaGerada <> "" Then
        mPastaUltimoKit = pastaGerada
        Me.BtAbrirPasta.Enabled = True
        MsgBox "Kit de Fichas & Termos gerado com sucesso!" & vbCrLf & vbCrLf & _
               "Documentos gerados: " & colSel.Count & vbCrLf & _
               "Pasta do prontuário: " & pastaGerada & vbCrLf & vbCrLf & _
               "Registrado em CONTROLE_FICHAS como [Pendente Assinatura].", vbInformation, "Kit Pronto para Impressão"
    End If
End Sub

Private Sub BtAbrirPasta_Click()
    Dim alvo As String
    alvo = mPastaUltimoKit
    If alvo = "" Then alvo = ModFichas.ObterPastaFichasClientes()
    On Error Resume Next
    Shell "explorer.exe """ & alvo & """", vbNormalFocus
    On Error GoTo 0
End Sub

Private Sub BtMarcarAssinado_Click()
    If mIdCliAtual <= 0 Then Exit Sub
    If ModFichas.MarcarUltimoKitAssinado(mIdCliAtual, mIdVendaAtual) Then
        MsgBox "Último kit deste paciente marcado como [Assinado / Arquivado] em CONTROLE_FICHAS!", vbInformation, "Prontuário Confirmado"
    Else
        MsgBox "Ainda não há registro em CONTROLE_FICHAS para este paciente/venda. Gere o Kit primeiro.", vbExclamation, "Sem Registro"
    End If
End Sub

Private Sub BtControleAba_Click()
    If Not ModSeguranca.EhAdmin() Then
        If Not ModSeguranca.VerificarAutorizacaoAdmin("Visualizar Aba CONTROLE_FICHAS") Then Exit Sub
    End If
    Dim wsC As Worksheet
    Set wsC = ModFichas.PlanControleFichas()
    If Not wsC Is Nothing Then
        wsC.Visible = -1
        wsC.Activate
        Unload Me
    End If
End Sub

Private Sub BtFechar_Click()
    Unload Me
End Sub


