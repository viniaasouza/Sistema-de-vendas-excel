VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} FormEntradaNota 
   Caption         =   "Entrada Automática de Notas (Estoque + Precificação + Despesas)"
   ClientHeight    =   9604.001
   ClientLeft      =   91
   ClientTop       =   406
   ClientWidth     =   12817
   OleObjectBlob   =   "FormEntradaNota.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "FormEntradaNota"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mItems() As String
Private mItemCount As Long
Private mCatIDs() As Long
Private mCatNames() As String
Private mCatPVs() As Double
Private mCatCount As Long
Private mSyncUI As Boolean
Private mArqUnc As String
Private mArqTipo As String

Private Sub UserForm_Initialize()
    On Error Resume Next
    If Trim$(ModSeguranca.vUsuarioAtivo) = "" Then Call ModSeguranca.InicializarSessaoPadrao
    Me.LblOperador.Caption = "Operador: " & ModSeguranca.vNomeOperador
    CarregarCombosEBase
    Dim gemOk As Boolean
    If ModEntradas.VerificarSaudeAPI(gemOk) Then
        If gemOk Then
            Me.LblStatusAPI.Caption = "API Leitura Online (XML + PDF + Fotos IA ativos)"
            Me.LblStatusAPI.ForeColor = &H456B1E
        Else
            Me.LblStatusAPI.Caption = "API Leitura Online (XML/PDF OK | Fotos IA: configure GEMINI_API_KEY)"
            Me.LblStatusAPI.ForeColor = &H953B4
        End If
    Else
        Me.LblStatusAPI.Caption = "API Leitura Offline (192.168.0.10:3007) — confira o servidor"
        Me.LblStatusAPI.ForeColor = &HB9
    End If
End Sub

Private Sub CarregarCombosEBase()
    mSyncUI = True
    Me.CboDestino.Clear
    Me.CboDestino.AddItem "ESTOQUE"
    Me.CboDestino.AddItem "PRECIFICACAO"
    Me.CboDestino.AddItem "IGNORAR"

    Me.CboGrupoDesp.Clear
    Me.CboGrupoDesp.AddItem "4.1 (-) Custo das Mercadorias Vendidas"
    Me.CboGrupoDesp.AddItem "4.2 (-) Custo dos Serviços Prestados"
    Me.CboGrupoDesp.AddItem "6.2 Despesas Administrativas - Aluguel"
    Me.CboGrupoDesp.AddItem "6.2 Despesas Administrativas - Diversas"
    Me.CboGrupoDesp.AddItem "11.1 Serviços de contabilidade"
    Me.CboGrupoDesp.AddItem "11.3 Manutenção da empresa"
    Me.CboGrupoDesp.ListIndex = 0

    Me.CboFormaPgto.Clear
    Me.CboFormaPgto.AddItem "PIX"
    Me.CboFormaPgto.AddItem "Cartão de Crédito"
    Me.CboFormaPgto.AddItem "Boleto"
    Me.CboFormaPgto.AddItem "Cartão de Débito"
    Me.CboFormaPgto.AddItem "Dinheiro"
    Me.CboFormaPgto.ListIndex = 0

    Me.CboStatusPgto.Clear
    Me.CboStatusPgto.AddItem "Paga"
    Me.CboStatusPgto.AddItem "Pendente"
    Me.CboStatusPgto.ListIndex = 0

    Me.TxtParcelas.Text = "1"
    Me.TxtDataEmissao.Text = Format$(Date, "dd/mm/yyyy")
    Me.ChkLancarDespesa.Value = True

    ' Carregar catalogo de produtos
    Dim wsP As Worksheet
    Set wsP = ModProdutosServicos.PlanProdutosServicos()
    Dim ult As Long, r As Long
    ult = wsP.Cells(wsP.Rows.Count, "A").End(xlUp).Row
    mCatCount = 1
    ReDim mCatIDs(0 To ult)
    ReDim mCatNames(0 To ult)
    ReDim mCatPVs(0 To ult)
    mCatIDs(0) = 0
    mCatNames(0) = "[+ CADASTRAR NOVO PRODUTO]"
    mCatPVs(0) = 0#

    Me.CboCatalogo.Clear
    Me.CboCatalogo.AddItem "[+ CADASTRAR NOVO PRODUTO]"

    For r = 2 To ult
        Dim pid As Long
        pid = CLng(val(wsP.Cells(r, "A").Value))
        If pid > 0 And UCase$(Left$(Trim$(wsP.Cells(r, "B").Text), 4)) = "PROD" Then
            mCatIDs(mCatCount) = pid
            mCatNames(mCatCount) = Trim$(wsP.Cells(r, "C").Text)
            mCatPVs(mCatCount) = ModFuncoes.ConverterParaDouble(wsP.Cells(r, "F").Value)
            Me.CboCatalogo.AddItem CStr(pid) & " - " & mCatNames(mCatCount)
            mCatCount = mCatCount + 1
        End If
    Next r
    Me.CboCatalogo.ListIndex = 0
    mItemCount = 0
    mSyncUI = False
End Sub

Private Sub BtEscolherArquivo_Click()
    Dim fd As FileDialog
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        .Title = "Selecionar Nota Fiscal (XML, PDF) ou Foto do Pedido/Cupom"
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Notas e Comprovantes (*.xml;*.pdf;*.jpg;*.jpeg;*.png)", "*.xml;*.pdf;*.jpg;*.jpeg;*.png"
        .Filters.Add "Todos os Arquivos (*.*)", "*.*"
        If .Show = -1 Then
            Me.TxtArquivo.Text = .SelectedItems(1)
            Call BtLerNota_Click
        End If
    End With
End Sub

Private Sub BtLerNota_Click()
    Dim fp As String
    fp = Trim$(Me.TxtArquivo.Text)
    If fp = "" Then
        MsgBox "Selecione primeiro o arquivo XML, PDF ou Foto da nota.", vbExclamation, "Entrada de Notas"
        Exit Sub
    End If

    Me.LblStatusAPI.Caption = "Lendo e arquivando documento no servidor..."
    Me.LblStatusAPI.ForeColor = &H953B4
    DoEvents

    Dim payload As String
    payload = ModEntradas.ChamarApiLerNota(fp)
    If Left$(payload, 4) = "ERR|" Then
        Me.LblStatusAPI.Caption = mid$(payload, 5)
        Me.LblStatusAPI.ForeColor = &HB9
        MsgBox mid$(payload, 5), vbCritical, "Erro na Leitura"
        Exit Sub
    End If

    Dim lines() As String, i As Long
    lines = Split(payload, vbLf)
    mItemCount = 0
    ReDim mItems(0 To 0)

    Dim needKey As Boolean, msgInfo As String
    For i = LBound(lines) To UBound(lines)
        Dim ln As String
        ln = Replace(Trim$(lines(i)), vbCr, "")
        If Left$(ln, 7) = "HEADER|" Then
            Dim h() As String
            h = Split(ln, "|")
            ' HEADER | needs_key | source | forn | cnpj | num_nf | dt | chave | vtot | forma | parc | unc | msg
            If UBound(h) >= 12 Then
                needKey = (h(1) = "1")
                mArqTipo = h(2)
                Me.TxtFornecedor.Text = h(3)
                Me.TxtNumNota.Text = h(5)
                Me.TxtDataEmissao.Text = h(6)
                Me.TxtValorTotal.Text = Replace(h(8), ".", ",")
                SelecionarCombo Me.CboFormaPgto, h(9)
                Me.TxtParcelas.Text = h(10)
                mArqUnc = h(11)
                Me.LblCaminhoSalvo.Caption = "Arquivado: " & mArqUnc
                msgInfo = h(12)
            End If
        ElseIf Left$(ln, 5) = "ITEM|" Then
            ' ITEM | destino | matched_id | matched_name | matched_pv | desc | qtd | cu | sub | cat
            ReDim Preserve mItems(0 To mItemCount)
            mItems(mItemCount) = mid$(ln, 6)
            mItemCount = mItemCount + 1
        End If
    Next i

    AtualizarListaItens
    If mItemCount > 0 Then Me.LstItens.ListIndex = 0

    If ModEntradas.VerificarNotaDuplicada(Me.TxtFornecedor.Text, Me.TxtNumNota.Text) Then
        Me.LblStatusAPI.Caption = "ALERTA: Nota já registrada em ENTRADAS_ESTOQUE!"
        Me.LblStatusAPI.ForeColor = &HB9
        MsgBox "Atenção: já existe uma entrada para " & Me.TxtFornecedor.Text & " NF " & Me.TxtNumNota.Text & _
            " na aba ENTRADAS_ESTOQUE! Confira antes de confirmar.", vbExclamation, "Possível Duplicidade"
    Else
        Me.LblStatusAPI.Caption = msgInfo
        Me.LblStatusAPI.ForeColor = IIf(needKey, &H953B4, &H456B1E)
        If needKey Then
            MsgBox msgInfo, vbInformation, "Nota Arquivada"
        End If
    End If
End Sub

Private Sub SelecionarCombo(ByVal cbo As MSForms.ComboBox, ByVal target As String)
    Dim j As Long
    For j = 0 To cbo.ListCount - 1
        If UCase$(cbo.List(j)) = UCase$(Trim$(target)) Then
            cbo.ListIndex = j
            Exit Sub
        End If
    Next j
End Sub

Private Sub AtualizarListaItens()
    mSyncUI = True
    Me.LstItens.Clear
    Dim i As Long, somaItens As Double
    For i = 0 To mItemCount - 1
        Dim p() As String
        p = Split(mItems(i), "|")
        If UBound(p) >= 8 Then
            Me.LstItens.AddItem p(0)
            Me.LstItens.List(i, 1) = p(4)
            Me.LstItens.List(i, 2) = p(2)
            Me.LstItens.List(i, 3) = p(5)
            Me.LstItens.List(i, 4) = "R$ " & Replace(p(6), ".", ",")
            Me.LstItens.List(i, 5) = "R$ " & Replace(p(7), ".", ",")
            If p(0) <> "IGNORAR" Then
                somaItens = somaItens + ModFuncoes.ConverterParaDouble(p(7))
            End If
        End If
    Next i
    If ModFuncoes.ConverterParaDouble(Me.TxtValorTotal.Text) <= 0 And somaItens > 0 Then
        Me.TxtValorTotal.Text = Format$(somaItens, "0.00")
    End If
    mSyncUI = False
End Sub

Private Sub LstItens_Click()
    If mSyncUI Then Exit Sub
    Dim idx As Long
    idx = Me.LstItens.ListIndex
    If idx < 0 Or idx >= mItemCount Then Exit Sub
    Dim p() As String
    p = Split(mItems(idx), "|")
    If UBound(p) < 8 Then Exit Sub

    mSyncUI = True
    SelecionarCombo Me.CboDestino, p(0)
    Dim mid As Long, j As Long
    mid = CLng(val(p(1)))
    Me.CboCatalogo.ListIndex = 0
    If mid > 0 Then
        For j = 1 To mCatCount - 1
            If mCatIDs(j) = mid Then
                Me.CboCatalogo.ListIndex = j
                Exit For
            End If
        Next j
    End If
    Me.TxtItemDesc.Text = p(4)
    Me.TxtItemQtd.Text = Replace(p(5), ".", ",")
    Me.TxtItemCusto.Text = Replace(p(6), ".", ",")
    mSyncUI = False
End Sub

Private Sub AplicarEdicaoItemAtual()
    If mSyncUI Then Exit Sub
    Dim idx As Long
    idx = Me.LstItens.ListIndex
    If idx < 0 Or idx >= mItemCount Then Exit Sub
    Dim dest As String, cIdx As Long, mid As Long, mName As String, mPV As Double
    Dim dNota As String, qVal As Double, cuVal As Double, subVal As Double
    dest = Trim$(Me.CboDestino.Text)
    If dest = "" Then dest = "ESTOQUE"
    cIdx = Me.CboCatalogo.ListIndex
    If cIdx < 0 Then cIdx = 0
    mid = mCatIDs(cIdx)
    mName = mCatNames(cIdx)
    mPV = mCatPVs(cIdx)
    dNota = Replace(Trim$(Me.TxtItemDesc.Text), "|", "/")
    qVal = ModFuncoes.ConverterParaDouble(Me.TxtItemQtd.Text)
    If qVal <= 0 Then qVal = 1
    cuVal = ModFuncoes.ConverterParaDouble(Me.TxtItemCusto.Text)
    subVal = Round(qVal * cuVal, 2)

    mItems(idx) = dest & "|" & CStr(mid) & "|" & mName & "|" & ModEntradas.NumDot(mPV) & "|" & _
        dNota & "|" & ModEntradas.NumDot3(qVal) & "|" & ModEntradas.NumDot(cuVal) & "|" & _
        ModEntradas.NumDot(subVal) & "|" & IIf(dest = "ESTOQUE", "Home Care", IIf(dest = "IGNORAR", "Despesa Administrativa", "Insumo Clínico"))

    AtualizarListaItens
    mSyncUI = True
    Me.LstItens.ListIndex = idx
    mSyncUI = False
End Sub

Private Sub CboDestino_Change()
    AplicarEdicaoItemAtual
End Sub

Private Sub CboCatalogo_Change()
    AplicarEdicaoItemAtual
End Sub

Private Sub BtSalvarItem_Click()
    Dim idx As Long
    idx = Me.LstItens.ListIndex
    If idx < 0 Or idx >= mItemCount Then
        MsgBox "Selecione um item na lista acima para editar.", vbExclamation, "Editar Item"
        Exit Sub
    End If
    AplicarEdicaoItemAtual
End Sub

Private Sub BtNovoItemManual_Click()
    Dim dNota As String, qVal As Double, cuVal As Double, subVal As Double
    dNota = Replace(Trim$(Me.TxtItemDesc.Text), "|", "/")
    If dNota = "" Then
        MsgBox "Preencha a Descrição do item abaixo antes de clicar em Add Item.", vbExclamation, "Adicionar Item"
        Me.TxtItemDesc.SetFocus
        Exit Sub
    End If
    Dim dest As String, cIdx As Long, mid As Long, mName As String, mPV As Double
    dest = Trim$(Me.CboDestino.Text)
    If dest = "" Then dest = "ESTOQUE"
    cIdx = Me.CboCatalogo.ListIndex
    If cIdx < 0 Then cIdx = 0
    mid = mCatIDs(cIdx)
    mName = mCatNames(cIdx)
    mPV = mCatPVs(cIdx)
    qVal = ModFuncoes.ConverterParaDouble(Me.TxtItemQtd.Text)
    If qVal <= 0 Then qVal = 1
    cuVal = ModFuncoes.ConverterParaDouble(Me.TxtItemCusto.Text)
    subVal = Round(qVal * cuVal, 2)

    ReDim Preserve mItems(0 To mItemCount)
    mItems(mItemCount) = dest & "|" & CStr(mid) & "|" & mName & "|" & ModEntradas.NumDot(mPV) & "|" & _
        dNota & "|" & ModEntradas.NumDot3(qVal) & "|" & ModEntradas.NumDot(cuVal) & "|" & _
        ModEntradas.NumDot(subVal) & "|" & IIf(dest = "ESTOQUE", "Home Care", "Insumo Clínico")
    mItemCount = mItemCount + 1
    AtualizarListaItens
    Me.LstItens.ListIndex = mItemCount - 1
End Sub

Private Sub BtConfirmar_Click()
    AplicarEdicaoItemAtual
    If mItemCount = 0 Then
        MsgBox "Não há itens na lista para lançar. Leia uma nota ou adicione ao menos um item manualmente.", vbExclamation, "Entrada de Notas"
        Exit Sub
    End If
    Dim forn As String
    forn = Trim$(Me.TxtFornecedor.Text)
    If forn = "" Then forn = "Fornecedor Diversos"

    If ModEntradas.VerificarNotaDuplicada(forn, Me.TxtNumNota.Text) Then
        If MsgBox("Esta nota (" & forn & " NF " & Me.TxtNumNota.Text & ") já consta em ENTRADAS_ESTOQUE. Deseja gravar mesmo assim?", vbQuestion + vbYesNo, "Confirmar Duplicidade") <> vbYes Then
            Exit Sub
        End If
    End If

    Dim allLines As String, i As Long
    allLines = ""
    For i = 0 To mItemCount - 1
        allLines = allLines & mItems(i) & vbLf
    Next i

    Dim vTot As Double, nParc As Long
    vTot = ModFuncoes.ConverterParaDouble(Me.TxtValorTotal.Text)
    nParc = CLng(val(Me.TxtParcelas.Text))
    If nParc < 1 Then nParc = 1

    Dim resMsg As String
    On Error GoTo TrataConf
    Call ModEntradas.ConfirmarEntradaCompleta( _
        forn, Trim$(Me.TxtNumNota.Text), Trim$(Me.TxtDataEmissao.Text), _
        IIf(mArqTipo <> "", mArqTipo, "manual"), mArqUnc, vTot, allLines, _
        CBool(Me.ChkLancarDespesa.Value), Me.CboGrupoDesp.Text, _
        Me.CboFormaPgto.Text, nParc, Me.CboStatusPgto.Text, resMsg)

    MsgBox resMsg, vbInformation, "Entrada Concluída"
    Unload Me
    Exit Sub
TrataConf:
    MsgBox "Erro ao confirmar entrada: " & Err.Description, vbCritical, "Entrada de Notas"
End Sub

Private Sub BtAbrirPasta_Click()
    Call ModEntradas.AbrirPastaNotasEntrada
End Sub

Private Sub BtVerHistorico_Click()
    Unload Me
    Call ModEntradas.IrParaHistoricoEntradas
End Sub

Private Sub BtFechar_Click()
    Unload Me
End Sub


