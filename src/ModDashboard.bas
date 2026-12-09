Attribute VB_Name = "ModDashboard"
Option Explicit
Option Compare Text

' =============================================================
' MOTOR DE DASHBOARD INTERATIVO, KPIS & GRÁFICOS (MULTI-PAGTO + NF-e)
' =============================================================

Public gFiltroPeriodo As String
Public gFiltroOperador As String
Public gFiltroFormaPgto As String
Public gFiltroMes As Long
Public gFiltroAno As Long

Private Function PlanVendas() As Worksheet
    Set PlanVendas = ThisWorkbook.Sheets("VENDAS")
End Function

Private Function PlanItens() As Worksheet
    Set PlanItens = ThisWorkbook.Sheets("ITENS_VENDA")
End Function

Private Function PlanPagamentos() As Worksheet
    On Error Resume Next
    Set PlanPagamentos = ThisWorkbook.Sheets("PAGAMENTOS_VENDA")
    On Error GoTo 0
End Function

Private Function PlanInicio() As Worksheet
    Set PlanInicio = ThisWorkbook.Sheets("INÍCIO")
End Function

Private Function PlanUsuarios() As Worksheet
    Set PlanUsuarios = ThisWorkbook.Sheets("USUARIOS")
End Function

Public Function RemoverAcentos(ByVal texto As String) As String
    Dim comAcento As String, semAcento As String, i As Long
    comAcento = "ÁÀÃÂÄÉÈÊËÍÌÎÏÓÒÕÔÖÚÙÛÜÇÑáàãâäéèêëíìîïóòõôöúùûüçñ"
    semAcento = "AAAAAEEEEIIIIOOOOOUUUUCNaaaaaeeeeiiiiooooouuuucn"
    For i = 1 To Len(comAcento)
        texto = Replace(texto, mid(comAcento, i, 1), mid(semAcento, i, 1))
    Next i
    RemoverAcentos = texto
End Function

Private Sub SomarNaFormaNormalizada(ByVal dictFormas As Object, ByVal fp As String, ByVal valor As Double)
    If InStr(1, fp, "crédito", vbTextCompare) > 0 Or InStr(1, fp, "credito", vbTextCompare) > 0 Then
        dictFormas("Cartão de Crédito") = dictFormas("Cartão de Crédito") + valor
    ElseIf InStr(1, fp, "débito", vbTextCompare) > 0 Or InStr(1, fp, "debito", vbTextCompare) > 0 Then
        dictFormas("Cartão de Débito") = dictFormas("Cartão de Débito") + valor
    ElseIf InStr(1, fp, "pix", vbTextCompare) > 0 Then
        dictFormas("PIX") = dictFormas("PIX") + valor
    ElseIf InStr(1, fp, "dinheiro", vbTextCompare) > 0 Then
        dictFormas("Dinheiro") = dictFormas("Dinheiro") + valor
    ElseIf InStr(1, fp, "boleto", vbTextCompare) > 0 Then
        dictFormas("Boleto Bancário") = dictFormas("Boleto Bancário") + valor
    End If
End Sub

Public Sub FiltrarDashboardGeral()
    gFiltroPeriodo = "GERAL"
    gFiltroOperador = "TODOS"
    gFiltroFormaPgto = "TODAS"
    Call AtualizarDashboard
End Sub

Public Sub FiltrarDashboardHoje()
    gFiltroPeriodo = "HOJE"
    Call AtualizarDashboard
End Sub

Public Function NomeMesPT(ByVal m As Long) As String
    Select Case m
        Case 1: NomeMesPT = "Janeiro"
        Case 2: NomeMesPT = "Fevereiro"
        Case 3: NomeMesPT = "Março"
        Case 4: NomeMesPT = "Abril"
        Case 5: NomeMesPT = "Maio"
        Case 6: NomeMesPT = "Junho"
        Case 7: NomeMesPT = "Julho"
        Case 8: NomeMesPT = "Agosto"
        Case 9: NomeMesPT = "Setembro"
        Case 10: NomeMesPT = "Outubro"
        Case 11: NomeMesPT = "Novembro"
        Case 12: NomeMesPT = "Dezembro"
        Case Else: NomeMesPT = CStr(m)
    End Select
End Function

Public Sub AbrirSeletorMes()
    On Error Resume Next
    FormFiltroMes.Show
    On Error GoTo 0
End Sub

Public Sub AplicarFiltroMesEspecifico(ByVal mes As Long, ByVal ano As Long)
    gFiltroMes = mes
    gFiltroAno = ano
    gFiltroPeriodo = "MES_ESPECIFICO"
    Call AtualizarDashboard
End Sub

Public Sub FiltrarDashboardEsteMes()
    gFiltroMes = Month(Date)
    gFiltroAno = Year(Date)
    gFiltroPeriodo = "ESTE_MES"
    Call AtualizarDashboard
End Sub

Public Sub FiltrarDashboardMesAnterior()
    Dim dtAnt As Date
    dtAnt = DateAdd("m", -1, Date)
    gFiltroMes = Month(dtAnt)
    gFiltroAno = Year(dtAnt)
    gFiltroPeriodo = "MES_ESPECIFICO"
    Call AtualizarDashboard
End Sub

Public Sub FiltrarDashboardOperador()
    On Error Resume Next
    FormFiltroOperador.Show
    On Error GoTo 0
End Sub

Public Sub DefinirFiltroOperador(ByVal nomeOp As String)
    gFiltroOperador = nomeOp
    Call AtualizarDashboard
End Sub

Public Sub LimparFiltrosDashboard()
    gFiltroPeriodo = "GERAL"
    gFiltroOperador = "TODOS"
    gFiltroFormaPgto = "TODAS"
    Call AtualizarDashboard
End Sub

Public Sub AtualizarDashboard()
    On Error GoTo TrataErro
    
    If Trim(gFiltroPeriodo) = "" Then gFiltroPeriodo = "GERAL"
    If Trim(gFiltroOperador) = "" Then gFiltroOperador = "TODOS"
    If Trim(gFiltroFormaPgto) = "" Then gFiltroFormaPgto = "TODAS"
    
    Dim wsIni As Worksheet
    Set wsIni = PlanInicio()
    
    Dim wsV As Worksheet, wsI As Worksheet, wsPag As Worksheet
    Set wsV = PlanVendas()
    Set wsI = PlanItens()
    Set wsPag = PlanPagamentos()
    
    Dim ultV As Long, ultI As Long, r As Long
    ultV = wsV.Cells(wsV.Rows.Count, "A").End(xlUp).Row
    ultI = wsI.Cells(wsI.Rows.Count, "A").End(xlUp).Row
    
    Dim totVendasConcluidas As Long
    Dim totFaturamentoLiq As Double
    Dim totValorReceber As Double
    Dim totItensVendidos As Long
    Dim ticketMedio As Double
    Dim totSemNFe As Double, totComNFe As Double, totTaxasRS As Double
    
    totVendasConcluidas = 0
    totFaturamentoLiq = 0
    totValorReceber = 0
    totItensVendidos = 0
    totSemNFe = 0
    totComNFe = 0
    totTaxasRS = 0
    
    Dim vendasConcluidasIDs As Object, vendasComSplit As Object
    Set vendasConcluidasIDs = CreateObject("Scripting.Dictionary")
    Set vendasComSplit = CreateObject("Scripting.Dictionary")
    
    Dim clientesTotais As Object, clientesQtd As Object
    Set clientesTotais = CreateObject("Scripting.Dictionary")
    Set clientesQtd = CreateObject("Scripting.Dictionary")
    
    Dim faturasPorForma As Object
    Set faturasPorForma = CreateObject("Scripting.Dictionary")
    faturasPorForma("Dinheiro") = 0#
    faturasPorForma("PIX") = 0#
    faturasPorForma("Cartão de Crédito") = 0#
    faturasPorForma("Cartão de Débito") = 0#
    faturasPorForma("Boleto Bancário") = 0#
    
    Dim dtHoje As Date
    dtHoje = Date
    
    If ultV >= 2 Then
        For r = 2 To ultV
            Dim idV As Long, st As String, dtV As Date, opV As String, fp As String
            Dim vLiq As Double, vRec As Double, cliNome As String
            
            idV = val(wsV.Cells(r, "A").Value)
            st = UCase(Trim(wsV.Cells(r, "I").Text))
            
            If st = "CONCLUÍDA" Or st = "CONCLUIDA" Or InStr(st, "CONCLU") > 0 Then
                Dim passaPeriodo As Boolean
                passaPeriodo = True
                
                If IsDate(wsV.Cells(r, "B").Value) Then
                    dtV = CDate(wsV.Cells(r, "B").Value)
                    Select Case UCase(Trim(gFiltroPeriodo))
                        Case "HOJE"
                            If Int(dtV) <> dtHoje Then passaPeriodo = False
                        Case "ESTE_MES"
                            If Month(dtV) <> Month(dtHoje) Or Year(dtV) <> Year(dtHoje) Then passaPeriodo = False
                        Case "MES_ANTERIOR"
                            Dim dtAnt As Date
                            dtAnt = DateAdd("m", -1, dtHoje)
                            If Month(dtV) <> Month(dtAnt) Or Year(dtV) <> Year(dtAnt) Then passaPeriodo = False
                        Case "MES_ESPECIFICO"
                            If Month(dtV) <> gFiltroMes Or Year(dtV) <> gFiltroAno Then passaPeriodo = False
                    End Select
                ElseIf UCase(Trim(gFiltroPeriodo)) <> "GERAL" Then
                    passaPeriodo = False
                End If
                
                Dim passaOperador As Boolean
                passaOperador = True
                opV = Trim(wsV.Cells(r, "M").Text)
                If UCase(Trim(gFiltroOperador)) <> "TODOS" And Trim(gFiltroOperador) <> "" Then
                    Dim opVLimpo As String, filtroOpLimpo As String
                    opVLimpo = LCase(RemoverAcentos(opV))
                    filtroOpLimpo = LCase(RemoverAcentos(Trim(gFiltroOperador)))
                    If InStr(1, opVLimpo, filtroOpLimpo) = 0 Then passaOperador = False
                End If
                
                Dim passaForma As Boolean
                passaForma = True
                fp = Trim(wsV.Cells(r, "H").Text)
                If UCase(Trim(gFiltroFormaPgto)) <> "TODAS" And Trim(gFiltroFormaPgto) <> "" Then
                    If InStr(1, fp, gFiltroFormaPgto, vbTextCompare) = 0 Then passaForma = False
                End If
                
                If passaPeriodo And passaOperador And passaForma Then
                    vLiq = ModFuncoes.ConverterParaDouble(wsV.Cells(r, "G").Value)
                    vRec = ModFuncoes.ConverterParaDouble(wsV.Cells(r, "L").Value)
                    If vRec <= 0 And vLiq > 0 Then vRec = vLiq
                    cliNome = Trim(wsV.Cells(r, "D").Text)
                    
                    totVendasConcluidas = totVendasConcluidas + 1
                    totFaturamentoLiq = totFaturamentoLiq + vLiq
                    totValorReceber = totValorReceber + vRec
                    vendasConcluidasIDs(idV) = r
                    
                    If cliNome <> "" Then
                        clientesTotais(cliNome) = clientesTotais(cliNome) + vLiq
                        clientesQtd(cliNome) = clientesQtd(cliNome) + 1
                    End If
                End If
            End If
        Next r
    End If
    
    ' Segmentação Exata de Pagamentos, Taxas e NF-e via PAGAMENTOS_VENDA (com fallback p/ VENDAS)
    If Not wsPag Is Nothing Then
        Dim ultPag As Long
        ultPag = wsPag.Cells(wsPag.Rows.Count, "A").End(xlUp).Row
        For r = 2 To ultPag
            Dim idVPag As Long
            idVPag = val(wsPag.Cells(r, "B").Value)
            If vendasConcluidasIDs.Exists(idVPag) Then
                Dim pForma As String, pValor As Double, pTaxaRS As Double, pNFe As String
                pForma = Trim(wsPag.Cells(r, "C").Text)
                pValor = ModFuncoes.ConverterParaDouble(wsPag.Cells(r, "D").Value)
                pTaxaRS = ModFuncoes.ConverterParaDouble(wsPag.Cells(r, "G").Value)
                pNFe = UCase(Trim(wsPag.Cells(r, "I").Text))
                
                vendasComSplit(idVPag) = True
                Call SomarNaFormaNormalizada(faturasPorForma, pForma, pValor)
                totTaxasRS = totTaxasRS + pTaxaRS
                
                If pNFe = "SIM" Then
                    totComNFe = totComNFe + pValor
                Else
                    totSemNFe = totSemNFe + pValor
                End If
            End If
        Next r
    End If
    
    ' Fallback caso alguma venda antiga ainda não possua registro em PAGAMENTOS_VENDA
    Dim kId As Variant
    For Each kId In vendasConcluidasIDs.Keys
        If Not vendasComSplit.Exists(kId) Then
            Dim rVFallback As Long
            rVFallback = CLng(vendasConcluidasIDs(kId))
            Dim fpF As String, vLiqF As Double, vRecF As Double, taxaF As Double
            fpF = Trim(wsV.Cells(rVFallback, "H").Text)
            vLiqF = ModFuncoes.ConverterParaDouble(wsV.Cells(rVFallback, "G").Value)
            vRecF = ModFuncoes.ConverterParaDouble(wsV.Cells(rVFallback, "L").Value)
            If vRecF <= 0 And vLiqF > 0 Then vRecF = vLiqF
            taxaF = vLiqF - vRecF
            If taxaF < 0 Then taxaF = 0#
            
            Call SomarNaFormaNormalizada(faturasPorForma, fpF, vLiqF)
            totTaxasRS = totTaxasRS + taxaF
            If InStr(1, fpF, "PIX", vbTextCompare) > 0 Or InStr(1, fpF, "Dinheiro", vbTextCompare) > 0 Then
                totSemNFe = totSemNFe + vLiqF
            Else
                totComNFe = totComNFe + vLiqF
            End If
        End If
    Next kId
    
    Dim produtosTotais As Object, produtosQtd As Object
    Set produtosTotais = CreateObject("Scripting.Dictionary")
    Set produtosQtd = CreateObject("Scripting.Dictionary")
    
    If ultI >= 2 Then
        For r = 2 To ultI
            Dim idVendaItem As Long
            idVendaItem = val(wsI.Cells(r, "B").Value)
            
            If vendasConcluidasIDs.Exists(idVendaItem) Then
                Dim qtdItem As Long, subTotItem As Double, prodNome As String
                qtdItem = val(wsI.Cells(r, "F").Value)
                subTotItem = ModFuncoes.ConverterParaDouble(wsI.Cells(r, "G").Value)
                prodNome = Trim(wsI.Cells(r, "D").Text)
                
                totItensVendidos = totItensVendidos + qtdItem
                
                If prodNome <> "" Then
                    produtosQtd(prodNome) = produtosQtd(prodNome) + qtdItem
                    produtosTotais(prodNome) = produtosTotais(prodNome) + subTotItem
                End If
            End If
        Next r
    End If
    
    If totVendasConcluidas > 0 Then
        ticketMedio = totFaturamentoLiq / totVendasConcluidas
    Else
        ticketMedio = 0
    End If
    
    Dim descFiltro As String
    Select Case UCase(Trim(gFiltroPeriodo))
        Case "HOJE": descFiltro = "Hoje (" & Format(Date, "dd/mm/yyyy") & ")"
        Case "ESTE_MES": descFiltro = NomeMesPT(Month(Date)) & "/" & CStr(Year(Date)) & " (Este Mês)"
        Case "MES_ANTERIOR": descFiltro = NomeMesPT(Month(DateAdd("m", -1, Date))) & "/" & CStr(Year(DateAdd("m", -1, Date))) & " (Mês Anterior)"
        Case "MES_ESPECIFICO": descFiltro = NomeMesPT(gFiltroMes) & "/" & CStr(gFiltroAno)
        Case Else: descFiltro = "Todo o Período"
    End Select
    
    wsIni.Range("B10").Value = "FILTRO ATIVO: Período: [ " & descFiltro & " ]  |  Operador: [ " & gFiltroOperador & " ]  |  Pedidos no Filtro: [ " & totVendasConcluidas & " pedidos ]"
    
    wsIni.Range("B12").Value = totFaturamentoLiq
    wsIni.Range("B12").NumberFormat = "R$ #,##0.00"
    
    wsIni.Range("D12").Value = totVendasConcluidas & " ped. (" & totItensVendidos & " itens)"
    
    wsIni.Range("G12").Value = ticketMedio
    wsIni.Range("G12").NumberFormat = "R$ #,##0.00"
    
    wsIni.Range("I12").Value = totValorReceber
    wsIni.Range("I12").NumberFormat = "R$ #,##0.00"
    
    ' TOP 5 Clientes
    Dim k As Long
    For k = 17 To 21
        wsIni.Range("B" & k).Value = (k - 16) & "º"
        wsIni.Range("C" & k).Value = "-"
        wsIni.Range("D" & k).Value = 0
        wsIni.Range("E" & k).Value = 0
        wsIni.Range("E" & k).NumberFormat = "R$ #,##0.00"
    Next k
    
    Dim numCli As Long, idx As Long
    numCli = clientesTotais.Count
    
    If numCli > 0 Then
        Dim cliArr() As String, valCliArr() As Double, qtdCliArr() As Long
        ReDim cliArr(1 To numCli)
        ReDim valCliArr(1 To numCli)
        ReDim qtdCliArr(1 To numCli)
        
        idx = 1
        Dim kCli As Variant
        For Each kCli In clientesTotais.Keys
            cliArr(idx) = CStr(kCli)
            valCliArr(idx) = CDbl(clientesTotais(kCli))
            qtdCliArr(idx) = CLng(clientesQtd(kCli))
            idx = idx + 1
        Next kCli
        
        Dim a As Long, b As Long, tmpC As String, tmpV As Double, tmpQ As Long
        For a = 1 To numCli - 1
            For b = a + 1 To numCli
                If valCliArr(b) > valCliArr(a) Then
                    tmpV = valCliArr(a): valCliArr(a) = valCliArr(b): valCliArr(b) = tmpV
                    tmpC = cliArr(a): cliArr(a) = cliArr(b): cliArr(b) = tmpC
                    tmpQ = qtdCliArr(a): qtdCliArr(a) = qtdCliArr(b): qtdCliArr(b) = tmpQ
                End If
            Next b
        Next a
        
        Dim limiteCli As Long
        limiteCli = IIf(numCli > 5, 5, numCli)
        For a = 1 To limiteCli
            Dim linDestCli As Long
            linDestCli = 16 + a
            wsIni.Range("C" & linDestCli).Value = cliArr(a)
            wsIni.Range("D" & linDestCli).Value = qtdCliArr(a)
            wsIni.Range("E" & linDestCli).Value = valCliArr(a)
            wsIni.Range("E" & linDestCli).NumberFormat = "R$ #,##0.00"
        Next a
    End If
    
    ' TOP 5 Produtos e Serviços
    wsIni.Range("G15").Value = "TOP 5 PRODUTOS & SERVIÇOS MAIS VENDIDOS"
    wsIni.Range("H16").Value = "Produto / Serviço"
    
    For k = 17 To 21
        wsIni.Range("G" & k).Value = (k - 16) & "º"
        wsIni.Range("H" & k).Value = "-"
        wsIni.Range("I" & k).Value = 0
        wsIni.Range("J" & k).Value = 0
        wsIni.Range("J" & k).NumberFormat = "R$ #,##0.00"
        wsIni.Range("L" & k).Value = "-"
        wsIni.Range("M" & k).Value = 0
    Next k
    
    Dim numProd As Long
    numProd = produtosTotais.Count
    
    If numProd > 0 Then
        Dim prodArr() As String, valProdArr() As Double, qtdProdArr() As Long
        ReDim prodArr(1 To numProd)
        ReDim valProdArr(1 To numProd)
        ReDim qtdProdArr(1 To numProd)
        
        idx = 1
        Dim kProd As Variant
        For Each kProd In produtosTotais.Keys
            prodArr(idx) = CStr(kProd)
            valProdArr(idx) = CDbl(produtosTotais(kProd))
            qtdProdArr(idx) = CLng(produtosQtd(kProd))
            idx = idx + 1
        Next kProd
        
        For a = 1 To numProd - 1
            For b = a + 1 To numProd
                If valProdArr(b) > valProdArr(a) Then
                    tmpV = valProdArr(a): valProdArr(a) = valProdArr(b): valProdArr(b) = tmpV
                    tmpC = prodArr(a): prodArr(a) = prodArr(b): prodArr(b) = tmpC
                    tmpQ = qtdProdArr(a): qtdProdArr(a) = qtdProdArr(b): qtdProdArr(b) = tmpQ
                End If
            Next b
        Next a
        
        Dim limiteProd As Long
        limiteProd = IIf(numProd > 5, 5, numProd)
        For a = 1 To limiteProd
            Dim linDestProd As Long
            linDestProd = 16 + a
            wsIni.Range("H" & linDestProd).Value = prodArr(a)
            wsIni.Range("I" & linDestProd).Value = qtdProdArr(a)
            wsIni.Range("J" & linDestProd).Value = valProdArr(a)
            wsIni.Range("J" & linDestProd).NumberFormat = "R$ #,##0.00"
            wsIni.Range("L" & linDestProd).Value = prodArr(a)
            wsIni.Range("M" & linDestProd).Value = valProdArr(a)
        Next a
    End If
    
    ' Formas de Pagamento (segmentado por parte!)
    Dim fpLista As Variant
    fpLista = Array("Dinheiro", "PIX", "Cartão de Crédito", "Cartão de Débito", "Boleto Bancário")
    
    Dim linFP As Long
    For linFP = 0 To UBound(fpLista)
        Dim nomeFP As String
        nomeFP = fpLista(linFP)
        Dim cRow As Long
        cRow = 24 + linFP
        wsIni.Range("B" & cRow).Value = nomeFP
        If faturasPorForma.Exists(nomeFP) Then
            wsIni.Range("D" & cRow).Value = faturasPorForma(nomeFP)
            wsIni.Range("C" & cRow).Value = faturasPorForma(nomeFP)
        Else
            wsIni.Range("D" & cRow).Value = 0
            wsIni.Range("C" & cRow).Value = 0
        End If
        wsIni.Range("D" & cRow).NumberFormat = "R$ #,##0.00"
        wsIni.Range("C" & cRow).NumberFormat = "R$ #,##0.00"
    Next linFP
    
    ' Quadros Fiscais abaixo dos Gráficos (B46:E51 e G46:J51 — RESTRITO ADMIN!)
    On Error Resume Next
    Dim ehAdmDash As Boolean
    ehAdmDash = ModSeguranca.EhAdmin()
    
    ' Esquerda (B46:E51): Segmentação Taxas & NF-e
    wsIni.Range("B46:E46").UnMerge
    wsIni.Range("B46:E46").Merge
    wsIni.Range("B46").Value = "SEGMENTAÇÃO TAXAS & NF-e (ADMIN)"
    wsIni.Range("B46:E46").Interior.Color = 3877150
    wsIni.Range("B46:E46").Font.Name = "Segoe UI"
    wsIni.Range("B46:E46").Font.Size = 9
    wsIni.Range("B46:E46").Font.Bold = True
    wsIni.Range("B46:E46").Font.Color = 16777215
    wsIni.Range("B46:E46").HorizontalAlignment = -4108
    wsIni.Rows(46).RowHeight = 22

    Dim segLabels As Variant, segVals As Variant, segFmts As Variant
    Dim pctMedioTaxa As Double
    If totFaturamentoLiq > 0 Then pctMedioTaxa = totTaxasRS / totFaturamentoLiq Else pctMedioTaxa = 0#
    segLabels = Array("Sem NF-e / Sem Taxa (PIX/Din)", "Base com NF-e (Cartão/Boleto)", "(-) Taxas de Cartão Apuradas", "Líquido a Receber (após taxas)", "% Médio Taxa s/ Faturamento")
    segVals = Array(Round(totSemNFe, 2), Round(totComNFe, 2), Round(totTaxasRS, 2), Round(totValorReceber, 2), pctMedioTaxa)
    segFmts = Array("""R$ ""#,##0.00", """R$ ""#,##0.00", """R$ ""#,##0.00", """R$ ""#,##0.00", "0.00%")

    For k = 0 To 4
        Dim rS As Long
        rS = 47 + k
        wsIni.Rows(rS).RowHeight = 20
        wsIni.Range("B" & rS & ":C" & rS).UnMerge
        wsIni.Range("B" & rS & ":C" & rS).Merge
        wsIni.Range("D" & rS & ":E" & rS).UnMerge
        wsIni.Range("D" & rS & ":E" & rS).Merge

        wsIni.Range("B" & rS).Value = segLabels(k)
        wsIni.Range("B" & rS).Font.Name = "Segoe UI"
        wsIni.Range("B" & rS).Font.Size = 9
        wsIni.Range("B" & rS).Font.Bold = (k = 3)
        wsIni.Range("B" & rS).HorizontalAlignment = -4131

        If ehAdmDash Then
            wsIni.Range("D" & rS).Value = segVals(k)
            wsIni.Range("D" & rS).NumberFormat = segFmts(k)
            If k = 0 Or k = 3 Then
                wsIni.Range("D" & rS).Font.Color = 24608
            ElseIf k = 2 Then
                wsIni.Range("D" & rS).Font.Color = 255
            Else
                wsIni.Range("D" & rS).Font.Color = 3877150
            End If
        Else
            wsIni.Range("D" & rS).NumberFormat = "@"
            wsIni.Range("D" & rS).Value = "*** (Admin)"
            wsIni.Range("D" & rS).Font.Color = 8355711
        End If
        wsIni.Range("D" & rS).Font.Name = "Segoe UI"
        wsIni.Range("D" & rS).Font.Size = 9.5
        wsIni.Range("D" & rS).Font.Bold = True
        wsIni.Range("D" & rS).HorizontalAlignment = -4152

        With wsIni.Range("B" & rS & ":E" & rS)
            .Borders.LineStyle = 1
            .Borders.Color = 14277081
            If k Mod 2 = 1 Then .Interior.Color = 16119285 Else .Interior.Color = 16777215
        End With
    Next k

    ' Direita (G46:J51): Resumo da Fila NOTAS_A_EMITIR (Somente Admin!)
    wsIni.Range("G46:J46").UnMerge
    wsIni.Range("G46:J46").Merge
    wsIni.Range("G46").Value = "FILA DE NOTAS FISCAIS (NOTAS A EMITIR — ADMIN)"
    wsIni.Range("G46:J46").Interior.Color = 3824494 ' Marrom Café Vivaben
    wsIni.Range("G46:J46").Font.Name = "Segoe UI"
    wsIni.Range("G46:J46").Font.Size = 9
    wsIni.Range("G46:J46").Font.Bold = True
    wsIni.Range("G46:J46").Font.Color = 16777215
    wsIni.Range("G46:J46").HorizontalAlignment = -4108

    Dim qtdPendNF As Long, vlrPendNF As Double, qtdEmitNF As Long, vlrEmitNF As Double
    qtdPendNF = 0: vlrPendNF = 0#: qtdEmitNF = 0: vlrEmitNF = 0#
    Dim wsN As Worksheet
    Set wsN = ModFinanceiro.PlanNotasAEmitir()
    If Not wsN Is Nothing And ehAdmDash Then
        Dim ultNF As Long, rN As Long
        ultNF = wsN.Cells(wsN.Rows.Count, "A").End(xlUp).Row
        For rN = 7 To ultNF
            Dim stN As String, vN As Double
            stN = UCase(Trim(wsN.Cells(rN, "J").Text))
            vN = ModFuncoes.ConverterParaDouble(wsN.Cells(rN, "G").Value)
            If stN = "PENDENTE" Then
                qtdPendNF = qtdPendNF + 1
                vlrPendNF = vlrPendNF + vN
            ElseIf stN = "EMITIDA" Then
                qtdEmitNF = qtdEmitNF + 1
                vlrEmitNF = vlrEmitNF + vN
            End If
        Next rN
    End If

    Dim nfLabels As Variant, nfVals As Variant, nfFmts As Variant
    nfLabels = Array("Notas Pendentes de Emissão", "Valor Total Pendente (Base NF-e)", "Notas Já Emitidas", "Valor Total Já Emitido", "Acessar Fila Completa")
    nfVals = Array(qtdPendNF, Round(vlrPendNF, 2), qtdEmitNF, Round(vlrEmitNF, 2), "Botão [NOTAS NF-e]")
    nfFmts = Array("#,##0"" notas""", """R$ ""#,##0.00", "#,##0"" notas""", """R$ ""#,##0.00", "@")

    For k = 0 To 4
        rS = 47 + k
        wsIni.Range("G" & rS & ":H" & rS).UnMerge
        wsIni.Range("G" & rS & ":H" & rS).Merge
        wsIni.Range("I" & rS & ":J" & rS).UnMerge
        wsIni.Range("I" & rS & ":J" & rS).Merge

        wsIni.Range("G" & rS).Value = nfLabels(k)
        wsIni.Range("G" & rS).Font.Name = "Segoe UI"
        wsIni.Range("G" & rS).Font.Size = 9
        wsIni.Range("G" & rS).Font.Bold = (k <= 1)
        wsIni.Range("G" & rS).HorizontalAlignment = -4131

        If ehAdmDash Then
            wsIni.Range("I" & rS).Value = nfVals(k)
            wsIni.Range("I" & rS).NumberFormat = nfFmts(k)
            If k <= 1 Then
                wsIni.Range("I" & rS).Font.Color = 255
            ElseIf k <= 3 Then
                wsIni.Range("I" & rS).Font.Color = 24608
            Else
                wsIni.Range("I" & rS).Font.Color = 3824494
            End If
        Else
            wsIni.Range("I" & rS).NumberFormat = "@"
            wsIni.Range("I" & rS).Value = "*** (Admin)"
            wsIni.Range("I" & rS).Font.Color = 8355711
        End If
        wsIni.Range("I" & rS).Font.Name = "Segoe UI"
        wsIni.Range("I" & rS).Font.Size = 9.5
        wsIni.Range("I" & rS).Font.Bold = True
        wsIni.Range("I" & rS).HorizontalAlignment = -4152

        With wsIni.Range("G" & rS & ":J" & rS)
            .Borders.LineStyle = 1
            .Borders.Color = 14277081
            If k Mod 2 = 1 Then .Interior.Color = 16119285 Else .Interior.Color = 16777215
        End With
    Next k
    On Error GoTo TrataErro
    
    wsIni.Range("B30").Value = "Última atualização: " & Format(Now, "dd/mm/yyyy hh:nn:ss") & " | Segurança Ativa: Acessos protegidos e Pagamentos Segmentados"
    
    Call AtualizarGraficosInterativos
    Exit Sub
    
TrataErro:
End Sub

Public Sub AtualizarGraficosInterativos()
    On Error Resume Next
    Dim wsIni As Worksheet
    Set wsIni = PlanInicio()
    If wsIni Is Nothing Then Exit Sub
    
    Dim chObj As ChartObject
    Dim chFormas As ChartObject, chTopProd As ChartObject
    
    For Each chObj In wsIni.ChartObjects
        If chObj.Name = "GraficoFormasPgto" Then Set chFormas = chObj
        If chObj.Name = "GraficoTopProdutos" Then Set chTopProd = chObj
    Next chObj
    
    If chFormas Is Nothing Then
        Set chFormas = wsIni.ChartObjects.Add(wsIni.Range("B33").Left, wsIni.Range("B33").Top, wsIni.Range("B33:E33").Width, 230)
        chFormas.Name = "GraficoFormasPgto"
        chFormas.Chart.ChartType = xlDoughnut
        chFormas.Chart.SetSourceData wsIni.Range("B24:C28")
        chFormas.Chart.HasTitle = True
        chFormas.Chart.ChartTitle.Text = "Faturamento por Forma de Pagamento"
        chFormas.Chart.ChartTitle.Font.Size = 10
        chFormas.Chart.ChartTitle.Font.Bold = True
        chFormas.Chart.ApplyDataLabels xlDataLabelsShowPercent
    Else
        chFormas.Chart.SetSourceData wsIni.Range("B24:C28")
    End If
    
    If chTopProd Is Nothing Then
        Set chTopProd = wsIni.ChartObjects.Add(wsIni.Range("G33").Left, wsIni.Range("G33").Top, wsIni.Range("G33:K33").Width, 230)
        chTopProd.Name = "GraficoTopProdutos"
        chTopProd.Chart.ChartType = xlBarClustered
        chTopProd.Chart.SetSourceData wsIni.Range("L17:M21")
        chTopProd.Chart.HasTitle = True
        chTopProd.Chart.ChartTitle.Text = "TOP 5 Produtos e Serviços (Faturamento)"
        chTopProd.Chart.ChartTitle.Font.Size = 10
        chTopProd.Chart.ChartTitle.Font.Bold = True
        chTopProd.Chart.HasLegend = False
    Else
        chTopProd.Chart.SetSourceData wsIni.Range("L17:M21")
    End If
    On Error GoTo 0
End Sub

