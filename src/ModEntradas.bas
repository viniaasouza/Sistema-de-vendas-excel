Attribute VB_Name = "ModEntradas"
Option Explicit
Option Compare Text

Public Function PlanEntradasEstoque() As Worksheet
    On Error Resume Next
    Set PlanEntradasEstoque = ThisWorkbook.Sheets("ENTRADAS_ESTOQUE")
    On Error GoTo 0
End Function

Public Function LerConfigEntrada(ByVal chave As String, ByVal padrao As String) As String
    Dim wsCfg As Worksheet
    On Error Resume Next
    Set wsCfg = ThisWorkbook.Sheets("CONFIG")
    On Error GoTo 0
    If wsCfg Is Nothing Then
        LerConfigEntrada = padrao
        Exit Function
    End If
    Dim ult As Long, r As Long
    ult = wsCfg.Cells(wsCfg.Rows.Count, "A").End(xlUp).Row
    For r = 2 To ult
        If UCase$(Trim$(wsCfg.Cells(r, "A").Text)) = UCase$(Trim$(chave)) Then
            Dim v As String
            v = Trim$(wsCfg.Cells(r, "B").Text)
            If v <> "" Then
                LerConfigEntrada = v
                Exit Function
            End If
        End If
    Next r
    LerConfigEntrada = padrao
End Function

Public Function UrlApiEntradas() As String
    Dim u As String
    u = LerConfigEntrada("URL_API_ENTRADAS", "http://192.168.0.10:3007")
    If Right$(u, 1) = "/" Then u = Left$(u, Len(u) - 1)
    UrlApiEntradas = u
End Function

Public Function PastaNotasEntrada() As String
    Dim p As String
    p = LerConfigEntrada("PASTA_NOTAS_ENTRADA", "\\192.168.0.10\Gestao\Notas_Entrada_Estoque")
    If Right$(p, 1) = "\" Then p = Left$(p, Len(p) - 1)
    PastaNotasEntrada = p
End Function

Public Sub AbrirEntradaNota()
    On Error GoTo Trata
    FormEntradaNota.Show
    Exit Sub
Trata:
    MsgBox "Erro ao abrir tela de Entrada de Notas: " & Err.Description, vbCritical, "Entrada de Notas"
End Sub

Public Sub AbrirPastaNotasEntrada()
    Dim p As String, fso As Object
    p = PastaNotasEntrada()
    Set fso = CreateObject("Scripting.FileSystemObject")
    On Error Resume Next
    If Not fso.FolderExists(p) Then fso.CreateFolder p
    On Error GoTo 0
    Shell "explorer.exe """ & p & """", vbNormalFocus
End Sub

Public Sub IrParaHistoricoEntradas()
    Dim ws As Worksheet
    Set ws = PlanEntradasEstoque()
    If Not ws Is Nothing Then
        ws.Visible = xlSheetVisible
        ws.Activate
    End If
End Sub

Public Function JsonEsc(ByVal s As String) As String
    s = Replace(s, "\", "\\")
    s = Replace(s, """", "\""")
    s = Replace(s, vbCrLf, "\n")
    s = Replace(s, vbCr, "\n")
    s = Replace(s, vbLf, "\n")
    s = Replace(s, vbTab, " ")
    JsonEsc = s
End Function

Public Function NumDot(ByVal v As Double) As String
    NumDot = Replace(Format$(v, "0.00"), ",", ".")
End Function

Public Function NumDot3(ByVal v As Double) As String
    NumDot3 = Replace(Format$(v, "0.###"), ",", ".")
End Function

Public Function FmtBRL(ByVal v As Double) As String
    FmtBRL = "R$ " & Format$(v, "#,##0.00")
End Function

Public Function LerArquivoBase64(ByVal filePath As String) As String
    Dim stm As Object, arrBytes() As Byte
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 1
    stm.Open
    stm.LoadFromFile filePath
    arrBytes = stm.Read
    stm.Close

    Dim xmlDoc As Object, el As Object
    Set xmlDoc = CreateObject("MSXML2.DOMDocument.6.0")
    Set el = xmlDoc.createElement("b64")
    el.DataType = "bin.base64"
    el.nodeTypedValue = arrBytes
    Dim b64 As String
    b64 = Replace(Replace(el.Text, vbCr, ""), vbLf, "")
    LerArquivoBase64 = b64
End Function

Public Function VerificarSaudeAPI(ByRef outGeminiOk As Boolean) As Boolean
    On Error GoTo Offline
    outGeminiOk = False
    Dim http As Object
    Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    http.setTimeouts 2000, 2000, 3000, 3000
    http.Open "GET", UrlApiEntradas() & "/health", False
    http.send
    If http.Status = 200 Then
        Dim resp As String
        resp = http.responseText
        If InStr(1, resp, """gemini_configured"":true", vbTextCompare) > 0 Or _
           InStr(1, resp, """gemini_configured"": true", vbTextCompare) > 0 Then
            outGeminiOk = True
        End If
        VerificarSaudeAPI = True
    End If
    Exit Function
Offline:
    VerificarSaudeAPI = False
End Function

Public Function SerializarCatalogoParaAPI() As String
    Dim wsP As Worksheet
    Set wsP = ModProdutosServicos.PlanProdutosServicos()
    If wsP Is Nothing Then Exit Function
    Dim ult As Long, r As Long, sb As String
    ult = wsP.Cells(wsP.Rows.Count, "A").End(xlUp).Row
    sb = ""
    For r = 2 To ult
        Dim pid As Long
        pid = CLng(val(wsP.Cells(r, "A").Value))
        If pid > 0 Then
            Dim tp As String, ds As String, pv As Double
            tp = Replace(Trim$(wsP.Cells(r, "B").Text), "|", "/")
            ds = Replace(Trim$(wsP.Cells(r, "C").Text), "|", "/")
            pv = ModFuncoes.ConverterParaDouble(wsP.Cells(r, "F").Value)
            sb = sb & CStr(pid) & "|" & tp & "|" & ds & "|" & NumDot(pv) & vbLf
        End If
    Next r
    SerializarCatalogoParaAPI = sb
End Function

Public Function ChamarApiLerNota(ByVal filePath As String) As String
    On Error GoTo ErrHttp
    Dim b64 As String, fn As String, catLines As String, body As String
    fn = mid$(filePath, InStrRev(filePath, "\") + 1)
    b64 = LerArquivoBase64(filePath)
    catLines = SerializarCatalogoParaAPI()

    body = "{""filename"":""" & JsonEsc(fn) & """,""content_b64"":""" & b64 & """,""catalog_lines"":""" & JsonEsc(catLines) & """}"

    Dim http As Object
    Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    http.setTimeouts 5000, 10000, 60000, 60000
    http.Open "POST", UrlApiEntradas() & "/parse-invoice?format=vba", False
    http.setRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.send body

    If http.Status >= 200 And http.Status < 300 Then
        ChamarApiLerNota = http.responseText
    Else
        ChamarApiLerNota = "ERR|HTTP " & http.Status & ": " & Left$(http.responseText, 200)
    End If
    Exit Function
ErrHttp:
    ChamarApiLerNota = "ERR|Falha de comunicação com servidor (" & UrlApiEntradas() & "): " & Err.Description
End Function

Public Function VerificarNotaDuplicada(ByVal fornecedor As String, ByVal numNota As String) As Boolean
    Dim wsE As Worksheet
    Set wsE = PlanEntradasEstoque()
    If wsE Is Nothing Then Exit Function
    Dim fNorm As String, nNorm As String
    fNorm = UCase$(Trim$(fornecedor))
    nNorm = UCase$(Trim$(numNota))
    If nNorm = "" Or nNorm = "SN" Or nNorm = "S/N" Then Exit Function
    Dim ult As Long, r As Long
    ult = wsE.Cells(wsE.Rows.Count, "A").End(xlUp).Row
    For r = 7 To ult
        If UCase$(Trim$(wsE.Cells(r, "D").Text)) = fNorm And UCase$(Trim$(wsE.Cells(r, "E").Text)) = nNorm Then
            VerificarNotaDuplicada = True
            Exit Function
        End If
    Next r
End Function

Public Function ParseDataBR(ByVal dtTxt As String) As Date
    On Error GoTo Fallback
    Dim s As String
    s = Trim$(dtTxt)
    Dim pts() As String
    pts = Split(s, "/")
    If UBound(pts) = 2 Then
        ParseDataBR = DateSerial(CInt(val(pts(2))), CInt(val(pts(1))), CInt(val(pts(0))))
        Exit Function
    End If
Fallback:
    ParseDataBR = Date
End Function

Public Function BuscarLinhaProdutoPorID(ByVal wsP As Worksheet, ByVal prodID As Long) As Long
    Dim ult As Long, r As Long
    ult = wsP.Cells(wsP.Rows.Count, "A").End(xlUp).Row
    For r = 2 To ult
        If CLng(val(wsP.Cells(r, "A").Value)) = prodID Then
            BuscarLinhaProdutoPorID = r
            Exit Function
        End If
    Next r
End Function

Public Function ProximoIDProduto(ByVal wsP As Worksheet) As Long
    Dim ult As Long, r As Long, mx As Long
    ult = wsP.Cells(wsP.Rows.Count, "A").End(xlUp).Row
    For r = 2 To ult
        If CLng(val(wsP.Cells(r, "A").Value)) > mx Then mx = CLng(val(wsP.Cells(r, "A").Value))
    Next r
    ProximoIDProduto = mx + 1
End Function

Public Sub ConfirmarEntradaCompleta( _
    ByVal fornecedor As String, _
    ByVal numNota As String, _
    ByVal dtEmissao As String, _
    ByVal arqTipo As String, _
    ByVal arqUnc As String, _
    ByVal valTotal As Double, _
    ByVal itemsRaw As String, _
    ByVal lancarDesp As Boolean, _
    ByVal grupoDesp As String, _
    ByVal formaPgto As String, _
    ByVal parcelas As Long, _
    ByVal statusPgto As String, _
    ByRef outResumo As String)

    On Error GoTo TrataErro
    Dim prevEvents As Boolean
    prevEvents = Application.EnableEvents
    Application.EnableEvents = False

    Dim wsP As Worksheet
    Set wsP = ModProdutosServicos.PlanProdutosServicos()
    If wsP.ProtectContents Then wsP.Unprotect "VendasSeguras2026"

    Dim lines() As String, i As Long
    lines = Split(itemsRaw, vbLf)

    Dim cntEstoque As Long, cntNovos As Long, cntPrecif As Long
    Dim alertsMargem As String, precifLines As String, resumoItens As String
    alertsMargem = "": precifLines = "": resumoItens = ""

    For i = LBound(lines) To UBound(lines)
        Dim ln As String
        ln = Trim$(lines(i))
        If ln <> "" Then
            Dim p() As String
            p = Split(ln, "|")
            ' destino | matched_id | matched_name | matched_pv | descNota | qtd | cu | sub | catHint
            If UBound(p) >= 8 Then
                Dim dest As String, idCat As Long, nmCat As String, pvCat As Double
                Dim descN As String, qtd As Double, cu As Double, subV As Double, catH As String
                dest = Trim$(p(0))
                idCat = CLng(val(p(1)))
                nmCat = Trim$(p(2))
                pvCat = ModFuncoes.ConverterParaDouble(p(3))
                descN = Trim$(p(4))
                qtd = ModFuncoes.ConverterParaDouble(p(5))
                cu = ModFuncoes.ConverterParaDouble(p(6))
                subV = ModFuncoes.ConverterParaDouble(p(7))
                catH = Trim$(p(8))

                If dest <> "IGNORAR" Then
                    If dest = "ESTOQUE" Then
                        If idCat > 0 Then
                            Dim rP As Long
                            rP = BuscarLinhaProdutoPorID(wsP, idCat)
                            If rP > 0 Then
                                Dim pvAtu As Double, estAtu As Double
                                pvAtu = ModFuncoes.ConverterParaDouble(wsP.Cells(rP, "F").Value)
                                estAtu = ModFuncoes.ConverterParaDouble(wsP.Cells(rP, "G").Value)
                                If cu > 0 Then
                                    wsP.Cells(rP, "D").Value = cu
                                    If pvAtu > 0 Then
                                        wsP.Cells(rP, "E").Value = Round(((pvAtu / cu) - 1#) * 100#, 2)
                                        Dim mgB As Double
                                        mgB = ((pvAtu - cu) / pvAtu) * 100#
                                        If mgB < 30# Then
                                            alertsMargem = alertsMargem & vbCrLf & " - " & wsP.Cells(rP, "C").Text & _
                                                " (Custo " & FmtBRL(cu) & " / Venda " & FmtBRL(pvAtu) & " = Margem " & Format$(mgB, "0.0") & "%)"
                                        End If
                                    End If
                                End If
                                wsP.Cells(rP, "G").Value = estAtu + qtd
                                pvCat = pvAtu
                                cntEstoque = cntEstoque + 1
                            End If
                        Else
                            ' Cadastrar novo produto no catalogo
                            Dim ultP As Long, newId As Long, pvSug As Double
                            ultP = wsP.Cells(wsP.Rows.Count, "A").End(xlUp).Row + 1
                            newId = ProximoIDProduto(wsP)
                            pvSug = Round(cu * 2#, 2)
                            wsP.Cells(ultP, "A").Value = newId
                            wsP.Cells(ultP, "B").Value = "Produto"
                            wsP.Cells(ultP, "C").Value = descN
                            wsP.Cells(ultP, "D").Value = cu
                            wsP.Cells(ultP, "E").Value = 100#
                            wsP.Cells(ultP, "F").Value = pvSug
                            wsP.Cells(ultP, "G").Value = qtd
                            wsP.Cells(ultP, "H").Value = 3
                            wsP.Cells(ultP, "I").Value = "-"
                            pvCat = pvSug
                            cntNovos = cntNovos + 1
                            cntEstoque = cntEstoque + 1
                        End If
                    End If

                    ' Acumular para Simulador_Precificacao_Vivaben.xlsx
                    precifLines = precifLines & Replace(catH, "|", "/") & "|" & Replace(descN, "|", "/") & "|" & _
                        NumDot3(qtd) & "|" & NumDot(cu) & "|" & NumDot(pvCat) & "|" & _
                        IIf(dest = "ESTOQUE", "Produto estoque (Nota entrada)", "Insumo clínico (Nota entrada)") & vbLf
                    cntPrecif = cntPrecif + 1
                    If Len(resumoItens) < 220 Then
                        resumoItens = resumoItens & IIf(resumoItens <> "", "; ", "") & NumDot3(qtd) & "x " & Left$(descN, 32)
                    End If
                End If
            End If
        End If
    Next i

    ' Atualizar INVENTARIO (reaplica formulas e protecao)
    Call ModProdutosServicos.AtualizarInventario

    ' Sincronizar Precificacao via API
    Dim respPrecif As String
    respPrecif = SincronizarPrecificacaoAPI(fornecedor, numNota, dtEmissao, precifLines)

    ' Lancar em DESPESAS se marcado
    Dim idDespStr As String
    idDespStr = "-"
    If lancarDesp And valTotal > 0 Then
        idDespStr = LancarNotaEmDespesas(fornecedor, numNota, dtEmissao, valTotal, grupoDesp, formaPgto, parcelas, statusPgto)
    End If

    ' Registrar auditoria em ENTRADAS_ESTOQUE
    Dim wsE As Worksheet
    Set wsE = PlanEntradasEstoque()
    If Not wsE Is Nothing Then
        Dim wasProtE As Boolean
        wasProtE = wsE.ProtectContents
        If wasProtE Then wsE.Unprotect "VendasSeguras2026"
        Dim rE As Long, newEntID As Long
        rE = wsE.Cells(wsE.Rows.Count, "A").End(xlUp).Row
        If rE < 6 Then rE = 6
        newEntID = 1
        If rE >= 7 Then newEntID = CLng(val(wsE.Cells(rE, "A").Value)) + 1
        rE = rE + 1
        wsE.Cells(rE, "A").Value = newEntID
        wsE.Cells(rE, "B").Value = Now
        wsE.Cells(rE, "B").NumberFormat = "dd/mm/yyyy hh:mm"
        wsE.Cells(rE, "C").Value = ModSeguranca.vNomeOperador
        wsE.Cells(rE, "D").Value = fornecedor
        wsE.Cells(rE, "E").Value = numNota
        wsE.Cells(rE, "F").Value = dtEmissao
        wsE.Cells(rE, "G").Value = arqTipo
        wsE.Cells(rE, "H").Value = cntPrecif
        wsE.Cells(rE, "I").Value = valTotal
        wsE.Cells(rE, "I").NumberFormat = "R$ #,##0.00"
        wsE.Cells(rE, "J").Value = IIf(lancarDesp And valTotal > 0, "Sim", "Não")
        wsE.Cells(rE, "K").Value = idDespStr
        If arqUnc <> "" Then
            wsE.Cells(rE, "L").Formula = "=HYPERLINK(""" & arqUnc & """,""" & arqUnc & """)"
        Else
            wsE.Cells(rE, "L").Value = "-"
        End If
        wsE.Cells(rE, "M").Value = resumoItens
        wsE.Cells(rE, "M").WrapText = True
        If wasProtE Then wsE.Protect Password:="VendasSeguras2026", UserInterfaceOnly:=True
    End If

    ThisWorkbook.Save
    Application.EnableEvents = prevEvents

    outResumo = "Entrada concluída com sucesso!" & vbCrLf & _
        "• Estoque atualizado: " & cntEstoque & " item(ns) (" & cntNovos & " novo(s) cadastrado(s))" & vbCrLf & _
        "• Precificação (CUSTOS_REAIS_NOTAS): " & respPrecif & vbCrLf & _
        "• Despesa no Financeiro: " & IIf(lancarDesp And valTotal > 0, "Lançada (IDs " & idDespStr & ")", "Não lançada")
    If alertsMargem <> "" Then
        outResumo = outResumo & vbCrLf & vbCrLf & "ATENÇÃO — Margem Bruta abaixo de 30%:" & alertsMargem
    End If
    Exit Sub

TrataErro:
    Application.EnableEvents = prevEvents
    Err.Raise Err.Number, Err.Source, Err.Description
End Sub

Private Function SincronizarPrecificacaoAPI(ByVal fornecedor As String, ByVal numNota As String, ByVal dtNota As String, ByVal itemsLines As String) As String
    On Error GoTo ErrSync
    If Trim$(itemsLines) = "" Then
        SincronizarPrecificacaoAPI = "Nenhum item"
        Exit Function
    End If
    Dim body As String, http As Object
    body = "{""fornecedor"":""" & JsonEsc(fornecedor) & """,""numero_nota"":""" & JsonEsc(numNota) & """,""data_nota"":""" & JsonEsc(dtNota) & """,""items_lines"":""" & JsonEsc(itemsLines) & """}"
    Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    http.setTimeouts 3000, 5000, 20000, 20000
    http.Open "POST", UrlApiEntradas() & "/sync-precificacao?format=vba", False
    http.setRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.send body
    Dim resp As String
    resp = http.responseText
    Dim pts() As String
    pts = Split(resp, "|")
    If UBound(pts) >= 2 And pts(0) = "OK" Then
        SincronizarPrecificacaoAPI = pts(1) & " item(ns) gravado(s) (total " & pts(2) & " na planilha)"
    Else
        SincronizarPrecificacaoAPI = "Aviso: " & resp
    End If
    Exit Function
ErrSync:
    SincronizarPrecificacaoAPI = "Aviso offline (" & Err.Description & ")"
End Function

Private Function LancarNotaEmDespesas( _
    ByVal fornecedor As String, _
    ByVal numNota As String, _
    ByVal dtEmissao As String, _
    ByVal valTotal As Double, _
    ByVal grupoDesp As String, _
    ByVal formaPgto As String, _
    ByVal parcelas As Long, _
    ByVal statusPgto As String) As String

    Dim wsD As Worksheet
    Set wsD = ModFinanceiro.PlanDespesas()
    If wsD Is Nothing Then Exit Function

    Dim wasProt As Boolean
    wasProt = wsD.ProtectContents
    If wasProt Then wsD.Unprotect "VendasSeguras2026"

    Dim ult As Long, r As Long, maxId As Long
    ult = wsD.Cells(wsD.Rows.Count, "A").End(xlUp).Row
    For r = 2 To ult
        If CLng(val(wsD.Cells(r, "A").Value)) > maxId Then maxId = CLng(val(wsD.Cells(r, "A").Value))
    Next r

    Dim nParc As Long
    nParc = IIf(parcelas < 1, 1, parcelas)
    Dim grupoReal As String, catFluxo As String
    If InStr(1, grupoDesp, "4.1", vbTextCompare) > 0 Then
        grupoReal = "4.1 (-) Custo das Mercadorias Vendidas"
        catFluxo = "Gastos com produtos para venda"
    ElseIf InStr(1, grupoDesp, "4.2", vbTextCompare) > 0 Then
        grupoReal = "4.2 (-) Custo dos Serviços Prestados"
        catFluxo = "Gastos com serviços prestados"
    ElseIf InStr(1, grupoDesp, "Aluguel", vbTextCompare) > 0 Then
        grupoReal = "6.2 Despesas Administrativas"
        catFluxo = "Aluguel da empresa"
    ElseIf InStr(1, grupoDesp, "6.2", vbTextCompare) > 0 Then
        grupoReal = "6.2 Despesas Administrativas"
        catFluxo = "Despesas diversas da empresa"
    ElseIf InStr(1, grupoDesp, "11.1", vbTextCompare) > 0 Then
        grupoReal = "11.1 Serviços de contabilidade"
        catFluxo = "Serviços contábeis"
    ElseIf InStr(1, grupoDesp, "11.3", vbTextCompare) > 0 Then
        grupoReal = "11.3 Manutenção da empresa"
        catFluxo = "Manutenção da empresa"
    Else
        grupoReal = grupoDesp
        catFluxo = "Despesas diversas da empresa"
    End If

    Dim dtBase As Date
    dtBase = ParseDataBR(dtEmissao)
    Dim valBase As Double, somaAcum As Double, k As Long
    valBase = Round(valTotal / nParc, 2)
    somaAcum = 0#
    Dim idsList As String
    idsList = ""

    For k = 1 To nParc
        Dim newId As Long, newR As Long, valK As Double, dtVenc As Date, stK As String, descK As String
        newId = maxId + k
        newR = ult + k
        If k < nParc Then
            valK = valBase
            somaAcum = somaAcum + valK
        Else
            valK = Round(valTotal - somaAcum, 2)
        End If
        dtVenc = DateAdd("m", k - 1, dtBase)
        stK = IIf(k = 1, statusPgto, "Pendente")
        descK = fornecedor & IIf(Trim$(numNota) <> "", " NF " & numNota, "")
        If Left$(grupoReal, 2) = "4." Then descK = descK & " (Entrada Estoque)"
        If nParc > 1 Then descK = descK & " - Parc. " & k & "/" & nParc

        If ult >= 2 Then
            wsD.Rows(ult).Copy
            wsD.Range("A" & newR & ":O" & newR).PasteSpecial Paste:=-4122 ' xlPasteFormats
            Application.CutCopyMode = False
        End If

        wsD.Cells(newR, "A").Value = newId
        wsD.Cells(newR, "B").Value = dtBase
        wsD.Cells(newR, "C").Value = dtVenc
        If stK = "Paga" Then
            wsD.Cells(newR, "D").Value = dtVenc
        Else
            wsD.Cells(newR, "D").ClearContents
        End If
        wsD.Cells(newR, "E").Value = grupoReal
        wsD.Cells(newR, "F").Value = catFluxo
        wsD.Cells(newR, "G").Value = descK
        wsD.Cells(newR, "H").Value = valK
        wsD.Cells(newR, "I").Value = formaPgto
        wsD.Cells(newR, "J").Value = stK
        wsD.Cells(newR, "K").Value = ModSeguranca.vNomeOperador
        wsD.Cells(newR, "L").Value = Month(dtBase)
        wsD.Cells(newR, "M").Value = Year(dtBase)
        wsD.Cells(newR, "N").Value = Month(dtVenc)
        wsD.Cells(newR, "O").Value = Year(dtVenc)

        idsList = idsList & IIf(idsList <> "", ",", "") & CStr(newId)
    Next k

    If wasProt Then wsD.Protect "VendasSeguras2026"
    Call ModFinanceiro.AtualizarDemonstrativos
    LancarNotaEmDespesas = idsList
End Function

Public Function SelfTestEntradas() As String
    On Error GoTo ErrSelfTest
    Load FormEntradaNota
    Dim cap As String, cnt As Long
    cap = FormEntradaNota.LblStatusAPI.Caption
    cnt = FormEntradaNota.CboCatalogo.ListCount
    Unload FormEntradaNota
    SelfTestEntradas = "OK|" & cap & "|" & cnt
    Exit Function
ErrSelfTest:
    On Error Resume Next
    Unload FormEntradaNota
    SelfTestEntradas = "ERR|" & Err.Number & "|" & Err.Description
End Function


