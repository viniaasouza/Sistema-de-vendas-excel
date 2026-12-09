Attribute VB_Name = "ModRelatorios"
Option Explicit
Option Compare Text

Public bBloqueiaFiltro As Boolean
Public gVigenciaConfirmada As Boolean
Public gVigenciaQtd As Long
Public gVigenciaUnidade As String
Public gVigenciaDataBase As Date
Public gVigenciaIdVenda As Long

Private Function PlanVendas() As Worksheet
    Set PlanVendas = ThisWorkbook.Sheets("VENDAS")
End Function

Private Function PlanItens() As Worksheet
    Set PlanItens = ThisWorkbook.Sheets("ITENS_VENDA")
End Function

Private Function PlanRelVendas() As Worksheet
    Set PlanRelVendas = ThisWorkbook.Sheets("R_Vendas")
End Function

Private Function PlanConfig() As Worksheet
    Set PlanConfig = ThisWorkbook.Sheets("CONFIG")
End Function

Private Function PlanClientes() As Worksheet
    Set PlanClientes = ThisWorkbook.Sheets("CLIENTES")
End Function

Private Function LimparMoeda(ByVal valStr As String) As Double
    LimparMoeda = ConverterParaDouble(valStr)
End Function

Public Function ObterPastaLocalRelatorios() As String
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    Dim caminhoBase As String
    caminhoBase = ThisWorkbook.Path
    
    If InStr(1, caminhoBase, "http://", vbTextCompare) > 0 Or InStr(1, caminhoBase, "https://", vbTextCompare) > 0 Then
        Dim userProf As String
        userProf = Environ("USERPROFILE")
        If userProf <> "" Then
            Dim candidata As String
            candidata = userProf & "\OneDrive\Área de Trabalho\VIVABEN ARQUIVOS\Sistema de Vendas"
            If fso.FolderExists(candidata) Then
                caminhoBase = candidata
            Else
                candidata = userProf & "\OneDrive\Área de Trabalho\SISTEMA DE VENDAS"
                If fso.FolderExists(candidata) Then
                    caminhoBase = candidata
                Else
                    caminhoBase = userProf & "\Documents"
                End If
            End If
        Else
            caminhoBase = "C:\Temp"
        End If
    End If
    
    Dim pastaRel As String
    pastaRel = caminhoBase & "\Relatorios"
    If Not fso.FolderExists(pastaRel) Then
        On Error Resume Next
        fso.CreateFolder pastaRel
        On Error GoTo 0
    End If
    
    ObterPastaLocalRelatorios = pastaRel
End Function

Public Function ObterPastaLocalContratos() As String
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    Dim pastaContratos As String
    pastaContratos = ObterPastaLocalRelatorios() & "\Contratos"
    If Not fso.FolderExists(pastaContratos) Then
        On Error Resume Next
        fso.CreateFolder pastaContratos
        On Error GoTo 0
    End If
    ObterPastaLocalContratos = pastaContratos
End Function

Public Function LimparNomeArquivo(ByVal texto As String) As String
    Dim s As String
    s = ModDashboard.RemoverAcentos(Trim(texto))
    Dim proibs As Variant, p As Variant
    proibs = Array("\", "/", ":", "*", "?", """", "<", ">", "|", ".")
    For Each p In proibs
        s = Replace(s, CStr(p), "")
    Next p
    s = Replace(s, " ", "_")
    Do While InStr(s, "__") > 0
        s = Replace(s, "__", "_")
    Loop
    If Len(s) > 36 Then s = Left(s, 36)
    If s = "" Then s = "Cliente"
    LimparNomeArquivo = s
End Function

Public Function DataPorExtensoPT(ByVal dt As Date) As String
    Dim meses As Variant
    meses = Array("", "janeiro", "fevereiro", "março", "abril", "maio", "junho", _
                  "julho", "agosto", "setembro", "outubro", "novembro", "dezembro")
    DataPorExtensoPT = Day(dt) & " de " & meses(Month(dt)) & " de " & Year(dt)
End Function

Public Function ObterCaminhoLogo() As String
    On Error Resume Next
    Dim wsCfg As Worksheet
    Set wsCfg = PlanConfig()
    
    Dim caminho As String
    caminho = ""
    
    If Not wsCfg Is Nothing Then
        Dim cel As Range
        Set cel = wsCfg.Range("A:A").Find(What:="LOGO_PATH", LookIn:=xlValues, LookAt:=xlWhole)
        If Not cel Is Nothing Then
            caminho = Trim(cel.Offset(0, 1).Text)
        End If
    End If
    
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    If caminho <> "" Then
        If Not fso.FileExists(caminho) Then
            Dim tentativa As String
            tentativa = ThisWorkbook.Path & "\" & caminho
            If fso.FileExists(tentativa) Then
                caminho = tentativa
            Else
                caminho = ""
            End If
        End If
    End If
    
    If caminho = "" Then
        Dim extArr As Variant, e As Variant
        extArr = Array("logo_empresa.png", "logo_empresa.bmp", "logo.png", "logo.bmp", "logo.jpg")
        For Each e In extArr
            If fso.FileExists(ThisWorkbook.Path & "\" & e) Then
                caminho = ThisWorkbook.Path & "\" & e
                Exit For
            End If
        Next e
    End If
    
    ObterCaminhoLogo = caminho
    On Error GoTo 0
End Function

Public Sub SelecionarLogoEmpresa()
    If Not ModSeguranca.VerificarAutorizacaoAdmin("Configurar Logotipo da Empresa") Then Exit Sub
    
    Dim arq As Variant
    arq = Application.GetOpenFilename("Imagens de Logotipo (*.png; *.jpg; *.jpeg; *.bmp), *.png; *.jpg; *.jpeg; *.bmp", , "Selecione o Logotipo da Empresa")
    
    If arq = False Or Trim(arq) = "" Then Exit Sub
    
    Dim wsCfg As Worksheet
    Set wsCfg = PlanConfig()
    If wsCfg Is Nothing Then Exit Sub
    
    Dim cel As Range
    Set cel = wsCfg.Range("A:A").Find(What:="LOGO_PATH", LookIn:=xlValues, LookAt:=xlWhole)
    If cel Is Nothing Then
        Dim ultLin As Long
        ultLin = wsCfg.Cells(wsCfg.Rows.Count, "A").End(xlUp).Row + 1
        wsCfg.Cells(ultLin, "A").Value = "LOGO_PATH"
        wsCfg.Cells(ultLin, "B").Value = CStr(arq)
    Else
        cel.Offset(0, 1).Value = CStr(arq)
    End If
    
    MsgBox "Logotipo configurado com sucesso!" & vbCrLf & "Arquivo: " & arq, vbInformation, "Logotipo Atualizado"
    
    On Error Resume Next
    Call CarregarLogoEmImage(FormVendas.ImgLogo)
    Call CarregarLogoEmImage(FormRelatorios.ImgLogo)
    On Error GoTo 0
End Sub

Public Sub CarregarLogoEmImage(ByVal imgCtrl As Object)
    On Error Resume Next
    If imgCtrl Is Nothing Then Exit Sub
    
    Dim caminho As String
    caminho = ObterCaminhoLogo()
    
    If caminho <> "" Then
        Dim ext As String
        ext = LCase(Right(caminho, 4))
        If ext = ".bmp" Or ext = ".jpg" Or ext = "jpeg" Or ext = ".ico" Or ext = ".gif" Then
            Set imgCtrl.Picture = LoadPicture(caminho)
            imgCtrl.PictureSizeMode = 3
            imgCtrl.Visible = True
        ElseIf ext = ".png" Then
            Dim bmpAlt As String
            bmpAlt = Left(caminho, Len(caminho) - 4) & ".bmp"
            Dim fso As Object
            Set fso = CreateObject("Scripting.FileSystemObject")
            If fso.FileExists(bmpAlt) Then
                Set imgCtrl.Picture = LoadPicture(bmpAlt)
                imgCtrl.PictureSizeMode = 3
                imgCtrl.Visible = True
            End If
        End If
    End If
    On Error GoTo 0
End Sub

Public Sub InserirLogoEmPlanilha(ByVal ws As Worksheet, ByVal pLeft As Double, ByVal pTop As Double, ByVal pWidth As Double, ByVal pHeight As Double)
    On Error Resume Next
    Dim caminho As String
    caminho = ObterCaminhoLogo()
    If caminho = "" Then Exit Sub
    
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(caminho) Then Exit Sub
    
    Dim shp As Shape
    Set shp = ws.Shapes.AddPicture(caminho, msoFalse, msoTrue, pLeft, pTop, -1, -1)
    If Not shp Is Nothing Then
        shp.LockAspectRatio = msoTrue
        If shp.Width > 0 And shp.Height > 0 Then
            Dim escalaW As Double, escalaH As Double, escala As Double
            escalaW = pWidth / shp.Width
            escalaH = pHeight / shp.Height
            escala = IIf(escalaW < escalaH, escalaW, escalaH)
            shp.Width = shp.Width * escala
            shp.Left = pLeft + (pWidth - shp.Width) / 2#
            shp.Top = pTop + (pHeight - shp.Height) / 2#
        End If
    End If
    On Error GoTo 0
End Sub

Sub AbrirRelatorios()
    If Trim(ModSeguranca.vUsuarioAtivo) = "" Then
        Call ModSeguranca.InicializarSessaoPadrao
    End If
    FormRelatorios.Show
End Sub

Sub InicializarFormRelatorios()
    bBloqueiaFiltro = True
    
    If Trim(ModSeguranca.vUsuarioAtivo) = "" Then
        Call ModSeguranca.InicializarSessaoPadrao
    End If
    Call ModSeguranca.AtualizarBadgesFormsAbertos
    Call CarregarLogoEmImage(FormRelatorios.ImgLogo)
    Call ModSeguranca.ConfigurarPermissoesRelatorios
    
    With FormRelatorios
        .LstVendas.Clear
        .LstVendas.ColumnCount = 9
        .LstVendas.ColumnWidths = "45 pt;60 pt;135 pt;80 pt;35 pt;65 pt;55 pt;65 pt;55 pt"
        
        Dim dtPrimeiroDia As Date
        dtPrimeiroDia = DateSerial(Year(Date), Month(Date), 1)
        .TxtDataIni.Text = Format(dtPrimeiroDia, "dd/mm/yyyy")
        .TxtDataFim.Text = Format(DateSerial(Year(Date), Month(Date) + 1, 0), "dd/mm/yyyy")
        
        .CboMesRef.Clear
        .CboMesRef.AddItem "Este Mês (" & Format(Date, "mm/yyyy") & ")"
        .CboMesRef.AddItem "Mês Anterior (" & Format(DateAdd("m", -1, Date), "mm/yyyy") & ")"
        .CboMesRef.AddItem "Todo o Período"
        
        Dim dictMeses As Object, ultVR As Long, rv As Long, keyYM As Long
        Set dictMeses = CreateObject("Scripting.Dictionary")
        Dim mLoop As Long
        For mLoop = 1 To 12
            keyYM = Year(Date) * 100 + mLoop
            dictMeses(CStr(keyYM)) = keyYM
        Next mLoop
        ultVR = PlanVendas.Cells(PlanVendas.Rows.Count, "A").End(xlUp).Row
        For rv = 2 To ultVR
            If IsDate(PlanVendas.Cells(rv, "B").Value) Then
                Dim dtReg As Date
                dtReg = CDate(PlanVendas.Cells(rv, "B").Value)
                keyYM = Year(dtReg) * 100 + Month(dtReg)
                dictMeses(CStr(keyYM)) = keyYM
            End If
        Next rv
        Dim arrYM() As Long, nYM As Long, idxYM As Long, iYM As Long, jYM As Long, tmpYM As Long, kYM As Variant
        nYM = dictMeses.Count
        ReDim arrYM(1 To nYM)
        idxYM = 1
        For Each kYM In dictMeses.Keys
            arrYM(idxYM) = CLng(dictMeses(kYM))
            idxYM = idxYM + 1
        Next kYM
        For iYM = 1 To nYM - 1
            For jYM = iYM + 1 To nYM
                If arrYM(jYM) > arrYM(iYM) Then
                    tmpYM = arrYM(iYM): arrYM(iYM) = arrYM(jYM): arrYM(jYM) = tmpYM
                End If
            Next jYM
        Next iYM
        For iYM = 1 To nYM
            Dim aItem As Long, mItem As Long
            aItem = arrYM(iYM) \ 100
            mItem = arrYM(iYM) Mod 100
            .CboMesRef.AddItem Format(mItem, "00") & "/" & CStr(aItem) & " - " & ModDashboard.NomeMesPT(mItem)
        Next iYM
        .CboMesRef.AddItem "Personalizado"
        .CboMesRef.ListIndex = 0
        
        .CboStatus.Clear
        .CboStatus.AddItem "Todos"
        .CboStatus.AddItem "Concluída"
        .CboStatus.AddItem "Cancelada"
        .CboStatus.ListIndex = 0
        
        .CboFormaPagto.Clear
        .CboFormaPagto.AddItem "Todas"
        .CboFormaPagto.AddItem "Dinheiro"
        .CboFormaPagto.AddItem "PIX"
        .CboFormaPagto.AddItem "Cartão de Crédito"
        .CboFormaPagto.AddItem "Cartão de Débito"
        .CboFormaPagto.AddItem "Boleto Bancário"
        .CboFormaPagto.ListIndex = 0
        
        .TxtCliente.Text = ""
    End With
    
    bBloqueiaFiltro = False
    Call FiltrarVendas
End Sub

Sub AplicarMesReferenciaRelatorio()
    If bBloqueiaFiltro Then Exit Sub
    Dim sel As String, mSel As Long, aSel As Long, dtRef As Date
    sel = Trim(FormRelatorios.CboMesRef.Text)
    If sel = "" Or sel = "Personalizado" Then Exit Sub
    
    bBloqueiaFiltro = True
    If sel = "Todo o Período" Then
        FormRelatorios.TxtDataIni.Text = ""
        FormRelatorios.TxtDataFim.Text = ""
    Else
        If Left(sel, 8) = "Este Mês" Then
            mSel = Month(Date)
            aSel = Year(Date)
        ElseIf Left(sel, 12) = "Mês Anterior" Then
            dtRef = DateAdd("m", -1, Date)
            mSel = Month(dtRef)
            aSel = Year(dtRef)
        ElseIf Len(sel) >= 7 And mid(sel, 3, 1) = "/" Then
            mSel = CLng(val(Left(sel, 2)))
            aSel = CLng(val(mid(sel, 4, 4)))
        End If
        If mSel >= 1 And mSel <= 12 And aSel >= 2000 Then
            FormRelatorios.TxtDataIni.Text = Format(DateSerial(aSel, mSel, 1), "dd/mm/yyyy")
            FormRelatorios.TxtDataFim.Text = Format(DateSerial(aSel, mSel + 1, 0), "dd/mm/yyyy")
        End If
    End If
    bBloqueiaFiltro = False
    Call FiltrarVendas
End Sub

Sub FiltrarVendas()
    If bBloqueiaFiltro Then Exit Sub
    
    Dim ultLin As Long, r As Long
    ultLin = PlanVendas.Cells(PlanVendas.Rows.Count, "A").End(xlUp).Row
    
    With FormRelatorios
        .LstVendas.Clear
        
        If ultLin < 2 Then
            .TxtQtdVendas.Text = "0"
            .TxtTotalVendido.Text = "R$ 0,00"
            .TxtTotalTaxas.Text = "R$ 0,00"
            .TxtTotalReceber.Text = "R$ 0,00"
            Exit Sub
        End If
        
        Dim fCli As String, fStatus As String, fForma As String
        Dim dtIni As Date, dtFim As Date
        Dim temDtIni As Boolean, temDtFim As Boolean
        
        fCli = Trim(.TxtCliente.Text)
        fStatus = Trim(.CboStatus.Text)
        fForma = Trim(.CboFormaPagto.Text)
        
        If IsDate(.TxtDataIni.Text) Then
            dtIni = CDate(.TxtDataIni.Text)
            temDtIni = True
        End If
        
        If IsDate(.TxtDataFim.Text) Then
            dtFim = CDate(.TxtDataFim.Text)
            temDtFim = True
        End If
        
        Dim totQtd As Long, somaVendido As Double, somaTaxas As Double, somaReceber As Double
        totQtd = 0
        somaVendido = 0
        somaTaxas = 0
        somaReceber = 0
        
        Dim linDest As Long
        linDest = 0
        
        For r = 2 To ultLin
            Dim idV As String, dtV As Date, cliV As String, fpV As String
            Dim parcV As String, totLiqV As Double, taxaPctV As Double, liqRecV As Double, statusV As String
            
            idV = Format(PlanVendas.Cells(r, "A").Value, "0000")
            dtV = CDate(PlanVendas.Cells(r, "B").Value)
            cliV = PlanVendas.Cells(r, "D").Text
            totLiqV = val(Replace(PlanVendas.Cells(r, "G").Value, ",", "."))
            fpV = PlanVendas.Cells(r, "H").Text
            statusV = PlanVendas.Cells(r, "I").Text
            parcV = PlanVendas.Cells(r, "J").Text
            If parcV = "" Then parcV = "1x"
            
            taxaPctV = val(Replace(PlanVendas.Cells(r, "K").Value, ",", "."))
            liqRecV = val(Replace(PlanVendas.Cells(r, "L").Value, ",", "."))
            If liqRecV = 0 Then liqRecV = totLiqV
            
            Dim valorTaxaRS As Double
            valorTaxaRS = totLiqV - liqRecV
            If valorTaxaRS < 0 Then valorTaxaRS = 0
            
            Dim statusNorm As String, fStatusNorm As String
            statusNorm = UCase(ModDashboard.RemoverAcentos(Trim(statusV)))
            fStatusNorm = UCase(ModDashboard.RemoverAcentos(Trim(fStatus)))
            
            Dim passa As Boolean
            passa = True
            
            If fCli <> "" Then
                If InStr(1, cliV, fCli, vbTextCompare) = 0 Then passa = False
            End If
            
            If passa And temDtIni Then
                If Int(dtV) < Int(dtIni) Then passa = False
            End If
            
            If passa And temDtFim Then
                If Int(dtV) > Int(dtFim) Then passa = False
            End If
            
            If passa And fStatus <> "Todos" And fStatus <> "" Then
                If statusNorm <> fStatusNorm Then passa = False
            End If
            
            If passa And fForma <> "Todas" And fForma <> "" Then
                If InStr(1, fpV, fForma, vbTextCompare) = 0 Then passa = False
            End If
            
            If passa Then
                .LstVendas.AddItem
                .LstVendas.List(linDest, 0) = idV
                .LstVendas.List(linDest, 1) = Format(dtV, "dd/mm/yyyy")
                .LstVendas.List(linDest, 2) = cliV
                .LstVendas.List(linDest, 3) = fpV
                .LstVendas.List(linDest, 4) = parcV
                .LstVendas.List(linDest, 5) = Format(totLiqV, "R$ #,##0.00")
                .LstVendas.List(linDest, 6) = Format(taxaPctV, "0.00%")
                .LstVendas.List(linDest, 7) = Format(liqRecV, "R$ #,##0.00")
                .LstVendas.List(linDest, 8) = statusV
                linDest = linDest + 1
                
                If statusNorm = "CONCLUIDA" Then
                    totQtd = totQtd + 1
                    somaVendido = somaVendido + totLiqV
                    somaTaxas = somaTaxas + valorTaxaRS
                    somaReceber = somaReceber + liqRecV
                End If
            End If
        Next r
        
        .TxtQtdVendas.Text = Format(totQtd, "#,##0")
        
        If Not ModSeguranca.EhAdmin() Then
            .TxtTotalVendido.Text = "R$ ***"
            .TxtTotalTaxas.Text = "R$ ***"
            .TxtTotalReceber.Text = "R$ ***"
        Else
            .TxtTotalVendido.Text = Format(somaVendido, "R$ #,##0.00")
            .TxtTotalTaxas.Text = Format(somaTaxas, "R$ #,##0.00")
            .TxtTotalReceber.Text = Format(somaReceber, "R$ #,##0.00")
        End If
    End With
End Sub

Sub AlternarStatusVenda()
    With FormRelatorios
        If .LstVendas.ListIndex = -1 Then
            MsgBox "Selecione uma venda na lista para alterar o status!", vbExclamation, "Atenção"
            Exit Sub
        End If
        
        Dim idSel As Long, statusAtual As String, novoStatus As String
        idSel = val(.LstVendas.List(.LstVendas.ListIndex, 0))
        statusAtual = .LstVendas.List(.LstVendas.ListIndex, 8)
        
        If UCase(ModDashboard.RemoverAcentos(Trim(statusAtual))) = "CONCLUIDA" Then
            novoStatus = "Cancelada"
        Else
            novoStatus = "Concluída"
        End If
        
        If MsgBox("Deseja realmente alterar o status da Venda Nº " & Format(idSel, "0000") & _
                  " de [" & statusAtual & "] para [" & novoStatus & "]?", _
                  vbQuestion + vbYesNo, "Confirmar Alteração de Status") = vbNo Then
            Exit Sub
        End If
        
        Dim linV As Range
        Set linV = PlanVendas.Range("A:A").Find(What:=idSel, LookIn:=xlValues, LookAt:=xlWhole)
        
        If linV Is Nothing Then
            MsgBox "Venda não encontrada na base de dados!", vbCritical, "Erro"
            Exit Sub
        End If
        
        linV.Offset(0, 8).Value = novoStatus
        On Error Resume Next
        Call ModFinanceiro.AtualizarDemonstrativos
        Call ModDashboard.AtualizarDashboard
        On Error GoTo 0
        
        MsgBox "Status da Venda Nº " & Format(idSel, "0000") & " atualizado para [" & novoStatus & "] com sucesso!", _
               vbInformation, "Status Atualizado"
               
        Call FiltrarVendas
    End With
End Sub

Sub GerarRelatorioPDF()
    Dim wsRel As Worksheet
    Set wsRel = PlanRelVendas()
    
    Dim wsCfg As Worksheet
    Set wsCfg = PlanConfig()
    
    wsRel.Cells.Clear
    
    wsRel.PageSetup.Orientation = 2 ' Paisagem
    wsRel.PageSetup.PaperSize = 9   ' A4
    wsRel.PageSetup.Zoom = False
    wsRel.PageSetup.FitToPagesWide = 1
    wsRel.PageSetup.FitToPagesTall = False
    wsRel.PageSetup.PrintTitleRows = "$1:$5"
    wsRel.PageSetup.LeftMargin = Application.InchesToPoints(0.4)
    wsRel.PageSetup.RightMargin = Application.InchesToPoints(0.4)
    wsRel.PageSetup.TopMargin = Application.InchesToPoints(0.5)
    wsRel.PageSetup.BottomMargin = Application.InchesToPoints(0.5)
    
    wsRel.Range("A1:I1").Merge
    wsRel.Range("A1").Value = wsCfg.Range("B3").Value
    wsRel.Range("A1").Font.Size = 14
    wsRel.Range("A1").Font.Bold = True
    wsRel.Range("A1").Font.Name = "Segoe UI"
    wsRel.Range("A1").Interior.Color = 3877150
    wsRel.Range("A1").Font.Color = 16777215
    wsRel.Range("A1").HorizontalAlignment = -4108
    
    wsRel.Range("A2:I2").Merge
    wsRel.Range("A2").Value = "RELATÓRIO GERENCIAL DE VENDAS"
    wsRel.Range("A2").Font.Size = 11
    wsRel.Range("A2").Font.Bold = True
    wsRel.Range("A2").Font.Name = "Segoe UI"
    wsRel.Range("A2").Interior.Color = 5263440
    wsRel.Range("A2").Font.Color = 16777215
    wsRel.Range("A2").HorizontalAlignment = -4108
    
    Dim strFiltros As String
    strFiltros = "Período: " & FormRelatorios.TxtDataIni.Text & " até " & FormRelatorios.TxtDataFim.Text & _
                 " | Status: " & FormRelatorios.CboStatus.Text & _
                 " | Forma: " & FormRelatorios.CboFormaPagto.Text & _
                 " | Emitido por: " & ModSeguranca.vNomeOperador & " em " & Format(Now, "dd/mm/yyyy hh:mm")
                 
    wsRel.Range("A3:I3").Merge
    wsRel.Range("A3").Value = strFiltros
    wsRel.Range("A3").Font.Size = 8.5
    wsRel.Range("A3").Font.Name = "Segoe UI"
    wsRel.Range("A3").HorizontalAlignment = -4108
    
    Call InserirLogoEmPlanilha(wsRel, 15, 6, 75, 40)
    
    Dim headers_rel As Variant
    headers_rel = Array("Nº Venda", "Data", "Cliente", "Forma Pagto", "Parc.", "Total Venda", "Taxa Cartão", "Líq. Receber", "Status")
    Dim col_i As Long
    For col_i = 0 To UBound(headers_rel)
        Dim cellH As Range
        Set cellH = wsRel.Cells(5, col_i + 1)
        cellH.Value = headers_rel(col_i)
        cellH.Font.Bold = True
        cellH.Font.Name = "Segoe UI"
        cellH.Font.Size = 9.5
        cellH.Interior.Color = 3877150
        cellH.Font.Color = 16777215
        cellH.HorizontalAlignment = -4108
    Next col_i
    
    Dim col_widths As Variant
    col_widths = Array(12, 14, 30, 18, 10, 16, 14, 16, 14)
    For col_i = 0 To UBound(col_widths)
        wsRel.Columns(col_i + 1).ColumnWidth = col_widths(col_i)
    Next col_i
    
    Dim linRel As Long, i As Long
    linRel = 6
    
    With FormRelatorios.LstVendas
        If .ListCount = 0 Then
            wsRel.Range("A6:I6").Merge
            wsRel.Range("A6").Value = "Nenhuma venda localizada com os filtros selecionados."
            wsRel.Range("A6").HorizontalAlignment = -4108
            wsRel.Range("A6").Font.Italic = True
            linRel = 7
        Else
            For i = 0 To .ListCount - 1
                wsRel.Cells(linRel, 1).Value = .List(i, 0)
                wsRel.Cells(linRel, 2).Value = .List(i, 1)
                wsRel.Cells(linRel, 3).Value = .List(i, 2)
                wsRel.Cells(linRel, 4).Value = .List(i, 3)
                wsRel.Cells(linRel, 5).Value = .List(i, 4)
                wsRel.Cells(linRel, 6).Value = LimparMoeda(.List(i, 5))
                
                Dim txStr As String
                txStr = Replace(.List(i, 6), "%", "")
                txStr = Replace(txStr, ",", Application.International(xlDecimalSeparator))
                txStr = Replace(txStr, ".", Application.International(xlDecimalSeparator))
                If IsNumeric(txStr) Then
                    wsRel.Cells(linRel, 7).Value = CDbl(txStr) / 100
                Else
                    wsRel.Cells(linRel, 7).Value = 0
                End If
                
                wsRel.Cells(linRel, 8).Value = LimparMoeda(.List(i, 7))
                wsRel.Cells(linRel, 9).Value = .List(i, 8)
                
                wsRel.Cells(linRel, 1).HorizontalAlignment = -4108
                wsRel.Cells(linRel, 2).HorizontalAlignment = -4108
                wsRel.Cells(linRel, 4).HorizontalAlignment = -4108
                wsRel.Cells(linRel, 5).HorizontalAlignment = -4108
                wsRel.Cells(linRel, 9).HorizontalAlignment = -4108
                
                wsRel.Cells(linRel, 6).NumberFormat = """R$ ""#,##0.00"
                wsRel.Cells(linRel, 7).NumberFormat = "0.00%"
                wsRel.Cells(linRel, 8).NumberFormat = """R$ ""#,##0.00"
                
                If i Mod 2 = 1 Then
                    wsRel.Range(wsRel.Cells(linRel, 1), wsRel.Cells(linRel, 9)).Interior.Color = 16119285
                End If
                
                linRel = linRel + 1
            Next i
        End If
    End With
    
    wsRel.Cells(linRel, 1).Value = "TOTAIS:"
    wsRel.Range(wsRel.Cells(linRel, 1), wsRel.Cells(linRel, 5)).Merge
    wsRel.Range(wsRel.Cells(linRel, 1), wsRel.Cells(linRel, 5)).HorizontalAlignment = -4152
    wsRel.Cells(linRel, 1).Font.Bold = True
    
    wsRel.Cells(linRel, 6).Formula = "=SUM(F6:F" & (linRel - 1) & ")"
    wsRel.Cells(linRel, 6).NumberFormat = """R$ ""#,##0.00"
    wsRel.Cells(linRel, 6).Font.Bold = True
    
    wsRel.Cells(linRel, 8).Formula = "=SUM(H6:H" & (linRel - 1) & ")"
    wsRel.Cells(linRel, 8).NumberFormat = """R$ ""#,##0.00"
    wsRel.Cells(linRel, 8).Font.Bold = True
    
    wsRel.Range(wsRel.Cells(linRel, 1), wsRel.Cells(linRel, 9)).Interior.Color = 15132390
    
    Dim rngTabela As Range
    Set rngTabela = wsRel.Range(wsRel.Cells(5, 1), wsRel.Cells(linRel, 9))
    rngTabela.Borders.LineStyle = 1
    rngTabela.Borders.Color = 12632256
    
    Dim pastaRel As String, caminhoPDF As String
    pastaRel = ObterPastaLocalRelatorios()
    caminhoPDF = pastaRel & "\Relatorio_Vendas_" & Format(Now, "yyyymmdd_hhnnss") & ".pdf"
    
    On Error Resume Next
    wsRel.ExportAsFixedFormat Type:=0, _
                             Filename:=caminhoPDF, _
                             Quality:=0, _
                             IncludeDocProperties:=True, _
                             IgnorePrintAreas:=False, _
                             OpenAfterPublish:=(Not modoSilencioso)
                             
    If Err.Number <> 0 Then
        MsgBox "Não foi possível gerar o PDF: " & Err.Description, vbCritical, "Erro de Exportação"
        Err.Clear
    Else
        MsgBox "Relatório Gerencial gerado com sucesso em PDF!" & vbCrLf & vbCrLf & _
               "Arquivo: " & caminhoPDF, vbInformation, "Relatório Emitido"
    End If
    On Error GoTo 0
End Sub

Sub GerarComprovanteVendaPDF()
    With FormRelatorios
        If .LstVendas.ListIndex = -1 Then
            MsgBox "Selecione uma venda na lista para gerar o comprovante!", vbExclamation, "Atenção"
            Exit Sub
        End If
        
        Dim idSel As Long
        idSel = val(.LstVendas.List(.LstVendas.ListIndex, 0))
        Call GerarComprovanteVendaPorID(idSel)
    End With
End Sub

Public Sub GerarComprovanteVendaPorID(ByVal idSel As Long, Optional ByVal modoSilencioso As Boolean = False)
    Dim linV As Range
    Set linV = PlanVendas.Range("A:A").Find(What:=idSel, LookIn:=xlValues, LookAt:=xlWhole)
    If linV Is Nothing Then
        MsgBox "Venda Nº " & Format(idSel, "0000") & " não encontrada!", vbCritical, "Erro"
        Exit Sub
    End If
    
    Dim wsC As Worksheet
    On Error Resume Next
    Set wsC = ThisWorkbook.Sheets("CUPOM_TEMP")
    If wsC Is Nothing Then
        Set wsC = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        wsC.Name = "CUPOM_TEMP"
    Else
        wsC.Cells.Clear
        Dim shpItem As Shape
        For Each shpItem In wsC.Shapes
            shpItem.Delete
        Next shpItem
    End If
    On Error GoTo 0
    
    wsC.PageSetup.Orientation = 1
    wsC.PageSetup.PaperSize = 9
    wsC.PageSetup.Zoom = False
    wsC.PageSetup.FitToPagesWide = 1
    wsC.PageSetup.FitToPagesTall = 1
    
    Dim wsCfg As Worksheet
    Set wsCfg = PlanConfig()
    
    Call InserirLogoEmPlanilha(wsC, 18, 8, 65, 36)
    
    wsC.Range("A1:E1").Merge
    wsC.Range("A1").Value = wsCfg.Range("B3").Value
    wsC.Range("A1").Font.Size = 13
    wsC.Range("A1").Font.Bold = True
    wsC.Range("A1").HorizontalAlignment = -4108
    
    wsC.Range("A2:E2").Merge
    wsC.Range("A2").Value = "CNPJ: " & wsCfg.Range("B4").Text & " - Tel: " & wsCfg.Range("B5").Text
    wsC.Range("A2").Font.Size = 9
    wsC.Range("A2").HorizontalAlignment = -4108
    
    wsC.Range("A3:E3").Merge
    wsC.Range("A3").Value = wsCfg.Range("B7").Text & " - " & wsCfg.Range("B8").Text
    wsC.Range("A3").Font.Size = 9
    wsC.Range("A3").HorizontalAlignment = -4108
    
    wsC.Range("A4:E4").Merge
    wsC.Range("A4").Value = "--------------------------------------------------------------------------------------------------"
    wsC.Range("A4").HorizontalAlignment = -4108
    
    wsC.Range("A5:E5").Merge
    wsC.Range("A5").Value = "COMPROVANTE DE VENDA Nº " & Format(idSel, "0000")
    wsC.Range("A5").Font.Size = 11
    wsC.Range("A5").Font.Bold = True
    wsC.Range("A5").HorizontalAlignment = -4108
    
    wsC.Cells(6, 1).Value = "Data: " & Format(linV.Offset(0, 1).Value, "dd/mm/yyyy")
    wsC.Cells(6, 4).Value = "Status: " & linV.Offset(0, 8).Value
    wsC.Range("A7:E7").Merge
    wsC.Cells(7, 1).Value = "Cliente: " & linV.Offset(0, 3).Value & " (Cód: " & linV.Offset(0, 2).Value & ")"
    
    Dim opNome As String
    opNome = Trim(linV.Offset(0, 12).Text)
    If opNome = "" Then opNome = "Atendimento Geral"
    wsC.Range("A8:E8").Merge
    wsC.Cells(8, 1).Value = "Atendido por: " & opNome
    wsC.Cells(8, 1).Font.Italic = True
    wsC.Cells(8, 1).Font.Bold = True
    wsC.Cells(8, 1).Font.Size = 9
    
    wsC.Cells(10, 1).Value = "Item"
    wsC.Cells(10, 2).Value = "Descrição do Produto"
    wsC.Cells(10, 3).Value = "Preço Unit."
    wsC.Cells(10, 4).Value = "Qtd"
    wsC.Cells(10, 5).Value = "Subtotal"
    wsC.Range("A10:E10").Font.Bold = True
    wsC.Range("A10:E10").Interior.Color = 3877150
    wsC.Range("A10:E10").Font.Color = 16777215
    
    Dim ultLinI As Long, rI As Long, linItemC As Long, itemNum As Long
    ultLinI = PlanItens.Cells(PlanItens.Rows.Count, "A").End(xlUp).Row
    linItemC = 11
    itemNum = 1
    
    For rI = 2 To ultLinI
        If PlanItens.Cells(rI, "B").Value = idSel Then
            wsC.Cells(linItemC, 1).Value = itemNum
            wsC.Cells(linItemC, 2).Value = PlanItens.Cells(rI, "D").Value
            wsC.Cells(linItemC, 3).Value = PlanItens.Cells(rI, "E").Value
            wsC.Cells(linItemC, 4).Value = PlanItens.Cells(rI, "F").Value
            wsC.Cells(linItemC, 5).Value = PlanItens.Cells(rI, "G").Value
            
            wsC.Cells(linItemC, 3).NumberFormat = """R$ ""#,##0.00"
            wsC.Cells(linItemC, 5).NumberFormat = """R$ ""#,##0.00"
            itemNum = itemNum + 1
            linItemC = linItemC + 1
        End If
    Next rI
    
    linItemC = linItemC + 1
    wsC.Cells(linItemC, 4).Value = "TOTAL BRUTO:"
    wsC.Cells(linItemC, 5).Value = linV.Offset(0, 4).Value
    wsC.Cells(linItemC, 5).NumberFormat = """R$ ""#,##0.00"
    
    Dim vDescCup As Double, vAcrescCup As Double
    vDescCup = ConverterParaDouble(linV.Offset(0, 5).Value)
    vAcrescCup = ConverterParaDouble(linV.Offset(0, 17).Value)
    If vAcrescCup = 0 And vDescCup < 0 Then
        vAcrescCup = Abs(vDescCup)
        vDescCup = 0#
    End If
    linItemC = linItemC + 1
    wsC.Cells(linItemC, 4).Value = "DESCONTO:"
    wsC.Cells(linItemC, 5).Value = vDescCup
    wsC.Cells(linItemC, 5).NumberFormat = """R$ ""#,##0.00"
    If vAcrescCup > 0 Then
        linItemC = linItemC + 1
        wsC.Cells(linItemC, 4).Value = "ACRÉSCIMO CARTÃO:"
        wsC.Cells(linItemC, 5).Value = vAcrescCup
        wsC.Cells(linItemC, 5).NumberFormat = """R$ ""#,##0.00"
    End If
    
    linItemC = linItemC + 1
    wsC.Cells(linItemC, 4).Value = "TOTAL PAGO:"
    wsC.Cells(linItemC, 5).Value = linV.Offset(0, 6).Value
    wsC.Cells(linItemC, 5).NumberFormat = """R$ ""#,##0.00"
    wsC.Range(wsC.Cells(linItemC, 4), wsC.Cells(linItemC, 5)).Font.Bold = True
    
    Dim wsPagC As Worksheet
    On Error Resume Next
    Set wsPagC = ThisWorkbook.Sheets("PAGAMENTOS_VENDA")
    On Error GoTo 0
    Dim temPagtoSeg As Boolean
    temPagtoSeg = False
    If Not wsPagC Is Nothing Then
        Dim ultPagC As Long, rP As Long
        ultPagC = wsPagC.Cells(wsPagC.Rows.Count, "A").End(xlUp).Row
        For rP = 2 To ultPagC
            If val(wsPagC.Cells(rP, "B").Value) = idSel Then
                If Not temPagtoSeg Then
                    linItemC = linItemC + 1
                    wsC.Range(wsC.Cells(linItemC, 1), wsC.Cells(linItemC, 5)).Merge
                    wsC.Cells(linItemC, 1).Value = "Detalhamento de Pagamentos:"
                    wsC.Cells(linItemC, 1).Font.Bold = True
                    temPagtoSeg = True
                End If
                linItemC = linItemC + 1
                wsC.Range(wsC.Cells(linItemC, 1), wsC.Cells(linItemC, 5)).Merge
                wsC.Cells(linItemC, 1).Value = "  • " & wsPagC.Cells(rP, "C").Text & " (" & wsPagC.Cells(rP, "E").Text & "): " & _
                                               Format(ConverterParaDouble(wsPagC.Cells(rP, "D").Value), "R$ #,##0.00") & _
                                               " | " & IIf(UCase(Trim(wsPagC.Cells(rP, "I").Text)) = "SIM", "Com NF-e", "Sem NF-e")
                wsC.Cells(linItemC, 1).Font.Italic = True
            End If
        Next rP
    End If
    If Not temPagtoSeg Then
        linItemC = linItemC + 1
        wsC.Range(wsC.Cells(linItemC, 1), wsC.Cells(linItemC, 5)).Merge
        wsC.Cells(linItemC, 1).Value = "Forma de Pagamento: " & linV.Offset(0, 7).Value & " (" & linV.Offset(0, 9).Value & ")"
        wsC.Cells(linItemC, 1).Font.Italic = True
    End If
    
    linItemC = linItemC + 2
    wsC.Range(wsC.Cells(linItemC, 1), wsC.Cells(linItemC, 5)).Merge
    wsC.Cells(linItemC, 1).Value = wsCfg.Range("B9").Value
    wsC.Cells(linItemC, 1).HorizontalAlignment = -4108
    wsC.Cells(linItemC, 1).Font.Bold = True
    
    wsC.Columns.AutoFit
    
    Dim pastaRel As String, caminhoPDF As String
    pastaRel = ObterPastaLocalRelatorios()
    caminhoPDF = pastaRel & "\Comprovante_Venda_" & Format(idSel, "0000") & ".pdf"
    
    On Error Resume Next
    wsC.ExportAsFixedFormat Type:=0, _
                            Filename:=caminhoPDF, _
                            Quality:=0, _
                            IncludeDocProperties:=True, _
                            IgnorePrintAreas:=False, _
                            OpenAfterPublish:=(Not modoSilencioso)
                            
    If Err.Number <> 0 Then
        MsgBox "Não foi possível gerar o comprovante em PDF: " & Err.Description, vbCritical, "Erro de Exportação"
        Err.Clear
    Else
        If Not modoSilencioso Then
            MsgBox "Comprovante de Venda gerado com sucesso em PDF!" & vbCrLf & vbCrLf & _
                   "• Operador: " & opNome & vbCrLf & _
                   "• Arquivo: " & caminhoPDF, vbInformation, "Comprovante Emitido"
        End If
    End If
    On Error GoTo 0
                            
    Application.DisplayAlerts = False
    wsC.Delete
    Application.DisplayAlerts = True
End Sub

' =============================================================================
' EMISSÃO AUTOMÁTICA DE CONTRATO DE PRESTAÇÃO DE SERVIÇOS (PDF + .XLSX OPCIONAL)
' =============================================================================
Private Function ValorOuTraco(ByVal s As String, Optional ByVal traco As String = "__________________") As String
    If Trim(s) = "" Then
        ValorOuTraco = traco
    Else
        ValorOuTraco = Trim(s)
    End If
End Function

Private Function LerConfigCampo(ByVal wsCfg As Worksheet, ByVal chave As String, Optional ByVal padrao As String = "") As String
    On Error Resume Next
    Dim c As Range
    Set c = wsCfg.Range("A:A").Find(What:=chave, LookIn:=xlValues, LookAt:=xlWhole)
    If Not c Is Nothing Then
        LerConfigCampo = Trim(c.Offset(0, 1).Text)
    Else
        LerConfigCampo = padrao
    End If
    On Error GoTo 0
End Function

Private Sub SubstituirEmPlanilha(ByVal ws As Worksheet, ByVal token As String, ByVal valor As String)
    Dim rng As Range, cel As Range
    Set rng = ws.UsedRange
    For Each cel In rng.Cells
        If Not IsEmpty(cel.Value) And VarType(cel.Value) = vbString Then
            If InStr(1, cel.Value, token, vbTextCompare) > 0 Then
                cel.Value = Replace(cel.Value, token, valor, 1, -1, vbTextCompare)
            End If
        End If
    Next cel
End Sub

Private Sub AjustarAlturaLinhaTexto(ByVal ws As Worksheet, ByVal numLin As Long, ByVal charsPorLinha As Long, ByVal alturaLinhaPt As Double, ByVal minAltura As Double)
    Dim txt As String
    txt = CStr(ws.Cells(numLin, 1).Value)
    If txt = "" Then Exit Sub
    Dim paragrafos() As String, p As Variant
    Dim totalLinhas As Long
    totalLinhas = 0
    paragrafos = Split(Replace(txt, vbCrLf, vbLf), vbLf)
    For Each p In paragrafos
        If Len(CStr(p)) = 0 Then
            totalLinhas = totalLinhas + 1
        Else
            totalLinhas = totalLinhas + Int((Len(CStr(p)) - 1) / charsPorLinha) + 1
        End If
    Next p
    Dim hCalc As Double
    hCalc = (totalLinhas * alturaLinhaPt) + 8
    If hCalc < minAltura Then hCalc = minAltura
    ws.Rows(numLin).RowHeight = hCalc
End Sub

Public Sub GerarContratoVendaPDF()
    With FormRelatorios
        If .LstVendas.ListIndex = -1 Then
            MsgBox "Selecione uma venda na lista para emitir o contrato!", vbExclamation, "Emitir Contrato"
            Exit Sub
        End If
        
        Dim idSel As Long
        idSel = val(.LstVendas.List(.LstVendas.ListIndex, 0))
        Call GerarContratoVendaPorID(idSel)
    End With
End Sub

Public Sub GerarContratoVendaPorID(ByVal idSel As Long, _
                                   Optional ByVal prazoDireto As Long = 0, _
                                   Optional ByVal salvarXlsxDireto As Long = -1, _
                                   Optional ByVal modoSilencioso As Boolean = False, _
                                   Optional ByVal unidadeDireta As String = "M")
    Dim wsMod As Worksheet
    On Error Resume Next
    Set wsMod = ThisWorkbook.Sheets("CONTRATO_MODELO")
    On Error GoTo 0
    
    If wsMod Is Nothing Then
        If Not modoSilencioso Then
            MsgBox "Aba modelo 'CONTRATO_MODELO' não encontrada na planilha!", vbCritical, "Emitir Contrato"
        End If
        Exit Sub
    End If
    
    Dim linV As Range
    Set linV = PlanVendas.Range("A:A").Find(What:=idSel, LookIn:=xlValues, LookAt:=xlWhole)
    If linV Is Nothing Then
        If Not modoSilencioso Then
            MsgBox "Venda Nº " & Format(idSel, "0000") & " não encontrada!", vbCritical, "Emitir Contrato"
        End If
        Exit Sub
    End If
    
    Dim dtEmissaoBase As Date
    If IsDate(linV.Offset(0, 1).Value) Then
        dtEmissaoBase = CDate(linV.Offset(0, 1).Value)
    Else
        dtEmissaoBase = Date
    End If
    
    ' 1) Selecionar prazo de vigência em Dias (ex: 45 dias, 50 dias) ou Meses (ex: 1, 3, 6, 12 meses)
    Dim prazoQtd As Long, prazoUnidade As String, vigenciaTexto As String
    If prazoDireto > 0 Then
        prazoQtd = prazoDireto
        prazoUnidade = IIf(UCase(Left(Trim(unidadeDireta), 1)) = "D", "D", "M")
    Else
        gVigenciaConfirmada = False
        gVigenciaIdVenda = idSel
        gVigenciaDataBase = dtEmissaoBase
        FormVigenciaContrato.Show
        If Not gVigenciaConfirmada Then Exit Sub
        prazoQtd = gVigenciaQtd
        prazoUnidade = IIf(UCase(Left(Trim(gVigenciaUnidade), 1)) = "D", "D", "M")
    End If
    
    If prazoUnidade = "D" Then
        vigenciaTexto = CStr(prazoQtd) & IIf(prazoQtd = 1, " dia", " dias")
    Else
        vigenciaTexto = CStr(prazoQtd) & IIf(prazoQtd = 1, " mês", " meses")
    End If
    
    Dim visOrig As XlSheetVisibility
    visOrig = wsMod.Visible
    Dim wsTmp As Worksheet
    Dim abaAtivaOrig As Worksheet
    On Error Resume Next
    Set abaAtivaOrig = ThisWorkbook.ActiveSheet
    On Error GoTo 0
    
    On Error GoTo TrataErroContrato
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    
    ' Remover eventual temporária anterior
    Dim wsOld As Worksheet
    On Error Resume Next
    Set wsOld = ThisWorkbook.Sheets("CONTRATO_TEMP")
    If Not wsOld Is Nothing Then wsOld.Delete
    On Error GoTo TrataErroContrato
    
    ' Copiar aba modelo com segurança mesmo se estiver VeryHidden (sempre antes de INÍCIO, que é visível)
    wsMod.Visible = xlSheetVisible
    wsMod.Copy Before:=ThisWorkbook.Sheets("INÍCIO")
    Set wsTmp = ThisWorkbook.ActiveSheet
    wsTmp.Name = "CONTRATO_TEMP"
    wsMod.Visible = visOrig
    
    ' Ler dados da empresa (CONFIG)
    Dim wsCfg As Worksheet
    Set wsCfg = PlanConfig()
    Dim razaoEmp As String, fantEmp As String, cnpjEmp As String
    Dim telEmp As String, emailEmp As String, endEmp As String, cidEmp As String
    razaoEmp = LerConfigCampo(wsCfg, "RAZAO_SOCIAL", "VIVABEN INSTITUTO DE ESTÉTICA E SAÚDE LTDA.")
    fantEmp = LerConfigCampo(wsCfg, "NOME_FANTASIA", "INSTITUTO VIVABEN")
    cnpjEmp = LerConfigCampo(wsCfg, "CNPJ", "69.029.862/0001-43")
    telEmp = LerConfigCampo(wsCfg, "TELEFONE", "(61) 98124-0210")
    emailEmp = LerConfigCampo(wsCfg, "EMAIL", "vivabenacademy@gmail.com")
    endEmp = LerConfigCampo(wsCfg, "ENDERECO", "QND 25, Lote 3, Taguatinga Norte")
    cidEmp = LerConfigCampo(wsCfg, "CIDADE_UF", "Brasília/DF, CEP 72.120-250")
    
    ' Ler dados da venda
    Dim dtVenda As Date, dtValidade As Date
    If IsDate(linV.Offset(0, 1).Value) Then
        dtVenda = CDate(linV.Offset(0, 1).Value)
    Else
        dtVenda = Date
    End If
    If prazoUnidade = "D" Then
        dtValidade = DateAdd("d", prazoQtd, dtVenda)
    Else
        dtValidade = DateAdd("m", prazoQtd, dtVenda)
    End If
    
    Dim idCli As String, nomeCli As String
    idCli = Trim(linV.Offset(0, 2).Text)
    nomeCli = Trim(linV.Offset(0, 3).Text)
    
    Dim totBruto As Double, totDesc As Double, totLiq As Double
    totBruto = ConverterParaDouble(linV.Offset(0, 4).Value)
    totDesc = ConverterParaDouble(linV.Offset(0, 5).Value)
    totLiq = ConverterParaDouble(linV.Offset(0, 6).Value)
    
    Dim formaPagto As String, parcelas As String
    formaPagto = Trim(linV.Offset(0, 7).Text)
    parcelas = Trim(linV.Offset(0, 9).Text)
    If parcelas = "" Then parcelas = "1x"
    ' Se houver múltiplos pagamentos em PAGAMENTOS_VENDA, compõe descrição completa para o contrato
    Dim wsPagK As Worksheet
    On Error Resume Next
    Set wsPagK = ThisWorkbook.Sheets("PAGAMENTOS_VENDA")
    On Error GoTo TrataErroContrato
    If Not wsPagK Is Nothing Then
        Dim ultPagK As Long, rK As Long, qtdPagK As Long, descContratoPag As String
        ultPagK = wsPagK.Cells(wsPagK.Rows.Count, "A").End(xlUp).Row
        qtdPagK = 0: descContratoPag = ""
        For rK = 2 To ultPagK
            If val(wsPagK.Cells(rK, "B").Value) = idSel Then
                qtdPagK = qtdPagK + 1
                If descContratoPag <> "" Then descContratoPag = descContratoPag & " + "
                descContratoPag = descContratoPag & wsPagK.Cells(rK, "C").Text & " " & wsPagK.Cells(rK, "E").Text & _
                                  " (" & Format(ConverterParaDouble(wsPagK.Cells(rK, "D").Value), "R$ #,##0.00") & ")"
            End If
        Next rK
        If qtdPagK > 1 Then
            formaPagto = descContratoPag
            parcelas = "pagamento misto"
        End If
    End If
    
    ' Ler dados completos do cliente (CLIENTES A..N) por busca direta (100% imune a formato/deslocamento)
    Dim wsCli As Worksheet
    Set wsCli = PlanClientes()
    Dim ultCli As Long, rC As Long, rCliAchado As Long
    ultCli = wsCli.Cells(wsCli.Rows.Count, "A").End(xlUp).Row
    rCliAchado = 0
    If idCli <> "" Then
        For rC = 2 To ultCli
            If Trim(wsCli.Cells(rC, "A").Text) = idCli Or val(wsCli.Cells(rC, "A").Value) = val(idCli) Then
                rCliAchado = rC
                Exit For
            End If
        Next rC
    End If
    If rCliAchado = 0 And nomeCli <> "" Then
        For rC = 2 To ultCli
            If UCase(Trim(wsCli.Cells(rC, "B").Text)) = UCase(nomeCli) Then
                rCliAchado = rC
                Exit For
            End If
        Next rC
    End If
    
    Dim cpfCli As String, telCli As String, emailCli As String, endCli As String
    Dim bairroCli As String, dtNascCli As String, rgCli As String, orgaoCli As String
    Dim cepCli As String, profCli As String, estCivCli As String
    
    If rCliAchado > 0 Then
        If Trim(wsCli.Cells(rCliAchado, "B").Text) <> "" Then nomeCli = Trim(wsCli.Cells(rCliAchado, "B").Text)
        cpfCli = Trim(wsCli.Cells(rCliAchado, "C").Text)
        telCli = Trim(wsCli.Cells(rCliAchado, "D").Text)
        emailCli = Trim(wsCli.Cells(rCliAchado, "E").Text)
        endCli = Trim(wsCli.Cells(rCliAchado, "F").Text)
        bairroCli = Trim(wsCli.Cells(rCliAchado, "G").Text)
        dtNascCli = Trim(wsCli.Cells(rCliAchado, "H").Text)
        rgCli = Trim(wsCli.Cells(rCliAchado, "J").Text)
        orgaoCli = Trim(wsCli.Cells(rCliAchado, "K").Text)
        cepCli = Trim(wsCli.Cells(rCliAchado, "L").Text)
        profCli = Trim(wsCli.Cells(rCliAchado, "M").Text)
        estCivCli = Trim(wsCli.Cells(rCliAchado, "N").Text)
    End If
    
    Dim endCompletoCli As String
    If endCli <> "" And bairroCli <> "" Then
        endCompletoCli = endCli & ", Bairro " & bairroCli
    ElseIf endCli <> "" Then
        endCompletoCli = endCli
    ElseIf bairroCli <> "" Then
        endCompletoCli = "Bairro " & bairroCli
    Else
        endCompletoCli = "________________________________________"
    End If
    
    ' Inserir logotipo da clínica estritamente contida dentro da área $A$1:$A$3 (sem sobrepor o título)
    Dim boxLogoW As Double, boxLogoH As Double
    boxLogoW = wsTmp.Range("A1").Width - 6#
    boxLogoH = wsTmp.Range("A1:A3").Height - 8#
    If boxLogoW < 30# Then boxLogoW = 30#
    If boxLogoH < 24# Then boxLogoH = 24#
    Call InserirLogoEmPlanilha(wsTmp, 3#, 4#, boxLogoW, boxLogoH)
    
    ' Substituir todos os placeholders
    Call SubstituirEmPlanilha(wsTmp, "{{ID_VENDA}}", Format(idSel, "0000"))
    Call SubstituirEmPlanilha(wsTmp, "{{DATA_VENDA}}", Format(dtVenda, "dd/mm/yyyy"))
    Call SubstituirEmPlanilha(wsTmp, "{{DATA_EXTENSO}}", DataPorExtensoPT(dtVenda))
    Call SubstituirEmPlanilha(wsTmp, "{{VIGENCIA_TEXTO}}", vigenciaTexto)
    Call SubstituirEmPlanilha(wsTmp, "{{PRAZO_MESES}} meses", vigenciaTexto)
    Call SubstituirEmPlanilha(wsTmp, "{{PRAZO_MESES}}", CStr(prazoQtd))
    Call SubstituirEmPlanilha(wsTmp, "{{DATA_VALIDADE}}", Format(dtValidade, "dd/mm/yyyy"))
    
    Call SubstituirEmPlanilha(wsTmp, "{{RAZAO_SOCIAL}}", razaoEmp)
    Call SubstituirEmPlanilha(wsTmp, "{{NOME_FANTASIA}}", fantEmp)
    Call SubstituirEmPlanilha(wsTmp, "{{CNPJ_EMPRESA}}", cnpjEmp)
    Call SubstituirEmPlanilha(wsTmp, "{{TELEFONE_EMPRESA}}", telEmp)
    Call SubstituirEmPlanilha(wsTmp, "{{EMAIL_EMPRESA}}", emailEmp)
    Call SubstituirEmPlanilha(wsTmp, "{{ENDERECO_EMPRESA}}", endEmp)
    Call SubstituirEmPlanilha(wsTmp, "{{CIDADE_UF_EMPRESA}}", cidEmp)
    
    Call SubstituirEmPlanilha(wsTmp, "{{NOME_CLIENTE}}", ValorOuTraco(nomeCli, "____________________________________"))
    Call SubstituirEmPlanilha(wsTmp, "{{CPF_CLIENTE}}", ValorOuTraco(cpfCli, "___.___.___-__"))
    Call SubstituirEmPlanilha(wsTmp, "{{RG_CLIENTE}}", ValorOuTraco(rgCli, "_____________"))
    Call SubstituirEmPlanilha(wsTmp, "{{ORGAO_EMISSOR}}", ValorOuTraco(orgaoCli, "______"))
    Call SubstituirEmPlanilha(wsTmp, "{{DATA_NASC}}", ValorOuTraco(dtNascCli, "__/__/____"))
    Call SubstituirEmPlanilha(wsTmp, "{{ESTADO_CIVIL}}", ValorOuTraco(estCivCli, "_____________"))
    Call SubstituirEmPlanilha(wsTmp, "{{PROFISSAO}}", ValorOuTraco(profCli, "__________________"))
    Call SubstituirEmPlanilha(wsTmp, "{{ENDERECO_COMPLETO}}", endCompletoCli)
    Call SubstituirEmPlanilha(wsTmp, "{{CEP_CLIENTE}}", ValorOuTraco(cepCli, "_____-___"))
    Call SubstituirEmPlanilha(wsTmp, "{{EMAIL_CLIENTE}}", ValorOuTraco(emailCli, "__________________________"))
    Call SubstituirEmPlanilha(wsTmp, "{{TELEFONE_CLIENTE}}", ValorOuTraco(telCli, "(__) _____-____"))
    
    Dim totAcresc As Double
    totAcresc = ConverterParaDouble(linV.Offset(0, 17).Value)
    If totAcresc = 0 And totDesc < 0 Then
        totAcresc = Abs(totDesc)
        totDesc = 0#
    End If
    Dim detalheAjusteContrato As String
    If totDesc > 0 And totAcresc > 0 Then
        detalheAjusteContrato = "Valor Bruto: R$ " & Format(totBruto, "#,##0.00") & _
                                " | Desconto Comercial: - R$ " & Format(totDesc, "#,##0.00") & _
                                " | Encargos de Parcelamento (Lei nº 13.455/2017): + R$ " & Format(totAcresc, "#,##0.00")
    ElseIf totAcresc > 0 Then
        detalheAjusteContrato = "Valor Base dos Procedimentos/Produtos: R$ " & Format(totBruto, "#,##0.00") & _
                                " | Encargo / Acréscimo de Parcelamento no Cartão (Lei nº 13.455/2017): + R$ " & Format(totAcresc, "#,##0.00")
    ElseIf totDesc > 0 Then
        detalheAjusteContrato = "Valor Bruto: R$ " & Format(totBruto, "#,##0.00") & _
                                " | Desconto Concedido: R$ " & Format(totDesc, "#,##0.00")
    Else
        detalheAjusteContrato = "Valor Base dos Procedimentos/Produtos: R$ " & Format(totBruto, "#,##0.00") & " | Sem acréscimos"
    End If
    Call SubstituirEmPlanilha(wsTmp, "{{DETALHE_AJUSTE_CONTRATO}}", detalheAjusteContrato)
    Call SubstituirEmPlanilha(wsTmp, "{{TOTAL_BRUTO}}", Format(totBruto, "#,##0.00"))
    Call SubstituirEmPlanilha(wsTmp, "{{DESCONTO}}", Format(totDesc, "#,##0.00"))
    Call SubstituirEmPlanilha(wsTmp, "{{TOTAL_LIQUIDO}}", Format(totLiq, "#,##0.00"))
    Call SubstituirEmPlanilha(wsTmp, "{{FORMA_PAGTO}}", formaPagto)
    Call SubstituirEmPlanilha(wsTmp, "{{PARCELAS}}", parcelas)
    
    ' Preencher tabela dinâmica de itens no marcador {{TABELA_ITENS}}
    Dim celMarcador As Range
    Set celMarcador = wsTmp.Cells.Find(What:="{{TABELA_ITENS}}", LookIn:=xlValues, LookAt:=xlPart)
    
    If Not celMarcador Is Nothing Then
        Dim linTab As Long
        linTab = celMarcador.Row
        
        ' Coletar itens da venda
        Dim wsIt As Worksheet
        Set wsIt = PlanItens()
        Dim ultI As Long, rI As Long, qtdEncontrados As Long
        ultI = wsIt.Cells(wsIt.Rows.Count, "A").End(xlUp).Row
        qtdEncontrados = 0
        For rI = 2 To ultI
            If val(wsIt.Cells(rI, "B").Value) = idSel Then
                qtdEncontrados = qtdEncontrados + 1
            End If
        Next rI
        
        If qtdEncontrados > 1 Then
            Dim kIns As Long
            For kIns = 1 To qtdEncontrados - 1
                wsTmp.Rows(linTab + 1).Insert Shift:=xlDown
            Next kIns
        End If
        
        Dim idxItem As Long
        idxItem = 0
        If qtdEncontrados = 0 Then
            wsTmp.Range(wsTmp.Cells(linTab, 1), wsTmp.Cells(linTab, 6)).UnMerge
            wsTmp.Range(wsTmp.Cells(linTab, 1), wsTmp.Cells(linTab, 6)).Merge
            wsTmp.Cells(linTab, 1).Value = "Conforme protocolo descrito no registro da Venda Nº " & Format(idSel, "0000") & "."
            wsTmp.Rows(linTab).RowHeight = 20
        Else
            For rI = 2 To ultI
                If val(wsIt.Cells(rI, "B").Value) = idSel Then
                    Dim rCur As Long
                    rCur = linTab + idxItem
                    wsTmp.Range(wsTmp.Cells(rCur, 1), wsTmp.Cells(rCur, 6)).UnMerge
                    wsTmp.Range(wsTmp.Cells(rCur, 2), wsTmp.Cells(rCur, 3)).Merge
                    
                    wsTmp.Cells(rCur, 1).Value = Format(idxItem + 1, "00")
                    wsTmp.Cells(rCur, 2).Value = Trim(wsIt.Cells(rI, "D").Text)
                    wsTmp.Cells(rCur, 4).Value = ConverterParaDouble(wsIt.Cells(rI, "F").Value)
                    wsTmp.Cells(rCur, 5).Value = ConverterParaDouble(wsIt.Cells(rI, "E").Value)
                    wsTmp.Cells(rCur, 6).Value = ConverterParaDouble(wsIt.Cells(rI, "G").Value)
                    
                    With wsTmp.Range(wsTmp.Cells(rCur, 1), wsTmp.Cells(rCur, 6))
                        .Font.Name = "Segoe UI"
                        .Font.Size = 9.5
                        .Font.Bold = False
                        .Font.Italic = False
                        .Font.Color = RGB(24, 50, 76)
                        .VerticalAlignment = xlCenter
                        .Borders.LineStyle = xlContinuous
                        .Borders.Color = RGB(212, 179, 150)
                        If idxItem Mod 2 = 1 Then
                            .Interior.Color = RGB(250, 248, 244)
                        Else
                            .Interior.Color = RGB(255, 255, 255)
                        End If
                    End With
                    wsTmp.Cells(rCur, 1).HorizontalAlignment = xlCenter
                    wsTmp.Cells(rCur, 2).HorizontalAlignment = xlLeft
                    wsTmp.Cells(rCur, 2).WrapText = True
                    wsTmp.Cells(rCur, 4).HorizontalAlignment = xlCenter
                    wsTmp.Cells(rCur, 4).NumberFormat = "0"
                    wsTmp.Cells(rCur, 5).HorizontalAlignment = xlRight
                    wsTmp.Cells(rCur, 5).NumberFormat = """R$ ""#,##0.00"
                    wsTmp.Cells(rCur, 6).HorizontalAlignment = xlRight
                    wsTmp.Cells(rCur, 6).NumberFormat = """R$ ""#,##0.00"
                    wsTmp.Rows(rCur).RowHeight = 20
                    
                    idxItem = idxItem + 1
                End If
            Next rI
        End If
    End If
    
    ' Ajustar altura dinâmica das linhas de identificação (CONTRATADA / CONTRATANTE) para evitar corte
    Call AjustarAlturaLinhaTexto(wsTmp, 6, 98, 13.5, 42)
    Call AjustarAlturaLinhaTexto(wsTmp, 8, 98, 13.5, 58)
    
    ' Garantir quebra de página limpa antes da CLÁUSULA 5ª (evita título órfão no fim da pág. 1)
    On Error Resume Next
    wsTmp.ResetAllPageBreaks
    Dim celCl5 As Range
    Set celCl5 = wsTmp.Range("A:A").Find(What:="CLÁUSULA 5ª", LookIn:=xlValues, LookAt:=xlPart)
    If Not celCl5 Is Nothing Then
        wsTmp.HPageBreaks.Add Before:=wsTmp.Rows(celCl5.Row)
    End If
    On Error GoTo TrataErroContrato

    ' Garantir área de impressão limpa e rodapé com número da venda
    Dim ultLinTmp As Long
    ultLinTmp = wsTmp.Cells(wsTmp.Rows.Count, 1).End(xlUp).Row + 1
    wsTmp.PageSetup.PrintArea = "A1:F" & ultLinTmp
    wsTmp.PageSetup.LeftFooter = "Instituto Vivaben — Contrato Venda Nº " & Format(idSel, "0000")
    
    ' Nomes de arquivo
    Dim pastaCont As String, nomeBase As String
    Dim caminhoPDF As String, caminhoXLSX As String
    pastaCont = ObterPastaLocalContratos()
    nomeBase = "Contrato_Venda_" & Format(idSel, "0000") & "_" & LimparNomeArquivo(nomeCli)
    caminhoPDF = pastaCont & "\" & nomeBase & ".pdf"
    caminhoXLSX = pastaCont & "\" & nomeBase & ".xlsx"
    
    ' Exportar PDF pronto para imprimir
    wsTmp.ExportAsFixedFormat Type:=0, _
                              Filename:=caminhoPDF, _
                              Quality:=0, _
                              IncludeDocProperties:=True, _
                              IgnorePrintAreas:=False, _
                              OpenAfterPublish:=(Not modoSilencioso)
    
    ' Perguntar se deseja salvar cópia editável em Excel (.xlsx)
    Dim gerarXlsx As Boolean
    If salvarXlsxDireto = 1 Then
        gerarXlsx = True
    ElseIf salvarXlsxDireto = 0 Then
        gerarXlsx = False
    Else
        Application.ScreenUpdating = True
        gerarXlsx = (MsgBox("Contrato em PDF gerado com sucesso!" & vbCrLf & _
                            "Arquivo: " & caminhoPDF & vbCrLf & vbCrLf & _
                            "Deseja salvar também uma cópia EDITÁVEL em Excel (.xlsx) para ajustes pontuais?", _
                            vbQuestion + vbYesNo, "Contrato Emitido") = vbYes)
        Application.ScreenUpdating = False
    End If
    
    If gerarXlsx Then
        wsTmp.Copy
        Dim wbNovo As Workbook
        Set wbNovo = ActiveWorkbook
        wbNovo.Worksheets(1).Name = "Contrato"
        wbNovo.SaveAs Filename:=caminhoXLSX, FileFormat:=51 ' xlOpenXMLWorkbook (.xlsx)
        wbNovo.Close SaveChanges:=False
        
        If Not modoSilencioso Then
            MsgBox "Cópia editável em Excel (.xlsx) salva com sucesso!" & vbCrLf & vbCrLf & _
                   "• PDF: " & caminhoPDF & vbCrLf & _
                   "• Excel (.xlsx): " & caminhoXLSX, vbInformation, "Cópia Editável Salva"
        End If
    End If
    
LimpezaFinalContrato:
    On Error Resume Next
    If Not wsTmp Is Nothing Then wsTmp.Delete
    wsMod.Visible = visOrig
    If Not abaAtivaOrig Is Nothing Then abaAtivaOrig.Activate
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    On Error GoTo 0
    Exit Sub

TrataErroContrato:
    Dim msgErr As String
    msgErr = Err.Description
    On Error Resume Next
    If Not wsTmp Is Nothing Then wsTmp.Delete
    wsMod.Visible = visOrig
    If Not abaAtivaOrig Is Nothing Then abaAtivaOrig.Activate
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    On Error GoTo 0
    If Not modoSilencioso Then
        MsgBox "Erro ao emitir contrato: " & msgErr, vbCritical, "Erro no Contrato"
    End If
End Sub







