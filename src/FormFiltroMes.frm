VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} FormFiltroMes 
   Caption         =   "UserForm1"
   ClientHeight    =   2863
   ClientLeft      =   91
   ClientTop       =   406
   ClientWidth     =   4298
   OleObjectBlob   =   "FormFiltroMes.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "FormFiltroMes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub UserForm_Initialize()
    On Error Resume Next
    Me.Width = 310
    Me.Height = 180
    Me.Caption = "Filtrar Dashboard por Mês / Ano"
    On Error GoTo 0

    CboMes.Clear
    CboMes.AddItem "01 - Janeiro"
    CboMes.AddItem "02 - Fevereiro"
    CboMes.AddItem "03 - Março"
    CboMes.AddItem "04 - Abril"
    CboMes.AddItem "05 - Maio"
    CboMes.AddItem "06 - Junho"
    CboMes.AddItem "07 - Julho"
    CboMes.AddItem "08 - Agosto"
    CboMes.AddItem "09 - Setembro"
    CboMes.AddItem "10 - Outubro"
    CboMes.AddItem "11 - Novembro"
    CboMes.AddItem "12 - Dezembro"

    Dim dictAnos As Object
    Set dictAnos = CreateObject("Scripting.Dictionary")
    Dim anoBase As Long
    anoBase = Year(Date)
    Dim y As Long
    For y = anoBase - 1 To anoBase + 1
        dictAnos(CStr(y)) = y
    Next y

    Dim wsV As Worksheet
    On Error Resume Next
    Set wsV = ThisWorkbook.Sheets("VENDAS")
    On Error GoTo 0
    If Not wsV Is Nothing Then
        Dim ultV As Long, r As Long
        ultV = wsV.Cells(wsV.Rows.Count, "A").End(xlUp).Row
        For r = 2 To ultV
            If IsDate(wsV.Cells(r, "B").Value) Then
                y = Year(CDate(wsV.Cells(r, "B").Value))
                If y >= 2000 And y <= 2100 Then
                    dictAnos(CStr(y)) = y
                End If
            End If
        Next r
    End If

    Dim arrAnos() As Long, nAnos As Long, k As Variant, i As Long, j As Long, tmpA As Long
    nAnos = dictAnos.Count
    ReDim arrAnos(1 To nAnos)
    i = 1
    For Each k In dictAnos.Keys
        arrAnos(i) = CLng(dictAnos(k))
        i = i + 1
    Next k
    For i = 1 To nAnos - 1
        For j = i + 1 To nAnos
            If arrAnos(j) < arrAnos(i) Then
                tmpA = arrAnos(i): arrAnos(i) = arrAnos(j): arrAnos(j) = tmpA
            End If
        Next j
    Next i

    CboAno.Clear
    For i = 1 To nAnos
        CboAno.AddItem CStr(arrAnos(i))
    Next i

    Dim mesIni As Long, anoIni As Long
    If UCase(Trim(ModDashboard.gFiltroPeriodo)) = "MES_ESPECIFICO" And ModDashboard.gFiltroMes >= 1 And ModDashboard.gFiltroMes <= 12 And ModDashboard.gFiltroAno > 2000 Then
        mesIni = ModDashboard.gFiltroMes
        anoIni = ModDashboard.gFiltroAno
    ElseIf UCase(Trim(ModDashboard.gFiltroPeriodo)) = "MES_ANTERIOR" Then
        Dim dtAnt As Date
        dtAnt = DateAdd("m", -1, Date)
        mesIni = Month(dtAnt)
        anoIni = Year(dtAnt)
    Else
        mesIni = Month(Date)
        anoIni = Year(Date)
    End If

    If mesIni >= 1 And mesIni <= 12 Then
        CboMes.ListIndex = mesIni - 1
    Else
        CboMes.ListIndex = Month(Date) - 1
    End If
    CboAno.Text = CStr(anoIni)
End Sub

Private Sub BtnEsteMes_Click()
    Dim mAtual As Long, aAtual As Long
    mAtual = Month(Date)
    aAtual = Year(Date)
    Unload Me
    Call ModDashboard.AplicarFiltroMesEspecifico(mAtual, aAtual)
End Sub

Private Sub BtnMesAnterior_Click()
    Dim dtAnt As Date
    dtAnt = DateAdd("m", -1, Date)
    Unload Me
    Call ModDashboard.AplicarFiltroMesEspecifico(Month(dtAnt), Year(dtAnt))
End Sub

Private Sub BtnTodoPeriodo_Click()
    Unload Me
    ModDashboard.gFiltroPeriodo = "GERAL"
    Call ModDashboard.AtualizarDashboard
End Sub

Private Sub BtnAplicar_Click()
    Dim mSel As Long, aSel As Long
    If CboMes.ListIndex >= 0 Then
        mSel = CboMes.ListIndex + 1
    Else
        mSel = val(Left(Trim(CboMes.Text), 2))
    End If
    aSel = CLng(val(Trim(CboAno.Text)))

    If mSel < 1 Or mSel > 12 Then
        MsgBox "Selecione um mês válido (01 a 12).", vbExclamation, "Atenção"
        Exit Sub
    End If
    If aSel < 2000 Or aSel > 2100 Then
        MsgBox "Informe um ano válido com 4 dígitos (ex: 2026).", vbExclamation, "Atenção"
        Exit Sub
    End If

    Unload Me
    Call ModDashboard.AplicarFiltroMesEspecifico(mSel, aSel)
End Sub

Private Sub BtnCancelar_Click()
    Unload Me
End Sub

