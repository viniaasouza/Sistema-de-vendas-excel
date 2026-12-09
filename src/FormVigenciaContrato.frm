VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} FormVigenciaContrato 
   Caption         =   "UserForm1"
   ClientHeight    =   2863
   ClientLeft      =   91
   ClientTop       =   406
   ClientWidth     =   4298
   OleObjectBlob   =   "FormVigenciaContrato.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "FormVigenciaContrato"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private bInit As Boolean

Private Sub UserForm_Initialize()
    bInit = True
    On Error Resume Next
    Me.Width = 320
    Me.Height = 222
    Me.Caption = "Vigência do Contrato"
    On Error GoTo 0

    LblVendaInfo.Caption = "Venda Nº " & Format(ModRelatorios.gVigenciaIdVenda, "0000") & _
                           "  |  Emissão: " & Format(ModRelatorios.gVigenciaDataBase, "dd/mm/yyyy")
    TxtPrazo.Text = "6"
    OptMeses.Value = True
    OptDias.Value = False
    bInit = False
    Call AtualizarPreviewVigencia
End Sub

Private Sub AtualizarPreviewVigencia()
    If bInit Then Exit Sub
    Dim q As Long, unid As String, dtFim As Date, txtUnid As String
    q = CLng(val(Trim(TxtPrazo.Text)))
    If OptDias.Value = True Then
        unid = "d"
        txtUnid = IIf(q = 1, "dia", "dias")
    Else
        unid = "m"
        txtUnid = IIf(q = 1, "mês", "meses")
    End If

    If q < 1 Then
        LblPreview.Caption = "Informe um prazo maior que zero."
    Else
        dtFim = DateAdd(unid, q, ModRelatorios.gVigenciaDataBase)
        LblPreview.Caption = "Vigência: " & q & " " & txtUnid & " (até " & Format(dtFim, "dd/mm/yyyy") & ")"
    End If
End Sub

Private Sub TxtPrazo_Change()
    Call AtualizarPreviewVigencia
End Sub

Private Sub OptDias_Click()
    Call AtualizarPreviewVigencia
End Sub

Private Sub OptMeses_Click()
    Call AtualizarPreviewVigencia
End Sub

Private Sub Btn30D_Click()
    bInit = True: TxtPrazo.Text = "30": OptDias.Value = True: OptMeses.Value = False: bInit = False
    Call AtualizarPreviewVigencia
End Sub

Private Sub Btn45D_Click()
    bInit = True: TxtPrazo.Text = "45": OptDias.Value = True: OptMeses.Value = False: bInit = False
    Call AtualizarPreviewVigencia
End Sub

Private Sub Btn60D_Click()
    bInit = True: TxtPrazo.Text = "60": OptDias.Value = True: OptMeses.Value = False: bInit = False
    Call AtualizarPreviewVigencia
End Sub

Private Sub Btn90D_Click()
    bInit = True: TxtPrazo.Text = "90": OptDias.Value = True: OptMeses.Value = False: bInit = False
    Call AtualizarPreviewVigencia
End Sub

Private Sub Btn3M_Click()
    bInit = True: TxtPrazo.Text = "3": OptMeses.Value = True: OptDias.Value = False: bInit = False
    Call AtualizarPreviewVigencia
End Sub

Private Sub Btn6M_Click()
    bInit = True: TxtPrazo.Text = "6": OptMeses.Value = True: OptDias.Value = False: bInit = False
    Call AtualizarPreviewVigencia
End Sub

Private Sub Btn12M_Click()
    bInit = True: TxtPrazo.Text = "12": OptMeses.Value = True: OptDias.Value = False: bInit = False
    Call AtualizarPreviewVigencia
End Sub

Private Sub BtnGerar_Click()
    Dim q As Long
    q = CLng(val(Trim(TxtPrazo.Text)))
    If OptDias.Value = True Then
        If q < 1 Or q > 1095 Then
            MsgBox "Prazo em dias inválido! Informe um número entre 1 e 1095 dias.", vbExclamation, "Vigência Inválida"
            TxtPrazo.SetFocus
            Exit Sub
        End If
        ModRelatorios.gVigenciaUnidade = "D"
    Else
        If q < 1 Or q > 36 Then
            MsgBox "Prazo em meses inválido! Informe um número entre 1 e 36 meses.", vbExclamation, "Vigência Inválida"
            TxtPrazo.SetFocus
            Exit Sub
        End If
        ModRelatorios.gVigenciaUnidade = "M"
    End If

    ModRelatorios.gVigenciaQtd = q
    ModRelatorios.gVigenciaConfirmada = True
    Unload Me
End Sub

Private Sub BtnCancelar_Click()
    ModRelatorios.gVigenciaConfirmada = False
    Unload Me
End Sub


