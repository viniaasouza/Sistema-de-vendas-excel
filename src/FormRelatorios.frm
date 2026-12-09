VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} FormRelatorios 
   Caption         =   "UserForm1"
   ClientHeight    =   9702.001
   ClientLeft      =   91
   ClientTop       =   406
   ClientWidth     =   12817
   OleObjectBlob   =   "FormRelatorios.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "FormRelatorios"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub UserForm_Initialize()
    Me.Caption = "Consulta e Relatório de Vendas"
    Call ModRelatorios.InicializarFormRelatorios
End Sub

Private Sub BtTrocarOp_Click()
    Call ModSeguranca.TrocarOperador
End Sub

Private Sub BtLogo_Click()
    Call ModRelatorios.SelecionarLogoEmpresa
End Sub

Private Sub BtFiltrar_Click()
    Call ModRelatorios.FiltrarVendas
End Sub

Private Sub TxtCliente_Change()
    Call ModRelatorios.FiltrarVendas
End Sub

Private Sub CboStatus_Change()
    Call ModRelatorios.FiltrarVendas
End Sub

Private Sub CboFormaPagto_Change()
    Call ModRelatorios.FiltrarVendas
End Sub

Private Sub CboMesRef_Change()
    Call ModRelatorios.AplicarMesReferenciaRelatorio
End Sub

Private Sub BtExportarPDF_Click()
    If Not ModSeguranca.EhAdmin() Then
        If Not ModSeguranca.VerificarAutorizacaoAdmin("Exportar Relatório Financeiro Completo para PDF") Then Exit Sub
    End If
    Call ModRelatorios.GerarRelatorioPDF
End Sub

Private Sub BtCupomPDF_Click()
    ' Permitido para Recepção e Administrador
    Call ModRelatorios.GerarComprovanteVendaPDF
End Sub

Private Sub BtFichas_Click()
    With Me.LstVendas
        If .ListIndex < 0 Then
            MsgBox "Selecione uma venda na lista para abrir as Fichas e TCLEs.", vbExclamation, "Fichas e TCLEs"
            Exit Sub
        End If
        Dim idSel As Long
        idSel = val(.List(.ListIndex, 0))
        If idSel > 0 Then Call ModFichas.AbrirFichasParaVenda(idSel)
    End With
End Sub

Private Sub BtContrato_Click()
    ' Permitido para Recepção e Administrador
    Call ModRelatorios.GerarContratoVendaPDF
End Sub

Private Sub BtAlternarStatus_Click()
    If Not ModSeguranca.EhAdmin() Then
        If Not ModSeguranca.VerificarAutorizacaoAdmin("Cancelar ou Reativar Venda") Then Exit Sub
    End If
    Call ModRelatorios.AlternarStatusVenda
End Sub

Private Sub LstVendas_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Call ModRelatorios.GerarComprovanteVendaPDF
End Sub

Private Sub BtFechar_Click()
    Unload Me
End Sub

