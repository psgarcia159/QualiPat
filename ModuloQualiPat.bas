Attribute VB_Name = "ModuloQualiPat"
Option Explicit
'Global XGB_RESPOSTA As Boolean

Sub subAjustaTelaPatrimonio(Formulario As Form)
  'Ajusta os controles das telas
  'A tela deve possuir os seguintes paineis:
  'PanBotoes:
  
  With Formulario
    If (.Width >= 9180) And (.Height >= 5025) Then
      .TDBGrid1.Height = .ScaleHeight - .panGeral.Height
      .panLocalizar.Left = (.panGeral.Width - .panLocalizar.Width) / 2
      .PanBotoes.Left = (.panGeral.Width - .PanBotoes.Width) / 2
    Else
      On Error GoTo RotuloErro
      If .Width < 9180 Then
        .Width = 9180
      Else
        .Height = 5025
      End If
    End If
  End With
  
RotuloErro:
  
End Sub

Function UltimaMovimentacao(XLT_MATERIAL As String, XLD_DATA As Date, XLI_CODMOV As Integer) As Boolean
  Dim XLO_RSULTIMO As ADODB.Recordset
  
  Set XLO_RSULTIMO = Conexao.Execute( _
    "SELECT *" & _
    "FROM ConsPATUltMovimentacao " & _
    "WHERE patr_cd_patrimonio = '" & XLT_MATERIAL & "'" & _
    "  AND pamo_dt_movimentacao = " & FunNuloData(XLD_DATA, NomeSgbd))
  If (XLO_RSULTIMO("UltimaMovimentacao").Value = XLI_CODMOV) Then
    UltimaMovimentacao = True
  Else
    UltimaMovimentacao = False
  End If
End Function
