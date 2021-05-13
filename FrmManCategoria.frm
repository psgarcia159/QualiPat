VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form FrmManCategoria 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastro de Categorias"
   ClientHeight    =   1680
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7920
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1680
   ScaleWidth      =   7920
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox TxtCategoria 
      BeginProperty DataFormat 
         Type            =   1
         Format          =   """R$ ""#.##0,0000;(""R$ ""#.##0,0000)"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1046
         SubFormatType   =   2
      EndProperty
      Height          =   525
      Left            =   1500
      MaxLength       =   100
      MultiLine       =   -1  'True
      TabIndex        =   2
      Top             =   240
      Width           =   6300
   End
   Begin VB.CommandButton CmdGravar 
      Caption         =   "&Gravar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   2940
      TabIndex        =   1
      Top             =   1260
      Width           =   1170
   End
   Begin VB.CommandButton CmdSairLib 
      Caption         =   "&Sair"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   5520
      TabIndex        =   0
      Top             =   1260
      Width           =   1170
   End
   Begin MSAdodcLib.Adodc DatConta 
      Height          =   330
      Left            =   3180
      Top             =   825
      Visible         =   0   'False
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "DatConta"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSMask.MaskEdBox MskConta 
      Height          =   330
      Left            =   1500
      TabIndex        =   3
      Top             =   825
      Width           =   840
      _ExtentX        =   1482
      _ExtentY        =   582
      _Version        =   393216
      PromptInclude   =   0   'False
      MaxLength       =   7
      PromptChar      =   "_"
   End
   Begin Threed.SSCommand CmdLimparplanoContas 
      Height          =   330
      Left            =   7440
      TabIndex        =   4
      Top             =   825
      Width           =   360
      _Version        =   65536
      _ExtentX        =   635
      _ExtentY        =   582
      _StockProps     =   78
      ForeColor       =   -2147483633
      MouseIcon       =   "FrmManCategoria.frx":0000
      Picture         =   "FrmManCategoria.frx":0452
   End
   Begin MSDataListLib.DataCombo CboPlanoContas 
      Bindings        =   "FrmManCategoria.frx":0564
      Height          =   330
      Left            =   2400
      TabIndex        =   5
      Top             =   825
      Width           =   5040
      _ExtentX        =   8890
      _ExtentY        =   582
      _Version        =   393216
      Style           =   2
      ListField       =   "desccombo"
      BoundColumn     =   "plco_cd_codreduzido"
      Text            =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Courier New"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label Label7 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Descrição :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00400040&
      Height          =   255
      Left            =   300
      TabIndex        =   7
      Top             =   285
      Width           =   1245
   End
   Begin VB.Label LblConta 
      Alignment       =   1  'Right Justify
      Caption         =   "Conta Contábil:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   180
      TabIndex        =   6
      Top             =   885
      Width           =   1320
   End
End
Attribute VB_Name = "FrmManCategoria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit



'Private Sub CboPcr_Click(Area As Integer)
'  If CboPcr.Text <> "" Then
'    DatPcr.Recordset.bookmark = CboPcr.SelectedItem
'    If DatPcr.Recordset.Fields("cere_tx_tipo") <> "A" Then
'      MsgBox "Este item do Centro de Custo não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
'      CboPcr.BoundText = MskPcr.Text
'      CboPcr.SetFocus
'      Exit Sub
'    End If
'    MskPcr.Text = CboPcr.BoundText
'  End If
'End Sub

Private Sub CboPlanoContas_Change()
  If CboPlanoContas.Text <> "" Then
    DatConta.Recordset.bookmark = CboPlanoContas.SelectedItem
    If DatConta.Recordset.Fields("plco_tx_tipo") <> "A" Then
      MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
      CboPlanoContas.BoundText = MskConta.Text
      CboPlanoContas.SetFocus
      Exit Sub
    End If
    MskConta.Text = CboPlanoContas.BoundText
  End If

End Sub

Private Sub CmdGravar_Click()
    'Dim nreg As Variant
    Dim XLO_RSCATEGORIA As New ADODB.Recordset
    On Error GoTo TrataErro
    
    'Função para verificar preenchimento dos campos obrigatórios
    
    If FunObrigatorioTXT(TxtCategoria, "O preenchimento do campo Especificação é Obrigatório") Then Exit Sub
    If FunObrigatorioCBO(CboPlanoContas, "Atribua uma Conta Contabil para Depreciação") Then Exit Sub
    
    
    Conexao.BeginTrans
    If XInserir = "I" Then
      'Abre o banco de Dados para inserção
      XGT_SQL = "SELECT * FROM categoriaPatrimonio WHERE patr_cd_patrimonio = '-1'"
      SubQOpenRecordset XLO_RSCATEGORIA, XGT_SQL, Dinamico
      XLO_RSCATEGORIA.AddNew
    Else    'Alteração
      'XGT_SQL = "SELECT * FROM consPATManutencao WHERE patr_cd_patrimonio = '" & datPreventiva.Recordset.Fields("patr_cd_patrimonio") & "'"
      XGT_SQL = "SELECT * FROM categoriaPatrimonio WHERE capa_cd_categoria = " & Chave & "empr_cd_empresa = " & PCodEmpresa
      SubQOpenRecordset XLO_RSCATEGORIA, XGT_SQL, Dinamico
      'ResFormulario.Edit
    End If
    XLO_RSCATEGORIA!empr_cd_empresa = PCodEmpresa
    XLO_RSCATEGORIA!capa_tx_descricao = FunNulo(TxtCategoria.Text)
    If DatConta.Recordset.EOF = False Then
      XLO_RSCATEGORIA!plco_cd_conta = DatConta.Recordset.Fields("plco_cd_conta")
    Else
      MsgBox "PLANO DECONTAS VAZIO", vbCritical, "Erro", , "plano de contas vazio"
      Conexao.RollbackTrans
      Exit Sub
    End If
    XLO_RSCATEGORIA.Update
    Conexao.CommitTrans
    
Exit Sub

TrataErro:
    If Err.Number = NumberTravaRegistro And Err.Description = DescriptionTravaRegistro Then
        If MsgBox("O campo está sendo alterado por outro usuário. Deseja tentar novamente?", vbCritical + vbQuestion + vbYesNo, "ATENÇÃO") = vbYes Then
            Resume
        Else
            Unload Me
            Exit Sub
        End If
    ElseIf Err.Number = NumberRegistroExcluido And Err.Description = DescriptionRegistroExcluido Then
        MsgBox "O campo foi excluído por outro usuário!", vbCritical, "ATENÇÃO"
        Unload Me
        Exit Sub
    Else
        funTrataErros (ComMensagem)
    End If
End Sub

Private Sub CmdLimparplanoContas_Click()
  CboPlanoContas.BoundText = ""
  MskConta.Text = ""
End Sub

Private Sub Form_Load()
   
  'Carrega o combo de Plano de contas apenas com contas de Despesa, _
  ordenado por Codigo Estruturado
  XGT_SQL = "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and (plco_tx_recdesp= 'D' or plco_tx_recdesp= 'G') ORDER BY plco_cd_estruturado"
  subConectarControleDadosNV DatConta, XGT_SQL, Estatico


End Sub



Private Sub MskPcr_LostFocus()
    MskPcr.PromptInclude = False
    If MskPcr.Text <> "" Then
        MskPcr.Mask = pPCRmascara
        MskPcr.PromptInclude = True
        CboPcr.BoundText = MskPcr.Text
        If CboPcr.Text = "" Then
            MsgBox "Não existe item do Centro de Custo com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            If MskPcr.Visible = True Then MskPcr.SetFocus
        End If
    End If
    MskPcr.PromptInclude = True
End Sub


Private Sub CmdLimparPcr_Click()
  CboPcr.BoundText = ""
  MskPcr.Text = ""
End Sub
Private Sub CmdSairLib_Click()
    Unload Me
    'HabilitaBotoes
End Sub

Private Sub MskConta_LostFocus()
  If MskConta.Text <> "" Then
    CboPlanoContas.BoundText = MskConta.Text
    If CboPlanoContas.Text = "" Then
      MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
      MskConta.SetFocus
    End If
  End If

End Sub


