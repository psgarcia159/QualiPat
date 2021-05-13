VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form FrmRelHistMov 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Histórico de Movimentação"
   ClientHeight    =   1980
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6945
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRelHistMov.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1980
   ScaleWidth      =   6945
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   675
      Left            =   60
      TabIndex        =   7
      Top             =   780
      Width           =   6795
      Begin MSAdodcLib.Adodc DatPatrimonio 
         Height          =   330
         Left            =   3720
         Top             =   240
         Visible         =   0   'False
         Width           =   2100
         _ExtentX        =   3704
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
         Caption         =   "DatPatrimonio"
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
      Begin MSMask.MaskEdBox MskPatrimonio 
         Height          =   315
         Left            =   1080
         TabIndex        =   8
         Top             =   240
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   20
         PromptChar      =   " "
      End
      Begin MSDataListLib.DataCombo CboPatrimonio 
         Bindings        =   "FrmRelHistMov.frx":2AFA
         Height          =   315
         Left            =   2220
         TabIndex        =   9
         Top             =   240
         Width           =   4125
         _ExtentX        =   7276
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "patr_tx_Especificacao"
         BoundColumn     =   "patr_cd_Patrimonio"
         Text            =   "CboPatrimonio"
      End
      Begin Threed.SSCommand CmdLimparPatrimonio 
         Height          =   315
         Left            =   6420
         TabIndex        =   10
         Top             =   240
         Width           =   315
         _Version        =   65536
         _ExtentX        =   556
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmRelHistMov.frx":2B16
         Picture         =   "FrmRelHistMov.frx":2B32
      End
      Begin VB.Label LblPatrimonio 
         Caption         =   "Patrimônio:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   60
         TabIndex        =   11
         Top             =   300
         Width           =   960
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Imprimir"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   4245
      TabIndex        =   2
      Top             =   1560
      Width           =   1215
   End
   Begin VB.CommandButton Command2 
      Caption         =   "&Cancelar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   5640
      TabIndex        =   3
      Top             =   1560
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Caption         =   "Período:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   675
      Left            =   60
      TabIndex        =   4
      Top             =   60
      Width           =   6795
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   1800
         TabIndex        =   0
         Top             =   240
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "dd/MM/yy"
         DateIsNull      =   -1  'True
         Format          =   69533699
         CurrentDate     =   38083.4522800926
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   4545
         TabIndex        =   1
         Top             =   240
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "dd/MM/yy"
         DateIsNull      =   -1  'True
         Format          =   69533699
         CurrentDate     =   38083.4519791667
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Fim:"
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
         Left            =   4035
         TabIndex        =   6
         Top             =   300
         Width           =   360
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Inicio:"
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
         Left            =   1110
         TabIndex        =   5
         Top             =   300
         Width           =   540
      End
   End
End
Attribute VB_Name = "FrmRelHistMov"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub CboPatrimonio_Change()
  
  If cboPatrimonio.Text <> "" Then
    DatPatrimonio.Recordset.Bookmark = cboPatrimonio.SelectedItem
    MskPatrimonio.Text = cboPatrimonio.BoundText
  End If
  
End Sub

Private Sub cmdCCDestino_Click()
  cboPatrimonio.Text = ""
End Sub

Private Sub CmdLimparPatrimonio_Click()
  
  cboPatrimonio.BoundText = ""
  MskPatrimonio.Text = ""
  
End Sub

Private Sub Command1_Click()
  Dim XLT_FILTROPERIODO As String, XLT_FILTROPATRIM As String

  XGT_SELECAO = ""
  XGT_CONJUNCAO = ""

  'FILTRO DO PERÍODO
  If (Not IsNull(DtpInicio.Value)) And (Not IsNull(DtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "pamo_dt_movimentacao >= " & FunNuloData(DtpInicio.Value, NomeSgbd) & _
      " AND pamo_dt_movimentacao <= " & FunNuloData(DtpFim.Value, NomeSgbd)
    XGT_CONJUNCAO = " AND "
    XLT_FILTROPERIODO = "Período: De " & DtpInicio.Value & " até " & DtpFim.Value
  ElseIf (Not IsNull(DtpInicio.Value)) And (IsNull(DtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "pamo_dt_movimentacao >= " & FunNuloData(DtpInicio.Value, NomeSgbd)
    XGT_CONJUNCAO = " AND "
    XLT_FILTROPERIODO = "Período: A partir de " & DtpInicio.Value
  ElseIf (IsNull(DtpInicio.Value)) And (Not IsNull(DtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      " pamo_dt_movimentacao <= " & FunNuloData(DtpFim.Value, NomeSgbd)
    XGT_CONJUNCAO = " AND "
    XLT_FILTROPERIODO = "Período: Até " & DtpFim.Value
  Else
    XLT_FILTROPERIODO = "Período: Geral"
  End If
  
  'FILTRO DO PATRIMONIO
  If cboPatrimonio.Text <> "" Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "patr_cd_patrimonio = '" & DatPatrimonio.Recordset("patr_cd_patrimonio").Value & "'"
    XGT_CONJUNCAO = " AND "
    XLT_FILTROPATRIM = DatPatrimonio.Recordset("patr_cd_patrimonio").Value
  Else
    XLT_FILTROPATRIM = "Patrimônio: Todos"
  End If
  
  'FILTRO DA EMPRESA
  XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "empr_cd_empresa = " & PCodEmpresa
  
  'Abre o recordset
  Set XGO_RSRELATORIO = ConexaoRelatorio.Execute( _
    "SELECT * FROM ConsPATRelHistMov WHERE " & XGT_SELECAO)
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem registros a serem impressos com os filtros escolhidos", vbInformation, _
      "Relatório sem dados"
    Exit Sub
  End If
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  
  'Carrega o relatório
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelHistoricoMovimentacao.rpt")
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("FiltroPeriodo").Text = Chr(34) & XLT_FILTROPERIODO & Chr(34)
    .GetItemByName("FiltroPatrim").Text = Chr(34) & XLT_FILTROPATRIM & Chr(34)
  End With
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    .SubVerRelatorio XGR_RELATORIO, ""
  End With

End Sub

Private Sub Command2_Click()
  Unload Me
End Sub

Private Sub Form_Load()

  subConectarControleDadosNV DatPatrimonio, _
    "SELECT Patrimonios.*, CentroResultados.cere_tx_descricao, CentroResultados.cere_cd_estruturado " & _
    "FROM Patrimonios " & _
    "  INNER JOIN CentroResultados " & _
    "  ON Patrimonios.cere_cd_pcr  = CentroResultados.cere_cd_pcr " & _
    "WHERE Patrimonios.empr_cd_empresa = " & PCodEmpresa, Estatico
      
End Sub

Private Sub MskPatrimonio_GotFocus()
   
   Call subSelecionaMSK(MskPatrimonio)
   
End Sub

Private Sub MskPatrimonio_LostFocus()
   
  If MskPatrimonio.Text <> "" Then
    cboPatrimonio.BoundText = MskPatrimonio.Text
    If cboPatrimonio.Text = "" Then
      MsgBox "Não existe Patrimônio com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
      MskPatrimonio.SetFocus
      Exit Sub
    End If
  Else
    cboPatrimonio.BoundText = ""
  End If
   
End Sub


