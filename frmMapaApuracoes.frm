VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form frmRelMapaApuracoes 
   Caption         =   "Mapa de Apurações"
   ClientHeight    =   2880
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8685
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2880
   ScaleWidth      =   8685
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Tipo de Relatório"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   5040
      TabIndex        =   18
      Top             =   100
      Width           =   3500
      Begin VB.OptionButton optSintetico 
         Caption         =   "Sintético"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2160
         TabIndex        =   20
         Top             =   300
         Width           =   1215
      End
      Begin VB.OptionButton optAnalitico 
         Caption         =   "Analítico"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   480
         TabIndex        =   19
         Top             =   300
         Value           =   -1  'True
         Width           =   1455
      End
   End
   Begin VB.CommandButton cmdImprimir 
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
      Height          =   375
      Left            =   5760
      TabIndex        =   6
      Top             =   2325
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancelar 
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
      Height          =   375
      Left            =   7200
      TabIndex        =   5
      Top             =   2325
      Width           =   1335
   End
   Begin VB.Frame FraPeriodo 
      Caption         =   "Intervalo de Depreciação"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   120
      TabIndex        =   0
      Top             =   100
      Width           =   4845
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   330
         Left            =   3105
         TabIndex        =   1
         Top             =   255
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   582
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "MM/yyyy"
         DateIsNull      =   -1  'True
         Format          =   61865987
         CurrentDate     =   37827.3952662037
      End
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   330
         Left            =   1200
         TabIndex        =   2
         Top             =   255
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   582
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "MM/yyyy"
         DateIsNull      =   -1  'True
         Format          =   61865987
         CurrentDate     =   37827.3952662037
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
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
         Height          =   255
         Left            =   2655
         TabIndex        =   4
         Top             =   300
         Width           =   375
      End
      Begin VB.Label LblMesAno 
         Alignment       =   2  'Center
         Caption         =   "Início:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   480
         TabIndex        =   3
         Top             =   300
         Width           =   585
      End
   End
   Begin MSAdodcLib.Adodc datCategoria 
      Height          =   330
      Left            =   3840
      Top             =   2205
      Visible         =   0   'False
      Width           =   1695
      _ExtentX        =   2990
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
      Caption         =   "datCategoria"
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
   Begin MSAdodcLib.Adodc datPcr 
      Height          =   330
      Left            =   2400
      Top             =   2205
      Visible         =   0   'False
      Width           =   1935
      _ExtentX        =   3413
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
      Caption         =   "datPcr"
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
   Begin MSAdodcLib.Adodc datPatrimonio 
      Height          =   330
      Left            =   0
      Top             =   2205
      Visible         =   0   'False
      Width           =   2280
      _ExtentX        =   4022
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
      Caption         =   "datPatrimonio"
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
   Begin MSDataListLib.DataCombo CboCategoria 
      Bindings        =   "frmMapaApuracoes.frx":0000
      Height          =   330
      Left            =   1245
      TabIndex        =   7
      Top             =   1380
      Width           =   6825
      _ExtentX        =   12039
      _ExtentY        =   582
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "capa_tx_Descricao"
      BoundColumn     =   "capa_cd_Categoria"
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
   Begin Threed.SSCommand CmdLimparIdentif 
      Height          =   330
      Left            =   8160
      TabIndex        =   8
      Top             =   1380
      Width           =   360
      _Version        =   65536
      _ExtentX        =   635
      _ExtentY        =   582
      _StockProps     =   78
      MouseIcon       =   "frmMapaApuracoes.frx":001B
      Picture         =   "frmMapaApuracoes.frx":046D
   End
   Begin MSMask.MaskEdBox MskPcr 
      Height          =   330
      Left            =   1245
      TabIndex        =   9
      Top             =   1800
      Width           =   1035
      _ExtentX        =   1826
      _ExtentY        =   582
      _Version        =   393216
      MaxLength       =   20
      PromptChar      =   " "
   End
   Begin MSDataListLib.DataCombo CboPcr 
      Bindings        =   "frmMapaApuracoes.frx":057F
      Height          =   330
      Left            =   2325
      TabIndex        =   10
      Top             =   1800
      Width           =   5745
      _ExtentX        =   10134
      _ExtentY        =   582
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "desccombo"
      BoundColumn     =   "cere_cd_estruturado"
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
   Begin Threed.SSCommand CmdLimparIdentifCR 
      Height          =   330
      Left            =   8160
      TabIndex        =   11
      Top             =   1800
      Width           =   360
      _Version        =   65536
      _ExtentX        =   635
      _ExtentY        =   582
      _StockProps     =   78
      MouseIcon       =   "frmMapaApuracoes.frx":0594
      Picture         =   "frmMapaApuracoes.frx":09E6
   End
   Begin MSMask.MaskEdBox MskPatrimonio 
      Height          =   315
      Left            =   1245
      TabIndex        =   12
      Top             =   1005
      Width           =   1035
      _ExtentX        =   1826
      _ExtentY        =   556
      _Version        =   393216
      MaxLength       =   20
      PromptChar      =   " "
   End
   Begin MSDataListLib.DataCombo CboPatrimonios 
      Bindings        =   "frmMapaApuracoes.frx":0AF8
      Height          =   315
      Left            =   2325
      TabIndex        =   13
      Top             =   1005
      Width           =   5745
      _ExtentX        =   10134
      _ExtentY        =   556
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "patr_tx_Especificacao"
      BoundColumn     =   "patr_cd_Patrimonio"
      Text            =   "CboPatrimonio"
   End
   Begin Threed.SSCommand CmdLimparPatrimonio 
      Height          =   330
      Left            =   8160
      TabIndex        =   14
      Top             =   1005
      Width           =   360
      _Version        =   65536
      _ExtentX        =   635
      _ExtentY        =   582
      _StockProps     =   78
      MouseIcon       =   "frmMapaApuracoes.frx":0B14
      Picture         =   "frmMapaApuracoes.frx":0B30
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
      Left            =   240
      TabIndex        =   17
      Top             =   1050
      Width           =   960
   End
   Begin VB.Label LblPcr 
      Alignment       =   1  'Right Justify
      Caption         =   "Categoria:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   135
      TabIndex        =   16
      Top             =   1440
      Width           =   1080
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Centro Custo:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   30
      TabIndex        =   15
      Top             =   1845
      Width           =   1200
   End
End
Attribute VB_Name = "frmRelMapaApuracoes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub CmdImprimir_Click()

  Dim categoria As String
  Dim cr As String
  Dim XLT_FILTROMESANO As String
  Dim XLT_FILTROPATRIMONIO As String 'Patrimônio escolhido
  Dim XLT_FILTROCATEGORIA As String 'Categoria escolhido
  Dim XLT_FILTROCENTROCUSTO As String 'Categoria escolhido
  Dim XLT_PERIODO As String
  
  cr = "NULL"
  categoria = "NULL"
  dataInicio = "NULL"
  dataFim = "NULL"
  
  If IsNull(dtpInicio.Value) And IsNull(dtpFim.Value) Then
    MsgBox "É obrigatório informar o intervalo de depreciação", vbInformation, "Informação"
    Exit Sub
  End If

  If CboCategoria.Text <> "" Then
    categoria = CboCategoria.BoundText
  End If
  
  If MskPcr.Text <> "" And MskPcr.Text <> " . . " Then
    cr = datPcr.Recordset.Fields("cere_cd_pcr")
  End If
  
      'Mês e Ano
  If Not IsNull(dtpInicio.Value) And Not IsNull(dtpFim.Value) Then
    XLT_FILTROMESANO = "Mês/Ano: " & Format(dtpInicio.Value, "mm/yyyy") & " a " & Format(dtpFim.Value, "mm/yyyy")
    XLT_PERIODO = Format(dtpInicio.Value, "mm/yyyy") & " a " & Format(dtpFim.Value, "mm/yyyy")
  ElseIf Not IsNull(dtpInicio.Value) And IsNull(dtpFim.Value) Then
    XLT_FILTROMESANO = "Mês/Ano: Posterior ou igual a " & Format(dtpInicio.Value, "mm/yyyy")
    XLT_PERIODO = "Posterior ou igual a " & Format(dtpInicio.Value, "mm/yyyy")
  ElseIf IsNull(dtpInicio.Value) And Not IsNull(dtpFim.Value) Then
      XLT_FILTROMESANO = "Mês/Ano: Anterior ou igual a " & Format(dtpFim.Value, "mm/yyyy")
      XLT_PERIODO = "Anterior ou igual a " & Format(dtpFim.Value, "mm/yyyy")
  Else
    XLT_FILTROMESANO = "Mês/Ano: Geral"
    XLT_PERIODO = "Geral"
  End If
  
  'Patrimonio
  If CboPatrimonios.BoundText <> "" Then
    XLT_FILTROPATRIMONIO = "Patrimônio: " & CboPatrimonios.Text
  Else
    XLT_FILTROPATRIMONIO = "Patrimônio: Geral"
  End If

  'Categoria
  If CboCategoria.BoundText <> "" Then
    XLT_FILTROCATEGORIA = "Categoria: " & datCategoria.Recordset!capa_tx_descricao
  Else
    XLT_FILTROCATEGORIA = "Categoria: Geral"
  End If
    
  'Centro de Custo
  If CboPcr.BoundText <> "" Then
    XLT_FILTROCENTROCUSTO = "Centro de Custo: " & CboPcr.Text
  Else
    XLT_FILTROCENTROCUSTO = "Centro de Custo: Geral"
  End If

  Screen.MousePointer = vbHourglass
    
  'Abre o recordset
  Dim XLT_SQL As String
  XLT_SQL = "EXEC sp_sel_mapaApuracoes @empresa = " & PCodEmpresa & ", @patrimonio = " & IIf(MskPatrimonio.Text <> "", "'" & MskPatrimonio.Text & "'", "Null") & " , @categoria = " & categoria & ", @cr = " & cr & ", @dataInicio = " & FunNuloData("01/" & Format(dtpInicio.Value, "MM/YYYY"), NomeSgbd) & ", @dataFim  = " & FunNuloData("01/" & Format(dtpFim.Value, "MM/YYYY"), NomeSgbd) & ""
  
  
  Set XGO_RSRELATORIO = ConexaoRelatorio.Execute(XLT_SQL)
  
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem registros a serem impressos com os filtros escolhidos", vbInformation, _
      "Relatório sem dados"
      Screen.MousePointer = Default
    Exit Sub
  End If
  
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  
  'Carrega o relatório
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelMapaApuracoes.rpt")
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("FiltroMesAno").Text = Chr(34) & XLT_FILTROMESANO & Chr(34)
    .GetItemByName("FiltroCentroCusto").Text = Chr(34) & XLT_FILTROCENTROCUSTO & Chr(34)
    .GetItemByName("FiltroCategoria").Text = Chr(34) & XLT_FILTROCATEGORIA & Chr(34)
    .GetItemByName("FiltroPatrimonio").Text = Chr(34) & XLT_FILTROPATRIMONIO & Chr(34)
    .GetItemByName("TipoRelatorio").Text = Chr(34) & IIf(OptSintetico.Value = True, "1", "0") & Chr(34)
  End With
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    .SubVerRelatorio XGR_RELATORIO, ""
  End With

  Screen.MousePointer = Default
  
End Sub

Private Sub CmdLimparIdentif_Click()
  CboCategoria.Text = ""
  CboCategoria.BoundText = ""
End Sub

Private Sub CmdLimparIdentifCR_Click()
    CboPcr.BoundText = 0
    CboPcr.Text = ""
    MskPcr.PromptInclude = False
    MskPcr.Text = ""
    MskPcr.PromptInclude = True
End Sub

Private Sub CmdLimparPatrimonio_Click()
  CboPatrimonios.BoundText = ""
  MskPatrimonio.Text = ""
End Sub



Private Sub Form_Load()
    
  subConectarControleDadosNV datPatrimonio, "SELECT * FROM Patrimonios WHERE empr_cd_Empresa=" & PCodEmpresa & " ORDER BY patr_tx_Especificacao", Estatico
  subConectarControleDadosNV datPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY cere_cd_estruturado", Estatico
  subConectarControleDadosNV datCategoria, "SELECT * FROM ConsPATComboCategoria WHERE empr_cd_empresa = " & PCodEmpresa & "AND capa_tx_tipo='A' ORDER BY capa_tx_Descricao", Estatico
  
End Sub


Private Sub MskPatrimonio_GotFocus()
   
   Call subSelecionaMSK(MskPatrimonio)
   
End Sub

Private Sub MskPatrimonio_LostFocus()
   
  If MskPatrimonio.Text <> "" Then
    CboPatrimonios.BoundText = MskPatrimonio.Text
    If CboPatrimonios.Text = "" Then
      MsgBox "Não existe Patrimônio com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
      MskPatrimonio.SetFocus
      Exit Sub
    End If
  Else
    CboPatrimonios.BoundText = ""
  End If
   
End Sub

Private Sub CboPatrimonios_Change()
  
  If CboPatrimonios.Text <> "" Then
    datPatrimonio.Recordset.Bookmark = CboPatrimonios.SelectedItem
    MskPatrimonio.Text = CboPatrimonios.BoundText
  End If
  
End Sub

Private Sub MskPcr_GotFocus()
 Call subSelecionaMSK(MskPcr)
End Sub

Private Sub MskPcr_LostFocus()
MskPcr.PromptInclude = False
    If MskPcr.Text <> "" Then
        If Len(MskPcr.Text) <> Len(pPCRmascara) And pPCRnivel = 1 Then
            MskPcr.Text = funFormataCCusto(MskPcr.Text)
        End If
    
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

Private Sub CboPcr_Change()
If CboPcr.Text <> "" Then
        datPcr.Recordset.Bookmark = CboPcr.SelectedItem
        If datPcr.Recordset.Fields("cere_tx_tipo") <> "A" Then
            MsgBox "Este item do Centro de Custo não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
            CboPcr.BoundText = MskPcr.Text
            CboPcr.SetFocus
            Exit Sub
        End If
        MskPcr.Text = CboPcr.BoundText
    End If
End Sub




