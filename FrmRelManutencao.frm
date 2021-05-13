VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form FrmRelManutencao 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Plano de Manutenção Preventiva"
   ClientHeight    =   2595
   ClientLeft      =   2475
   ClientTop       =   2460
   ClientWidth     =   9360
   Icon            =   "FrmRelManutencao.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2595
   ScaleWidth      =   9360
   StartUpPosition =   2  'CenterScreen
   Begin MSAdodcLib.Adodc DatPcr 
      Height          =   330
      Left            =   5160
      Top             =   1680
      Visible         =   0   'False
      Width           =   2415
      _ExtentX        =   4260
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
      Caption         =   "DatPcr"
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
   Begin VB.CommandButton CmdCancelar 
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
      Left            =   8040
      TabIndex        =   16
      Top             =   2160
      Width           =   1215
   End
   Begin VB.CommandButton CmdImprimir 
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
      Left            =   6720
      TabIndex        =   6
      Top             =   2160
      Width           =   1215
   End
   Begin VB.Frame FraEscopo 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2115
      Left            =   60
      TabIndex        =   0
      Top             =   0
      Width           =   9270
      Begin VB.Frame FraAgrupamento 
         Caption         =   "Agrupamento:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   645
         Left            =   5160
         TabIndex        =   21
         Top             =   180
         Width           =   3705
         Begin VB.OptionButton OptPatrimonio 
            Caption         =   "Patrimônio"
            Height          =   255
            Left            =   2280
            TabIndex        =   8
            Top             =   240
            Width           =   1215
         End
         Begin VB.OptionButton OptCategoria 
            Caption         =   "Categoria"
            Height          =   255
            Left            =   600
            TabIndex        =   7
            Top             =   240
            Value           =   -1  'True
            Width           =   1455
         End
      End
      Begin VB.Frame FraPeriodo 
         Caption         =   "Próxima Manutenção"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   705
         Left            =   480
         TabIndex        =   13
         Top             =   120
         Width           =   4620
         Begin MSComCtl2.DTPicker DtpFim 
            Height          =   330
            Left            =   2910
            TabIndex        =   5
            Top             =   285
            Width           =   1545
            _ExtentX        =   2725
            _ExtentY        =   582
            _Version        =   393216
            CheckBox        =   -1  'True
            CustomFormat    =   "dd/MM/yy"
            DateIsNull      =   -1  'True
            Format          =   54001667
            CurrentDate     =   37735.5709259259
         End
         Begin MSComCtl2.DTPicker DtpInicio 
            Height          =   330
            Left            =   735
            TabIndex        =   4
            Top             =   285
            Width           =   1545
            _ExtentX        =   2725
            _ExtentY        =   582
            _Version        =   393216
            CheckBox        =   -1  'True
            CustomFormat    =   "dd/MM/yy"
            DateIsNull      =   -1  'True
            Format          =   54001667
            CurrentDate     =   37735.5707175926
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
            Left            =   2520
            TabIndex        =   15
            Top             =   330
            Width           =   375
         End
         Begin VB.Label Label4 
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
            Left            =   60
            TabIndex        =   14
            Top             =   315
            Width           =   735
         End
      End
      Begin MSAdodcLib.Adodc DatPatrimonio 
         Height          =   330
         Left            =   4080
         Top             =   300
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
         Left            =   1680
         TabIndex        =   9
         Top             =   960
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   556
         _Version        =   393216
         Enabled         =   0   'False
         MaxLength       =   20
         PromptChar      =   " "
      End
      Begin MSDataListLib.DataCombo CboPatrimonios 
         Bindings        =   "FrmRelManutencao.frx":2AFA
         Height          =   315
         Left            =   2760
         TabIndex        =   10
         Top             =   960
         Width           =   5980
         _ExtentX        =   10557
         _ExtentY        =   556
         _Version        =   393216
         Enabled         =   0   'False
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "patr_tx_Especificacao"
         BoundColumn     =   "patr_cd_Patrimonio"
         Text            =   "CboPatrimonio"
      End
      Begin Threed.SSCommand CmdLimparPatrimonio 
         Height          =   315
         Left            =   8760
         TabIndex        =   12
         Top             =   960
         Width           =   315
         _Version        =   65536
         _ExtentX        =   556
         _ExtentY        =   556
         _StockProps     =   78
         Enabled         =   0   'False
         MouseIcon       =   "FrmRelManutencao.frx":2B16
         Picture         =   "FrmRelManutencao.frx":2B32
      End
      Begin MSMask.MaskEdBox MskPcr 
         Height          =   330
         Left            =   1680
         TabIndex        =   2
         Top             =   1680
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   582
         _Version        =   393216
         MaxLength       =   20
         PromptChar      =   " "
      End
      Begin MSDataListLib.DataCombo CboPcr 
         Bindings        =   "FrmRelManutencao.frx":2C44
         Height          =   330
         Left            =   2400
         TabIndex        =   3
         Top             =   1680
         Width           =   6345
         _ExtentX        =   11192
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
      Begin Threed.SSCommand CmdLimparIdentif 
         Height          =   330
         Left            =   8760
         TabIndex        =   17
         Top             =   1680
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   582
         _StockProps     =   78
         MouseIcon       =   "FrmRelManutencao.frx":2C59
         Picture         =   "FrmRelManutencao.frx":30AB
      End
      Begin MSDataListLib.DataCombo CboCategoria 
         Bindings        =   "FrmRelManutencao.frx":31BD
         DataSource      =   "DatPcr"
         Height          =   330
         Left            =   1680
         TabIndex        =   1
         Top             =   1320
         Width           =   7065
         _ExtentX        =   12462
         _ExtentY        =   582
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "DESCCOMBO"
         BoundColumn     =   "capa_cd_estruturado"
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
      Begin Threed.SSCommand CmdLimparCategoria 
         Height          =   330
         Left            =   8760
         TabIndex        =   20
         Top             =   1320
         Width           =   345
         _Version        =   65536
         _ExtentX        =   609
         _ExtentY        =   582
         _StockProps     =   78
         MouseIcon       =   "FrmRelManutencao.frx":31D8
         Picture         =   "FrmRelManutencao.frx":362A
      End
      Begin VB.Label LblCategoria 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Categoria :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   600
         TabIndex        =   19
         Top             =   1365
         Width           =   1020
      End
      Begin VB.Label LblCentroCusto 
         Caption         =   "Centro de Custo:"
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
         Left            =   120
         TabIndex        =   18
         Top             =   1800
         Width           =   1575
      End
      Begin VB.Label LblPatrimonio 
         Caption         =   "Patrimônio:"
         Enabled         =   0   'False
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
         Left            =   600
         TabIndex        =   11
         Top             =   960
         Width           =   960
      End
   End
   Begin MSAdodcLib.Adodc datCategoria 
      Height          =   330
      Left            =   3000
      Top             =   1200
      Visible         =   0   'False
      Width           =   2415
      _ExtentX        =   4260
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
      Caption         =   "DatCategoria"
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
End
Attribute VB_Name = "FrmRelManutencao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub CboPcr_Change()
If CboPcr.Text <> "" Then
        DatPcr.Recordset.bookmark = CboPcr.SelectedItem
        If DatPcr.Recordset.Fields("cere_tx_tipo") <> "A" Then
            MsgBox "Este item do Centro de Custo não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
            CboPcr.BoundText = MskPcr.Text
            CboPcr.SetFocus
            Exit Sub
        End If
        MskPcr.Text = CboPcr.BoundText
    End If
End Sub

Private Sub cmdCancelar_Click()
    Unload Me
End Sub
        
Private Sub CmdImprimir_Click()
  
    Dim XLT_FILTROPERIODO As String 'Armazenar filtro do período escolhido
    Dim XLT_FILTROPATRICAT As String 'Filtro do Patrimônio ou Categoria
    Dim XLT_FILTROSTATUS As String 'Corretor escolhido
    Dim XLT_FILTROCCUSTO As String ' Filtro de CR
    
    Me.MousePointer = vbHourglass
 
    XGT_SELECAO = ""
    XGT_CONJUNCAO = ""
  
    'Período
    If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
        "prpa_dt_ProximaManu >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & "" & _
        " AND prpa_dt_ProximaManu <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ""
        XGT_CONJUNCAO = " AND "
        XLT_FILTROPERIODO = "Próxima Manutenção: " & Format$(dtpInicio.Value, "dd/mm/yy") & " a " & Format$(dtpFim.Value, "dd/mm/yy")
    ElseIf (Not IsNull(dtpInicio.Value)) And (IsNull(dtpFim.Value)) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
        "prpa_dt_ProximaManu >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & ""
        XGT_CONJUNCAO = " AND "
        XLT_FILTROPERIODO = "Próxima Manutenção: A partir de " & Format$(dtpInicio.Value, "dd/mm/yy")
    ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
        "prpa_dt_ProximaManu <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ""
        XGT_CONJUNCAO = " AND "
        XLT_FILTROPERIODO = "Próxima Manutenção: Até " & Format$(dtpFim.Value, "dd/mm/yy")
    Else
        XLT_FILTROPERIODO = "Próxima Manutenção: Geral"
    End If
    
    If OptPatrimonio.Value Then
    
        'Patrimonio
         If CboPatrimonios.BoundText <> "" Then
           XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
           "patr_cd_Patrimonio = '" & CboPatrimonios.BoundText & "'"
           XGT_CONJUNCAO = " AND "
           XLT_FILTROPATRICAT = "Patrimônio: " & CboPatrimonios.Text
         Else
           XLT_FILTROPATRICAT = "Patrimônio: Geral"
         End If
    Else
        
        'Categoria
         If CboCategoria.BoundText <> "" Then
           
           datCategoria.Recordset.bookmark = CboCategoria.SelectedItem
           
           XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
           "capa_cd_categoria = '" & datCategoria.Recordset!capa_cd_categoria & "'"
           XGT_CONJUNCAO = " AND "
           XLT_FILTROPATRICAT = "Categoria: " & CboCategoria.Text
         Else
           XLT_FILTROPATRICAT = "Categoria: Geral"
         End If
    End If
    
    
     'Centro de Custo
    If Trim$(CboPcr.Text) <> "" Then
        DatPcr.Recordset.bookmark = CboPcr.SelectedItem
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "cere_cd_pcr = '" & DatPcr.Recordset.Fields("cere_cd_pcr") & "'"
        XGT_CONJUNCAO = " AND "
        XLT_FILTROCCUSTO = "Centro de Custo: " + DatPcr.Recordset.Fields("cere_cd_estruturado") + _
            " - " + DatPcr.Recordset.Fields("cere_tx_descricao")
    Else
        XLT_FILTROCCUSTO = "Centro de Custo: Geral"
    End If
     
'     'Status
'     If CboStatus.Text <> "" Then
'       XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
'       "hima_tx_Staus = '" & Format(CboStatus.ListIndex + 1, "00") & "'"
'       XGT_CONJUNCAO = " AND "
'       XLT_FILTROSTATUS = "Status: " & CboStatus.Text
'     Else
'       XLT_FILTROSTATUS = "Status: Geral"
'     End If
             
    'Filtra a empresa Ativa
    XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "empr_cd_Empresa = " & CStr(PCodEmpresa)
  
    'Abre os recordsets e verifica se eles possuem dados
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsPATRelPlanoManutencaoPrev WHERE " & XGT_SELECAO)
    If XGO_RSRELATORIO.EOF Then
        MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
        Me.MousePointer = vbDefault
        Exit Sub
    End If
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas WHERE empr_cd_empresa = " & PCodEmpresa)
  
    'Carrega os relatórios
    FrmVisRelatorios.Caption = "Relatório de Plano de Manutenção Preventiva"
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelPlanoManutencaoPreventiva.rpt")
  
    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
    
   
    
    'Ativa os Relatórios
    With XGR_RELATORIO.FormulaFields
        .GetItemByName("FiltroPatrimonio").Text = Chr(34) & XLT_FILTROPATRICAT & Chr(34)
        .GetItemByName("FiltroPeriodo").Text = Chr(34) & XLT_FILTROPERIODO & Chr(34)
        .GetItemByName("FiltroStatus").Text = Chr(34) & XLT_FILTROSTATUS & Chr(34)
        .GetItemByName("CodEmpresa").Text = Chr(34) & CStr(PCodEmpresa) & Chr(34)
        .GetItemByName("FiltroCCusto").Text = Chr(34) & XLT_FILTROCCUSTO & Chr(34)
    End With
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    Me.MousePointer = vbDefault
    
End Sub
  
Private Sub CmdLimparCat_Click()
  CboCategoria.Text = ""
  CboCategoria.BoundText = ""
End Sub

Private Sub CmdLimparCategoria_Click()
    
  CboCategoria.Text = ""
  CboCategoria.BoundText = ""
  
End Sub

Private Sub CmdLimparIdentif_Click()
    CboPcr.BoundText = 0
    CboPcr.Text = ""
    MskPcr.Text = ""
End Sub

Private Sub CmdLimparPatrimonio_Click()
  
  CboPatrimonios.BoundText = ""
  MskPatrimonio.Text = ""
  
End Sub

Private Sub CmdLimparStatus_Click()
  
 ' CboStatus.ListIndex = -1
  
End Sub

Private Sub Form_Activate()
     Set Formulario = FrmRelManutencao
     CboCategoria.SetFocus
End Sub

Private Sub Form_Load()

  subConectarControleDadosNV DatPatrimonio, "SELECT * FROM Patrimonios WHERE empr_cd_Empresa=" & PCodEmpresa & " ORDER BY patr_tx_Especificacao", Estatico
  subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY cere_cd_estruturado", Estatico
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
    DatPatrimonio.Recordset.bookmark = CboPatrimonios.SelectedItem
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

Private Sub OptCategoria_Click()
      CboCategoria.Enabled = True
      LblCategoria.Enabled = True
      cmdLimparCategoria.Enabled = True
      CboPatrimonios.Text = ""
      MskPatrimonio.Text = ""
      CboPatrimonios.Enabled = False
      MskPatrimonio.Enabled = False
      LblPatrimonio.Enabled = False
      CmdLimparPatrimonio.Enabled = False
End Sub

Private Sub OptPatrimonio_Click()

      CboPatrimonios.Enabled = True
      MskPatrimonio.Enabled = True
      LblPatrimonio.Enabled = True
      CmdLimparPatrimonio.Enabled = True
      CboCategoria.Text = ""
      CboCategoria.Enabled = False
      LblCategoria.Enabled = False
      cmdLimparCategoria.Enabled = False
      
End Sub
