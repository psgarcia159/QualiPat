VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form FrmRelHistorico 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Histórico de Manutenção"
   ClientHeight    =   2190
   ClientLeft      =   2475
   ClientTop       =   2460
   ClientWidth     =   9360
   Icon            =   "FrmRelHistorico.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2190
   ScaleWidth      =   9360
   StartUpPosition =   2  'CenterScreen
   Begin MSAdodcLib.Adodc DatPcr 
      Height          =   330
      Left            =   6120
      Top             =   720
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
      TabIndex        =   17
      Top             =   1800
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
      TabIndex        =   16
      Top             =   1800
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
      Height          =   1755
      Left            =   60
      TabIndex        =   0
      Top             =   -60
      Width           =   9270
      Begin VB.Frame Frame1 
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
         Left            =   120
         TabIndex        =   12
         Top             =   960
         Width           =   4275
         Begin VB.ComboBox CboSituacao 
            Height          =   315
            ItemData        =   "FrmRelHistorico.frx":2AFA
            Left            =   1020
            List            =   "FrmRelHistorico.frx":2B0D
            Style           =   2  'Dropdown List
            TabIndex        =   13
            Top             =   240
            Width           =   2535
         End
         Begin Threed.SSCommand CmdLimparStatus 
            Height          =   315
            Left            =   3600
            TabIndex        =   14
            Top             =   240
            Width           =   315
            _Version        =   65536
            _ExtentX        =   556
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmRelHistorico.frx":2B6F
            Picture         =   "FrmRelHistorico.frx":2B8B
         End
         Begin VB.Label LblSituacao 
            Alignment       =   2  'Center
            Caption         =   "Situação:"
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
            TabIndex        =   15
            Top             =   300
            Width           =   795
         End
      End
      Begin VB.Frame FraPeriodo 
         Caption         =   "Período (Serviço)"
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
         Left            =   4440
         TabIndex        =   7
         Top             =   960
         Width           =   4740
         Begin MSComCtl2.DTPicker DtpFim 
            Height          =   330
            Left            =   3000
            TabIndex        =   8
            Top             =   285
            Width           =   1545
            _ExtentX        =   2725
            _ExtentY        =   582
            _Version        =   393216
            CheckBox        =   -1  'True
            CustomFormat    =   "dd/MM/yy"
            DateIsNull      =   -1  'True
            Format          =   55443459
            CurrentDate     =   37735.5709259259
         End
         Begin MSComCtl2.DTPicker DtpInicio 
            Height          =   330
            Left            =   735
            TabIndex        =   9
            Top             =   285
            Width           =   1545
            _ExtentX        =   2725
            _ExtentY        =   582
            _Version        =   393216
            CheckBox        =   -1  'True
            CustomFormat    =   "dd/MM/yy"
            DateIsNull      =   -1  'True
            Format          =   55443459
            CurrentDate     =   37735.5707175926
         End
         Begin VB.Label LblFim 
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
            Left            =   2640
            TabIndex        =   11
            Top             =   360
            Width           =   375
         End
         Begin VB.Label LblInicio 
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
            TabIndex        =   10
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
         TabIndex        =   1
         Top             =   240
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   20
         PromptChar      =   " "
      End
      Begin MSDataListLib.DataCombo CboPatrimonios 
         Bindings        =   "FrmRelHistorico.frx":2C9D
         Height          =   315
         Left            =   2760
         TabIndex        =   2
         Top             =   240
         Width           =   5940
         _ExtentX        =   10478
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
         Left            =   8760
         TabIndex        =   6
         Top             =   240
         Width           =   315
         _Version        =   65536
         _ExtentX        =   556
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmRelHistorico.frx":2CB9
         Picture         =   "FrmRelHistorico.frx":2CD5
      End
      Begin MSMask.MaskEdBox MskPcr 
         Height          =   330
         Left            =   1680
         TabIndex        =   3
         Top             =   600
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   582
         _Version        =   393216
         MaxLength       =   20
         PromptChar      =   " "
      End
      Begin MSDataListLib.DataCombo CboPcr 
         Bindings        =   "FrmRelHistorico.frx":2DE7
         Height          =   330
         Left            =   2400
         TabIndex        =   4
         Top             =   600
         Width           =   6300
         _ExtentX        =   11113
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
         TabIndex        =   19
         Top             =   600
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   582
         _StockProps     =   78
         MouseIcon       =   "FrmRelHistorico.frx":2DFC
         Picture         =   "FrmRelHistorico.frx":324E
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
         Top             =   720
         Width           =   1575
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
         Left            =   120
         TabIndex        =   5
         Top             =   360
         Width           =   960
      End
   End
End
Attribute VB_Name = "FrmRelHistorico"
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
    Dim XLT_FILTROPATRIMONIO As String 'Empreendimento escolhido
    Dim XLT_FILTROSTATUS As String 'Corretor escolhido
    Dim XLT_FILTROCCUSTO As String
    
    Me.MousePointer = vbHourglass
 
    XGT_SELECAO = ""
    XGT_CONJUNCAO = ""
  
    'Período
    If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
        "hima_dt_Servico >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & "" & _
        " AND hima_dt_Servico <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ""
        XGT_CONJUNCAO = " AND "
        XLT_FILTROPERIODO = "Data do Serviço: " & Format$(dtpInicio.Value, "dd/mm/yy") & " a " & Format$(dtpFim.Value, "dd/mm/yy")
    ElseIf (Not IsNull(dtpInicio.Value)) And (IsNull(dtpFim.Value)) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
        "hima_dt_Servico >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & ""
        XGT_CONJUNCAO = " AND "
        XLT_FILTROPERIODO = "Data de Serviço: A partir de " & Format$(dtpInicio.Value, "dd/mm/yy")
    ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
        "hima_dt_Servico <= " & FunNuloData(dtpFim.Value, NomeSgbd) & ""
        XGT_CONJUNCAO = " AND "
        XLT_FILTROPERIODO = "Data do Serviço: Até " & Format$(dtpFim.Value, "dd/mm/yy")
    Else
        XLT_FILTROPERIODO = "Data do Serviço: Geral"
    End If
    
    'Patrimonio
     If CboPatrimonios.BoundText <> "" Then
       XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
       "patr_cd_Patrimonio = '" & CboPatrimonios.BoundText & "'"
       XGT_CONJUNCAO = " AND "
       XLT_FILTROPATRIMONIO = "Patrimônio: " & CboPatrimonios.Text
     Else
       XLT_FILTROPATRIMONIO = "Patrimônio: Geral"
     End If
     
     'Status
     If CboSituacao.Text <> "" Then
       XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
       "hima_tx_Status = '" & Format(CboSituacao.ListIndex + 1, "00") & "'"
       XGT_CONJUNCAO = " AND "
       XLT_FILTROSTATUS = "Situação " & CboSituacao.Text
     Else
       XLT_FILTROSTATUS = "Situação: Geral"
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
    
    'Filtra a empresa Ativa
    XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "empr_cd_Empresa = " & CStr(PCodEmpresa)
  
    'Abre os recordsets e verifica se eles possuem dados
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsPATRelHistoricoPatrimonio WHERE " & XGT_SELECAO)
    If XGO_RSRELATORIO.EOF Then
        MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
        Me.MousePointer = vbDefault
        Exit Sub
    End If
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas WHERE empr_cd_empresa = " & PCodEmpresa)
  
    'Carrega os relatórios
    
    If XOrigem = "RelHistoricoPorPatrimonio" Then
      FrmVisRelatorios.Caption = "Relatório de Manutenção Preventiva por Patrimônio"
      Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelHistoricoPorPatrimonio.rpt")
    ElseIf XOrigem = "RelHistoricoPorStatus" Then
      FrmVisRelatorios.Caption = "Relatório de Manutenção Preventiva por Status"
      Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelHistoricoPorStatus.rpt")
    End If
  
    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
  
    'Ativa os Relatórios
    With XGR_RELATORIO.FormulaFields
        .GetItemByName("FiltroPeriodo").Text = Chr(34) & XLT_FILTROPERIODO & Chr(34)
        .GetItemByName("FiltroPatrimonio").Text = Chr(34) & XLT_FILTROPATRIMONIO & Chr(34)
        .GetItemByName("FiltroStatus").Text = Chr(34) & XLT_FILTROSTATUS & Chr(34)
        .GetItemByName("CodEmpresa").Text = Chr(34) & CStr(PCodEmpresa) & Chr(34)
        .GetItemByName("FiltroCCusto").Text = Chr(34) & XLT_FILTROCCUSTO & Chr(34)
    End With
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    Me.MousePointer = vbDefault
    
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
  
  CboSituacao.ListIndex = -1
  
End Sub

Private Sub Form_Activate()
     Set Formulario = FrmRelHistorico
     If XOrigem = "RelHistoricoPorPatrimonio" Then
       Me.Caption = "Histórico Por Patrimônio"
     ElseIf XOrigem = "RelHistoricoPorStatus" Then
       Me.Caption = "Histórico Por Status"
     End If
     
End Sub

Private Sub Form_Load()

  subConectarControleDadosNV DatPatrimonio, "SELECT * FROM Patrimonios WHERE empr_cd_Empresa=" & PCodEmpresa & " ORDER BY patr_tx_Especificacao", Estatico
   subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY cere_cd_estruturado", Estatico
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
