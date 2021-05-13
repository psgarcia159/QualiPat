VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form FrmRelDepreciacao 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Depreciação do Patrimônios"
   ClientHeight    =   2025
   ClientLeft      =   2475
   ClientTop       =   2460
   ClientWidth     =   9420
   Icon            =   "FrmRelDepreciacao.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2025
   ScaleWidth      =   9420
   StartUpPosition =   2  'CenterScreen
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
      Left            =   8115
      TabIndex        =   11
      Top             =   1620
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
      TabIndex        =   10
      Top             =   1620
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
      Height          =   1575
      Left            =   60
      TabIndex        =   0
      Top             =   -60
      Width           =   9330
      Begin MSDataListLib.DataCombo CboCategoria 
         Bindings        =   "FrmRelDepreciacao.frx":2AFA
         DataSource      =   "DatPcr"
         Height          =   330
         Left            =   2580
         TabIndex        =   5
         Top             =   660
         Width           =   6225
         _ExtentX        =   10980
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
      Begin MSMask.MaskEdBox MskCategoria 
         Height          =   315
         Left            =   1320
         TabIndex        =   4
         Top             =   660
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   12
         Mask            =   "999.99.99.99"
         PromptChar      =   " "
      End
      Begin MSMask.MaskEdBox MskPcr 
         Height          =   315
         Left            =   1320
         TabIndex        =   7
         Top             =   1095
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   20
         PromptChar      =   " "
      End
      Begin MSDataListLib.DataCombo CboPcr 
         Bindings        =   "FrmRelDepreciacao.frx":2B15
         DataSource      =   "DatPcr"
         Height          =   330
         Left            =   2580
         TabIndex        =   8
         Top             =   1080
         Width           =   6225
         _ExtentX        =   10980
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
      Begin Threed.SSCommand CmdLimparPcr 
         Height          =   315
         Left            =   8880
         TabIndex        =   9
         Top             =   1080
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmRelDepreciacao.frx":2B2A
         Picture         =   "FrmRelDepreciacao.frx":2F7C
      End
      Begin Threed.SSCommand cmdLimparCategoria 
         Height          =   315
         Left            =   8880
         TabIndex        =   6
         Top             =   660
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmRelDepreciacao.frx":308E
         Picture         =   "FrmRelDepreciacao.frx":34E0
      End
      Begin MSComCtl2.DTPicker DtpMesAno 
         Height          =   330
         Left            =   1320
         TabIndex        =   14
         Top             =   240
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   582
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "MM/yyyy"
         DateIsNull      =   -1  'True
         Format          =   55640067
         CurrentDate     =   37827.3952662037
      End
      Begin MSMask.MaskEdBox MskPatrimonio 
         Height          =   315
         Left            =   3660
         TabIndex        =   1
         Top             =   240
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   20
         PromptChar      =   " "
      End
      Begin MSDataListLib.DataCombo CboPatrimonios 
         Bindings        =   "FrmRelDepreciacao.frx":35F2
         Height          =   315
         Left            =   4920
         TabIndex        =   2
         Top             =   240
         Width           =   3885
         _ExtentX        =   6853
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
         Left            =   8880
         TabIndex        =   3
         Top             =   240
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmRelDepreciacao.frx":360E
         Picture         =   "FrmRelDepreciacao.frx":3A60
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
         Left            =   2655
         TabIndex        =   16
         Top             =   300
         Width           =   960
      End
      Begin VB.Label LblMesAno 
         Alignment       =   2  'Center
         Caption         =   "Mês/Ano:"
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
         Left            =   420
         TabIndex        =   15
         Top             =   330
         Width           =   855
      End
      Begin VB.Label LblPcr 
         Alignment       =   1  'Right Justify
         Caption         =   "Centro Custo :"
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
         Height          =   195
         Left            =   15
         TabIndex        =   13
         Top             =   1140
         Width           =   1260
      End
      Begin VB.Label Label7 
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
         Left            =   255
         TabIndex        =   12
         Top             =   705
         Width           =   1020
      End
   End
   Begin MSAdodcLib.Adodc datCategoria 
      Height          =   330
      Left            =   0
      Top             =   1620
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
   Begin MSAdodcLib.Adodc DatPcr 
      Height          =   330
      Left            =   2580
      Top             =   1620
      Visible         =   0   'False
      Width           =   2115
      _ExtentX        =   3731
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
   Begin MSAdodcLib.Adodc DatPatrimonio 
      Height          =   330
      Left            =   60
      Top             =   1680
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
End
Attribute VB_Name = "FrmRelDepreciacao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub CboCategoria_Change()

  If Not CboCategoria.Text = "" Then
    datCategoria.Recordset.Bookmark = CboCategoria.SelectedItem
    MskCategoria.PromptInclude = False
    MskCategoria.Text = datCategoria.Recordset.Fields("capa_cd_Estruturado").Value
    MskCategoria.PromptInclude = True
    If datCategoria.Recordset.Fields("capa_tx_tipo") = "S" Then
      MsgBox "Escolha uma categoria Analitica para cadastrar o Patrimonio", vbCritical, "Atenção"
      CboCategoria.SetFocus
      Exit Sub
    End If
  End If
  
End Sub

Private Sub CboPcr_Click(Area As Integer)
  If CboPcr.Text <> "" Then
    DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
    If DatPcr.Recordset.Fields("cere_tx_tipo") <> "A" Then
      MsgBox "Este item do Centro de Custo não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
      CboPcr.BoundText = MskPcr.Text
      CboPcr.SetFocus
      Exit Sub
    End If
    MskPcr.PromptInclude = False
    MskPcr.Text = CboPcr.BoundText
    MskPcr.PromptInclude = True
  End If
End Sub

Private Sub cmdCancelar_Click()
    Unload Me
End Sub
        
Private Sub CmdImprimir_Click()
  
    Dim XLT_FILTROMESANO As String 'Armazenar filtro do período escolhido
    Dim XLT_FILTROPATRIMONIO As String 'Patrimônio escolhido
    Dim XLT_FILTROCATEGORIA As String 'Categoria escolhido
    Dim XLT_FILTROCENTROCUSTO As String 'Categoria escolhido
    
    Me.MousePointer = vbHourglass
 
    XGT_SELECAO = ""
    XGT_CONJUNCAO = ""
  
    'Mês e Ano
    If Not IsNull(DtpMesAno.Value) Then
      XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "depr_cd_Mes = " & Month(DtpMesAno.Value) & " and depr_cd_Ano = " & Year(DtpMesAno.Value)
      XGT_CONJUNCAO = " AND "
      XLT_FILTROMESANO = "Mês/Ano: " & Format(DtpMesAno.Value, "mm/yyyy")
    Else
      XLT_FILTROMESANO = "Mês/Ano: Geral"
    End If
    
    'Patrimonio
    If XOrigem = "Patrimonio" Then
      If CboPatrimonios.BoundText <> "" Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
        "patr_cd_Patrimonio = '" & CboPatrimonios.BoundText & "'"
        XGT_CONJUNCAO = " AND "
        XLT_FILTROPATRIMONIO = "Patrimônio: " & CboPatrimonios.Text
      Else
        XLT_FILTROPATRIMONIO = "Patrimônio: Geral"
      End If
    End If
     
    'Categoria
    If CboCategoria.BoundText <> "" Then
      XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "depr_tx_Categoria= '" & datCategoria.Recordset!capa_tx_descricao & "'"
      XGT_CONJUNCAO = " AND "
      XLT_FILTROCATEGORIA = "Categoria: " & datCategoria.Recordset!capa_tx_descricao
    Else
      XLT_FILTROCATEGORIA = "Categoria: Geral"
    End If
    
    'Centro de Custo
    If CboPcr.BoundText <> "" Then
      XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "cere_cd_pcr= '" & DatPcr.Recordset!cere_cd_Pcr & "'"
      XGT_CONJUNCAO = " AND "
      XLT_FILTROCENTROCUSTO = "Centro de Custo: " & CboPcr.Text
    Else
      XLT_FILTROCENTROCUSTO = "Centro de Custo: Geral"
    End If
        
    'Filtra a empresa Ativa
    XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "empr_cd_Empresa = " & CStr(PCodEmpresa)
  
    'Abre os recordsets e verifica se eles possuem dados
     If XOrigem = "Categoria" Then
        Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsPATRelDepreciacao WHERE " & XGT_SELECAO)
     Else
        Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsPATDepreciacaoPatrimonio WHERE " & XGT_SELECAO & " ORDER BY patr_tx_especificacao")
     End If
    If XGO_RSRELATORIO.EOF Then
        MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
        Me.MousePointer = vbDefault
        Exit Sub
    End If
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas WHERE empr_cd_empresa = " & PCodEmpresa)
  
    'Carrega os relatórios
    If XOrigem = "Categoria" Then
      FrmVisRelatorios.Caption = "Relatório de Depreciação Mensal Por Categoria"
      Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDepreciacaoCategoria.rpt")
    Else
      FrmVisRelatorios.Caption = "Relatório de Depreciação Por Patrimônio"
      Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDepreciacaoPatrimonio.rpt")
    End If
  
    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
  
    'Ativa os Relatórios
    With XGR_RELATORIO.FormulaFields
        .GetItemByName("FiltroMesAno").Text = Chr(34) & XLT_FILTROMESANO & Chr(34)
        .GetItemByName("FiltroCentroCusto").Text = Chr(34) & XLT_FILTROCENTROCUSTO & Chr(34)
        .GetItemByName("FiltroCategoria").Text = Chr(34) & XLT_FILTROCATEGORIA & Chr(34)
        .GetItemByName("CodEmpresa").Text = Chr(34) & CStr(PCodEmpresa) & Chr(34)
        If XOrigem = "Patrimonio" Then
          .GetItemByName("FiltroPatrimonio").Text = Chr(34) & XLT_FILTROPATRIMONIO & Chr(34)
        End If
    End With
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    Me.MousePointer = vbDefault
    
End Sub
  
Private Sub CmdLimparPatrimonio_Click()
  
  CboPatrimonios.BoundText = ""
  Me.CboPatrimonios.Text = ""
  MskPatrimonio.Text = ""
  
  
End Sub



Private Sub CmdLimparCategoria_Click()
  
  CboCategoria.Text = ""
  CboCategoria.BoundText = ""
  MskCategoria.PromptInclude = False
  MskCategoria.Text = ""
  MskCategoria.PromptInclude = True
  
End Sub

Private Sub Form_Activate()
     Set Formulario = FrmRelManutencao
End Sub

Private Sub Form_Load()
  
  If XOrigem = "Patrimonio" Then
    Me.Caption = "Relatório de Depreciação Por Patrimônio"
  Else
    Me.Caption = "Relatório de Depreciação Mensal Por Categoria"
    DtpMesAno.CheckBox = False
    CboPatrimonios.Visible = False
    MskPatrimonio.Visible = False
    LblPatrimonio.Visible = False
    CmdLimparPatrimonio.Visible = False
  End If
  
  DtpMesAno.Value = Date
  MskPcr.Mask = pPCRmascara
  MskCategoria.Mask = pCategoriaMascara
  
  subConectarControleDadosNV datCategoria, "SELECT * FROM ConsPATComboCategoria WHERE empr_cd_empresa = " & PCodEmpresa & "AND capa_tx_tipo='A' ORDER BY capa_tx_Descricao", Estatico
  subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY cere_cd_estruturado", Estatico
  subConectarControleDadosNV DatPatrimonio, "SELECT * FROM Patrimonios WHERE empr_cd_Empresa=" & PCodEmpresa & " ORDER BY patr_tx_Especificacao", Estatico

End Sub

Private Sub MskCategoria_GotFocus()
    subSelecionaMSK MskCategoria
End Sub

Private Sub MskCategoria_LostFocus()
 
  MskCategoria.PromptInclude = False
  If MskCategoria.Text <> "" Then
      MskCategoria.PromptInclude = True
      CboCategoria.BoundText = MskCategoria.Text
      If CboCategoria.Text = "" Then
          MsgBox "Não existe item de Categoria com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
          MskCategoria.SetFocus
      End If
  Else
      CboCategoria.Text = ""
  End If
  MskCategoria.PromptInclude = True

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
  MskPcr.PromptInclude = False
  MskPcr.Text = ""
  MskPcr.PromptInclude = True
  CboPcr.BoundText = ""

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
    DatPatrimonio.Recordset.Bookmark = CboPatrimonios.SelectedItem
    MskPatrimonio.Text = CboPatrimonios.BoundText
  End If
  
End Sub
