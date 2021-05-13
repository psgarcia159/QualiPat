VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form FrmRelRelacaoPatrimonio 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relação de Patrimonios"
   ClientHeight    =   4455
   ClientLeft      =   2475
   ClientTop       =   2460
   ClientWidth     =   8565
   Icon            =   "FrmRelRelacaoPatrimonio.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4455
   ScaleWidth      =   8565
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
      Left            =   7290
      TabIndex        =   1
      Top             =   4000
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
      Left            =   6000
      TabIndex        =   0
      Top             =   4000
      Width           =   1215
   End
   Begin Threed.SSPanel SSPanel1 
      Height          =   3700
      Left            =   45
      TabIndex        =   2
      Top             =   10
      Width           =   8475
      _Version        =   65536
      _ExtentX        =   14949
      _ExtentY        =   6526
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.27
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.CheckBox chkTotalPorCategoria 
         Caption         =   "Mostrar total por categoria"
         Enabled         =   0   'False
         Height          =   375
         Left            =   1320
         TabIndex        =   22
         Top             =   3240
         Width           =   3000
      End
      Begin VB.Frame FraPeriodo 
         Caption         =   "Período de Compra"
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
         Left            =   1305
         TabIndex        =   13
         Top             =   0
         Width           =   5910
         Begin MSComCtl2.DTPicker DtpFim 
            Height          =   330
            Left            =   3540
            TabIndex        =   14
            Top             =   285
            Width           =   1545
            _ExtentX        =   2725
            _ExtentY        =   582
            _Version        =   393216
            CheckBox        =   -1  'True
            CustomFormat    =   "dd/MM/yy"
            DateIsNull      =   -1  'True
            Format          =   63438851
            CurrentDate     =   37735.5709259259
         End
         Begin MSComCtl2.DTPicker DtpInicio 
            Height          =   330
            Left            =   1185
            TabIndex        =   15
            Top             =   285
            Width           =   1545
            _ExtentX        =   2725
            _ExtentY        =   582
            _Version        =   393216
            CheckBox        =   -1  'True
            CustomFormat    =   "dd/MM/yy"
            DateIsNull      =   -1  'True
            Format          =   63438851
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
            Left            =   3150
            TabIndex        =   17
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
            Left            =   510
            TabIndex        =   16
            Top             =   330
            Width           =   735
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Ordem"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   630
         Left            =   1305
         TabIndex        =   10
         Top             =   2520
         Width           =   5910
         Begin VB.OptionButton OptDescricao 
            Caption         =   "Descrição"
            Height          =   195
            Left            =   1410
            TabIndex        =   12
            Top             =   300
            Value           =   -1  'True
            Width           =   1335
         End
         Begin VB.OptionButton OptCategoria 
            Caption         =   "Categoria"
            Height          =   195
            Left            =   3345
            TabIndex        =   11
            Top             =   300
            Width           =   1335
         End
      End
      Begin VB.Frame Frame2 
         Height          =   1590
         Left            =   45
         TabIndex        =   3
         Top             =   750
         Width           =   8355
         Begin VB.ComboBox CboStatus 
            Height          =   315
            ItemData        =   "FrmRelRelacaoPatrimonio.frx":2AFA
            Left            =   1335
            List            =   "FrmRelRelacaoPatrimonio.frx":2B10
            Style           =   2  'Dropdown List
            TabIndex        =   4
            Top             =   240
            Width           =   3525
         End
         Begin Threed.SSCommand CmdLimparStatus 
            Height          =   315
            Left            =   4875
            TabIndex        =   5
            Top             =   225
            Width           =   360
            _Version        =   65536
            _ExtentX        =   635
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmRelRelacaoPatrimonio.frx":2B6C
            Picture         =   "FrmRelRelacaoPatrimonio.frx":2B88
         End
         Begin MSDataListLib.DataCombo CboCategoria 
            Bindings        =   "FrmRelRelacaoPatrimonio.frx":2C9A
            Height          =   330
            Left            =   1320
            TabIndex        =   6
            Top             =   630
            Width           =   6435
            _ExtentX        =   11351
            _ExtentY        =   582
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "capa_tx_Descricao"
            BoundColumn     =   "capa_cd_Estruturado"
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
            Left            =   7830
            TabIndex        =   7
            Top             =   615
            Width           =   360
            _Version        =   65536
            _ExtentX        =   635
            _ExtentY        =   582
            _StockProps     =   78
            MouseIcon       =   "FrmRelRelacaoPatrimonio.frx":2CB5
            Picture         =   "FrmRelRelacaoPatrimonio.frx":3107
         End
         Begin MSMask.MaskEdBox MskPcr 
            Height          =   330
            Left            =   1320
            TabIndex        =   19
            Top             =   1080
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   582
            _Version        =   393216
            MaxLength       =   20
            PromptChar      =   " "
         End
         Begin MSDataListLib.DataCombo CboPcr 
            Bindings        =   "FrmRelRelacaoPatrimonio.frx":3219
            Height          =   330
            Left            =   2100
            TabIndex        =   20
            Top             =   1080
            Width           =   5715
            _ExtentX        =   10081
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
            Left            =   7830
            TabIndex        =   21
            Top             =   1080
            Width           =   360
            _Version        =   65536
            _ExtentX        =   635
            _ExtentY        =   582
            _StockProps     =   78
            MouseIcon       =   "FrmRelRelacaoPatrimonio.frx":322E
            Picture         =   "FrmRelRelacaoPatrimonio.frx":3680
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
            Left            =   120
            TabIndex        =   18
            Top             =   1200
            Width           =   1200
         End
         Begin VB.Label LblStatus 
            Alignment       =   1  'Right Justify
            Caption         =   "Status:"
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
            Left            =   615
            TabIndex        =   9
            Top             =   285
            Width           =   675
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
            Left            =   90
            TabIndex        =   8
            Top             =   690
            Width           =   1200
         End
      End
   End
   Begin MSAdodcLib.Adodc DatPcr 
      Height          =   330
      Left            =   90
      Top             =   4000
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
   Begin MSAdodcLib.Adodc DatCategoria 
      Height          =   330
      Left            =   2760
      Top             =   4000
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
End
Attribute VB_Name = "FrmRelRelacaoPatrimonio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Adodc1_WillMove(ByVal adReason As ADODB.EventReasonEnum, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)

End Sub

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
    Dim XLT_FILTROSTATUS As String  'Corretor escolhido
    Dim XLT_FILTROCATEGORIA As String  'Armazenar filtro de categoria
    Dim XLT_FILTROCCUSTO As String  'Armazenar filtro de centro de custo
    Dim XLT_CAMPODATA As String
    
    Me.MousePointer = vbHourglass
 
    XGT_SELECAO = ""
    XGT_CONJUNCAO = ""
  
    'Período
    XLT_CAMPODATA = " patr_dt_Compra "
    If (Not IsNull(DtpInicio.Value)) And (Not IsNull(DtpFim.Value)) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
        XLT_CAMPODATA & " >= " & FunNuloData(DtpInicio.Value, NomeSgbd) & "" & _
        " AND " & XLT_CAMPODATA & " <= " & FunNuloData(DtpFim.Value, NomeSgbd) & ""
        XGT_CONJUNCAO = " AND "
        XLT_FILTROPERIODO = "Período: " & Format$(DtpInicio.Value, "dd/mm/yy") & " a " & Format$(DtpFim.Value, "dd/mm/yy")
    ElseIf (Not IsNull(DtpInicio.Value)) And (IsNull(DtpFim.Value)) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
        XLT_CAMPODATA & " >= " & FunNuloData(DtpInicio.Value, NomeSgbd) & ""
        XGT_CONJUNCAO = " AND "
        XLT_FILTROPERIODO = "Período: A partir de " & Format$(DtpInicio.Value, "dd/mm/yy")
    ElseIf (IsNull(DtpInicio.Value)) And (Not IsNull(DtpFim.Value)) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
        XLT_CAMPODATA & " <= " & FunNuloData(DtpFim.Value, NomeSgbd) & ""
        XGT_CONJUNCAO = " AND "
        XLT_FILTROPERIODO = "Período: Até " & Format$(DtpFim.Value, "dd/mm/yy")
    Else
        XLT_FILTROPERIODO = "Período: Geral"
    End If

     'Status
     If CboStatus.Text <> "" Then
       XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
       "patr_tx_Status = '" & Format(CboStatus.ListIndex + 1, "00") & "'"
       XGT_CONJUNCAO = " AND "
       XLT_FILTROSTATUS = "Status: " & CboStatus.Text
     Else
        XLT_FILTROSTATUS = "Status: Geral"
     End If
     
    'Categoria
        If Trim$(CboCategoria.Text) <> "" Then
        DatCategoria.Recordset.bookmark = CboCategoria.SelectedItem
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
            "capa_cd_Categoria = '" & DatCategoria.Recordset.Fields("capa_cd_Categoria") & "'"
        XGT_CONJUNCAO = " AND "
        XLT_FILTROCATEGORIA = "Categoria: " + DatCategoria.Recordset.Fields("capa_cd_Estruturado") + _
            " - " + DatCategoria.Recordset.Fields("capa_tx_Descricao")
    Else
        XLT_FILTROCATEGORIA = "Categoria: Geral"
    End If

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
    XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "empr_cd_Empresa = " & CStr(PCodEmpresa) + " ORDER BY capa_cd_estruturado"
  
    'Abre os recordsets e verifica se eles possuem dados
    'Dim XGO_RSSUBREL As New ADODB.Recordset
    If OptDescricao.Value = True Then
      Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsPATRelRelacaoPatrimonio WHERE " & XGT_SELECAO)
    Else
      Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsPATRelRelacaoPatrimonio WHERE " & XGT_SELECAO)
    '  Set XGO_RSSUBREL = ConexaoRelatorio.Execute("SELECT * FROM ConsPATRelRelacaoPatrimonio WHERE " & XGT_SELECAO)
    End If
      
    If XGO_RSRELATORIO.EOF Then
        MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
        Me.MousePointer = vbDefault
        Exit Sub
    End If
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas WHERE empr_cd_empresa = " & PCodEmpresa)
    
    'Carrega os relatórios
    FrmVisRelatorios.Caption = "Relatório de Relação de Patrimonios"
    If OptDescricao.Value = True Then
      Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelRelacaoDePatrimonios.rpt")
    Else
        If chkTotalPorCategoria.Value = Unchecked Then
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelRelacaoDePatrimoniosCat.rpt")
        Else
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelRelacaoDePatrimoniosCatTotal.rpt")
        End If
    End If
    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
    
    'Ativa os Relatórios
    With XGR_RELATORIO.FormulaFields
        .GetItemByName("FiltroPeriodo").Text = Chr(34) & XLT_FILTROPERIODO & Chr(34)
        .GetItemByName("FiltroStatus").Text = Chr(34) & XLT_FILTROSTATUS & Chr(34)
        .GetItemByName("FiltroCategoria").Text = Chr(34) & XLT_FILTROCATEGORIA & Chr(34)
        .GetItemByName("FiltroCCusto").Text = Chr(34) & XLT_FILTROCCUSTO & Chr(34)
        .GetItemByName("CodEmpresa").Text = Chr(34) & CStr(PCodEmpresa) & Chr(34)
    End With
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    'FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSSUBREL, "SubRel"
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    Me.MousePointer = vbDefault
    
End Sub
  
Private Sub CmdLimparIdentif_Click()
    CboCategoria.BoundText = 0
    CboCategoria.Text = ""
End Sub


Private Sub CmdLimparStatus_Click()
  
  CboStatus.ListIndex = -1
  
End Sub

Private Sub Form_Activate()
     Set Formulario = FrmRelRelacaoPatrimonio
End Sub

Private Sub Form_Load()
    subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY DESCCOMBO", Estatico
    subConectarControleDadosNV DatCategoria, "SELECT * FROM CategoriaPatrimonio WHERE capa_tx_tipo = 'A' ORDER BY capa_tx_Descricao", Estatico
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

Private Sub CmdLimparIdentifCR_Click()
    CboPcr.BoundText = 0
    CboPcr.Text = ""
    MskPcr.Text = ""
End Sub

Private Sub OptCategoria_Click()
    chkTotalPorCategoria.Enabled = True
End Sub

Private Sub OptDescricao_Click()
    chkTotalPorCategoria.Value = Unchecked
    chkTotalPorCategoria.Enabled = False
End Sub
