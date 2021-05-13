VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form FrmManPatrimonio 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Manuteção de Patrimônios"
   ClientHeight    =   4860
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8070
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4860
   ScaleWidth      =   8070
   StartUpPosition =   1  'CenterOwner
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
      Left            =   2340
      TabIndex        =   2
      Top             =   4440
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
      Left            =   5160
      TabIndex        =   1
      Top             =   4440
      Width           =   1170
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   4335
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   7875
      _ExtentX        =   13891
      _ExtentY        =   7646
      _Version        =   393216
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      TabCaption(0)   =   "&Dados Cadastrais"
      TabPicture(0)   =   "FrmManPatrimonio.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "fraPatrimonio"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Frainfo"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).ControlCount=   2
      TabCaption(1)   =   "Manutenções &Preventivas"
      TabPicture(1)   =   "FrmManPatrimonio.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Frame1"
      Tab(1).ControlCount=   1
      Begin VB.Frame Frame1 
         Height          =   2835
         Left            =   -74760
         TabIndex        =   24
         Top             =   660
         Width           =   7455
         Begin VB.TextBox txtPeriodicidade 
            Height          =   300
            Left            =   1500
            MaxLength       =   10
            TabIndex        =   30
            Top             =   300
            Width           =   1980
         End
         Begin VB.TextBox txtDescricao 
            Height          =   1860
            Left            =   1500
            MaxLength       =   250
            MultiLine       =   -1  'True
            TabIndex        =   26
            Top             =   840
            Width           =   5760
         End
         Begin VB.TextBox Text1 
            Height          =   300
            Left            =   6000
            MaxLength       =   10
            TabIndex        =   25
            Top             =   360
            Width           =   1020
         End
         Begin VB.Label lbDescricao 
            BackStyle       =   0  'Transparent
            Caption         =   "Descrição do serviço:"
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
            Height          =   435
            Left            =   120
            TabIndex        =   29
            Top             =   840
            Width           =   1305
         End
         Begin VB.Label Label9 
            BackStyle       =   0  'Transparent
            Caption         =   "Prazo de Garantia (Dias):"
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
            Left            =   3660
            TabIndex        =   28
            Top             =   360
            Width           =   2235
         End
         Begin VB.Label lblperiodicidade 
            BackStyle       =   0  'Transparent
            Caption         =   "Periodicidade:"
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
            Left            =   120
            TabIndex        =   27
            Top             =   360
            Width           =   1560
         End
      End
      Begin VB.Frame Frainfo 
         Height          =   1755
         Left            =   180
         TabIndex        =   8
         Top             =   2340
         Width           =   7455
         Begin MSAdodcLib.Adodc DatPcr 
            Height          =   330
            Left            =   3480
            Top             =   1260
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
         Begin VB.TextBox TxtGarantia 
            Height          =   300
            Left            =   5580
            MaxLength       =   10
            TabIndex        =   11
            Top             =   720
            Width           =   1020
         End
         Begin VB.ComboBox CboStatus 
            Height          =   315
            ItemData        =   "FrmManPatrimonio.frx":0038
            Left            =   4140
            List            =   "FrmManPatrimonio.frx":0045
            Style           =   2  'Dropdown List
            TabIndex        =   10
            Top             =   300
            Width           =   2415
         End
         Begin VB.TextBox TxtVlCompra 
            Height          =   300
            Left            =   1800
            MaxLength       =   10
            TabIndex        =   9
            Top             =   300
            Width           =   1320
         End
         Begin MSComCtl2.DTPicker MskDtCompra 
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "dd/MM/yy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   3
            EndProperty
            Height          =   330
            Left            =   1800
            TabIndex        =   12
            Top             =   720
            Width           =   1305
            _ExtentX        =   2302
            _ExtentY        =   582
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   24510465
            CurrentDate     =   37180
         End
         Begin MSMask.MaskEdBox MskPcr 
            Height          =   330
            Left            =   1800
            TabIndex        =   13
            Top             =   1260
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   582
            _Version        =   393216
            MaxLength       =   20
            PromptChar      =   " "
         End
         Begin MSDataListLib.DataCombo CboPcr 
            Bindings        =   "FrmManPatrimonio.frx":0074
            DataSource      =   "DatPcr"
            Height          =   330
            Left            =   2880
            TabIndex        =   14
            Top             =   1260
            Width           =   3765
            _ExtentX        =   6641
            _ExtentY        =   582
            _Version        =   393216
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
            Left            =   6720
            TabIndex        =   15
            Top             =   1260
            Width           =   360
            _Version        =   65536
            _ExtentX        =   635
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmManPatrimonio.frx":0089
            Picture         =   "FrmManPatrimonio.frx":04DB
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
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
            ForeColor       =   &H00400040&
            Height          =   255
            Left            =   3360
            TabIndex        =   20
            Top             =   360
            Width           =   660
         End
         Begin VB.Label Label3 
            BackStyle       =   0  'Transparent
            Caption         =   "Prazo de Garantia (Dias):"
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
            Left            =   3300
            TabIndex        =   19
            Top             =   780
            Width           =   2235
         End
         Begin VB.Label Label4 
            BackStyle       =   0  'Transparent
            Caption         =   "Data Compra:"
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
            Left            =   180
            TabIndex        =   18
            Top             =   780
            Width           =   1455
         End
         Begin VB.Label Label6 
            BackStyle       =   0  'Transparent
            Caption         =   "Valor de Compra:"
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
            Left            =   180
            TabIndex        =   17
            Top             =   350
            Width           =   1605
         End
         Begin VB.Label LblPcr 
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
            Height          =   195
            Left            =   120
            TabIndex        =   16
            Top             =   1260
            Width           =   1260
         End
      End
      Begin VB.Frame fraPatrimonio 
         Height          =   1815
         Left            =   180
         TabIndex        =   3
         Top             =   480
         Width           =   7455
         Begin MSAdodcLib.Adodc datCategoria 
            Height          =   330
            Left            =   2940
            Top             =   660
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
         Begin VB.TextBox TxtEspecificacao 
            Height          =   615
            Left            =   2100
            MaxLength       =   250
            TabIndex        =   6
            Top             =   1080
            Width           =   5250
         End
         Begin VB.TextBox TxtCodigo 
            BeginProperty DataFormat 
               Type            =   1
               Format          =   """R$ ""#.##0,0000;(""R$ ""#.##0,0000)"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   2
            EndProperty
            Height          =   345
            Left            =   2100
            MaxLength       =   10
            TabIndex        =   4
            Top             =   200
            Width           =   2100
         End
         Begin MSDataListLib.DataCombo cbocategoria 
            Bindings        =   "FrmManPatrimonio.frx":05ED
            DataSource      =   "DatPcr"
            Height          =   330
            Left            =   2100
            TabIndex        =   21
            Top             =   660
            Width           =   4725
            _ExtentX        =   8334
            _ExtentY        =   582
            _Version        =   393216
            Style           =   2
            ListField       =   "capa_tx_Descricao"
            BoundColumn     =   "capa_cd_categoria"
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
         Begin Threed.SSCommand cmdLimparCategoria 
            Height          =   315
            Left            =   6960
            TabIndex        =   22
            Top             =   660
            Width           =   360
            _Version        =   65536
            _ExtentX        =   635
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmManPatrimonio.frx":0608
            Picture         =   "FrmManPatrimonio.frx":0A5A
         End
         Begin VB.Label Label7 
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
            ForeColor       =   &H00400040&
            Height          =   255
            Left            =   180
            TabIndex        =   23
            Top             =   720
            Width           =   1785
         End
         Begin VB.Label Label2 
            BackStyle       =   0  'Transparent
            Caption         =   "Especificação do Patrimônio :"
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
            Height          =   495
            Left            =   180
            TabIndex        =   7
            Top             =   1140
            Width           =   1830
         End
         Begin VB.Label Label5 
            BackStyle       =   0  'Transparent
            Caption         =   "Código do Patrimônio:"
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
            Left            =   180
            TabIndex        =   5
            Top             =   240
            Width           =   2040
         End
      End
   End
End
Attribute VB_Name = "FrmManPatrimonio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit



Private Sub CboPcr_Click(Area As Integer)
  If CboPcr.Text <> "" Then
    DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
    If DatPcr.Recordset.Fields("cere_tx_tipo") <> "A" Then
      MsgBox "Este item do Centro de Custo não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
      CboPcr.BoundText = MskPcr.Text
      CboPcr.SetFocus
      Exit Sub
    End If
    MskPcr.Text = CboPcr.BoundText
  End If
End Sub

Private Sub CmdGravar_Click()
    Dim nreg As Variant
    Dim XLO_RSPATRIMONIO As New ADODB.Recordset
    On Error GoTo TrataErro
    
    'Função para verificar preenchimento dos campos obrigatórios
    
    If FunObrigatorioTXT(TxtEspecificacao, "O preenchimento do campo Especificação é Obrigatório") Then Exit Sub
    
'    If VariasVezes Then
'        Conexao.BeginTrans
'    End If
    
    If XInserir = "I" Then
      'Abre o banco de Dados para inserção
      'XGT_SQL = "SELECT * FROM consPATmanutencao WHERE patr_cd_patrimonio = '-1'"
      XGT_SQL = "SELECT * FROM Patrimonios WHERE patr_cd_patrimonio = '-1'"
      SubQOpenRecordset XLO_RSPATRIMONIO, XGT_SQL, Dinamico
      XLO_RSPATRIMONIO.AddNew
    Else    'Alteração
      'XGT_SQL = "SELECT * FROM consPATManutencao WHERE patr_cd_patrimonio = '" & datPreventiva.Recordset.Fields("patr_cd_patrimonio") & "'"
      XGT_SQL = "SELECT * FROM Patrimonios WHERE patr_cd_patrimonio = '-1'"
      SubQOpenRecordset XLO_RSPATRIMONIO, XGT_SQL, Dinamico
      'ResFormulario.Edit
    End If
    
    XLO_RSPATRIMONIO!patr_cd_patrimonio = FunNulo(TxtCodigo.Text)
    XLO_RSPATRIMONIO!patr_tx_especificacao = FunNulo(TxtEspecificacao.Text)
    
    If TxtGarantia.Text <> "" Then
      XLO_RSPATRIMONIO!patr_nr_garantia = CDbl(TxtGarantia.Text)
    End If
    
    If Not CboStatus.Text = "" Then
      XLO_RSPATRIMONIO!patr_tx_status = Format$(CboStatus.ListIndex + 1, "00")
    End If
    
    If IsDate(MskDtCompra.Value) Then
      XLO_RSPATRIMONIO!patr_dt_compra = Format(MskDtCompra.Value, "DD/MM/YYYY")
    End If
    
    If TxtVlCompra.Text <> "" Then
      XLO_RSPATRIMONIO!patr_vl_compra = Format(TxtVlCompra.Text, "standard")
    End If
    
    If Not (cbocategoria.Text = "") Then
      XLO_RSPATRIMONIO!capa_cd_categoria = datCategoria.Recordset.Fields("capa_cd_categoria")
    End If
    
    XLO_RSPATRIMONIO!empr_cd_empresa = PCodEmpresa
    
    
'    If IsDate(MskDtUltManutencao.Value) Then
'        ResFormulario!prpa_dt_ultmanutencao = Format(MskDtUltManutencao.Value, "DD/MM/YYYY")
'    End If
    
    XLO_RSPATRIMONIO.Update
    
'    If VariasVezes Then
'        Conexao.CommitTrans
'    End If
    
'    If XInserir = "A" Then
'        nreg = datPreventiva.Recordset.Fields("patr_cd_patrimonio")
'        '''QRefresh Data1
'        'datPreventiva.Recordset.FindFirst "patr_cd_patrimonio = '" & nreg & "'"
'    Else
'        'xQuantANT = xQuantANT + 1
'        'xNumRegANT = QRecordCount(Data1)
'        'xNumRegANT = datPreventiva.Recordset.RecordCount
'        'MdiPrincipal.BarraStatus.Panels(2).Text = Str(xNumRegANT) + "/" + Str(xQuantANT)
'    End If
    

    
    'HabilitaBotoes
    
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

Private Sub Form_Load()
  subConectarControleDadosNV datCategoria, "SELECT * FROM CategoriaPatrimonio", Estatico
  subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY cere_cd_estruturado", Estatico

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

