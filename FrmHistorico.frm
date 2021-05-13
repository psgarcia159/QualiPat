VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form FrmMovHistorico 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Realizar Preventiva"
   ClientHeight    =   5325
   ClientLeft      =   45
   ClientTop       =   1020
   ClientWidth     =   9360
   Icon            =   "FrmHistorico.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5325
   ScaleWidth      =   9360
   Begin TabDlg.SSTab SSTab1 
      Height          =   3285
      Left            =   0
      TabIndex        =   9
      Top             =   1560
      Width           =   9375
      _ExtentX        =   16536
      _ExtentY        =   5794
      _Version        =   393216
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      TabCaption(0)   =   "Dados &Gerais"
      TabPicture(0)   =   "FrmHistorico.frx":0442
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "FraSolicitacao"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "FraManutencao"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "FraPreventiva"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "FraDadosGerais"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).ControlCount=   4
      TabCaption(1)   =   "Informações do &Serviço"
      TabPicture(1)   =   "FrmHistorico.frx":045E
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Label3"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "Label5"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).Control(2)=   "CmdLimparFornecedor"
      Tab(1).Control(2).Enabled=   0   'False
      Tab(1).Control(3)=   "DtpDevolucao"
      Tab(1).Control(3).Enabled=   0   'False
      Tab(1).Control(4)=   "CboFornecedor"
      Tab(1).Control(4).Enabled=   0   'False
      Tab(1).Control(5)=   "DatFornecedor"
      Tab(1).Control(5).Enabled=   0   'False
      Tab(1).Control(6)=   "FraInformacoes"
      Tab(1).Control(6).Enabled=   0   'False
      Tab(1).Control(7)=   "FraRealizado"
      Tab(1).Control(7).Enabled=   0   'False
      Tab(1).ControlCount=   8
      Begin VB.Frame FraDadosGerais 
         Height          =   1095
         Left            =   120
         TabIndex        =   35
         Top             =   1320
         Width           =   9135
         Begin VB.ComboBox CboSituacao 
            Height          =   315
            ItemData        =   "FrmHistorico.frx":047A
            Left            =   6765
            List            =   "FrmHistorico.frx":048D
            Style           =   2  'Dropdown List
            TabIndex        =   36
            Top             =   600
            Width           =   2070
         End
         Begin MSComCtl2.DTPicker DtpCliente 
            Height          =   330
            Left            =   6795
            TabIndex        =   37
            Top             =   120
            Width           =   1425
            _ExtentX        =   2514
            _ExtentY        =   582
            _Version        =   393216
            CheckBox        =   -1  'True
            CustomFormat    =   "dd/MM/yy"
            DateIsNull      =   -1  'True
            Format          =   3866627
            CurrentDate     =   37727.5077199074
         End
         Begin MSComCtl2.DTPicker DtpConclusao 
            Height          =   330
            Left            =   2760
            TabIndex        =   40
            Top             =   600
            Width           =   1365
            _ExtentX        =   2408
            _ExtentY        =   582
            _Version        =   393216
            CheckBox        =   -1  'True
            CustomFormat    =   "dd/MM/yy"
            DateIsNull      =   -1  'True
            Format          =   3866627
            CurrentDate     =   37727.507962963
         End
         Begin MSComCtl2.DTPicker DtpServico 
            Height          =   330
            Left            =   2760
            TabIndex        =   42
            Top             =   120
            Width           =   1365
            _ExtentX        =   2408
            _ExtentY        =   582
            _Version        =   393216
            CustomFormat    =   "dd/MM/yy"
            Format          =   3866627
            CurrentDate     =   37180
         End
         Begin VB.Label Label2 
            Caption         =   "Solicitação do Serviço:"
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
            Left            =   660
            TabIndex        =   43
            Top             =   240
            Width           =   2070
         End
         Begin VB.Label Label8 
            Caption         =   "Conclusão:"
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
            Left            =   1560
            TabIndex        =   41
            Top             =   660
            Width           =   1050
         End
         Begin VB.Label Label9 
            BackStyle       =   0  'Transparent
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
            Left            =   5865
            TabIndex        =   39
            Top             =   675
            Width           =   870
         End
         Begin VB.Label LblLocal 
            Caption         =   "Cliente Atendido em:"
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
            Left            =   4980
            TabIndex        =   38
            Top             =   240
            Width           =   1875
         End
      End
      Begin VB.Frame FraRealizado 
         Caption         =   "Serviços Realizados"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1095
         Left            =   -74940
         TabIndex        =   33
         Top             =   1740
         Width           =   9210
         Begin VB.TextBox TxtRealizado 
            Height          =   765
            Left            =   105
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   34
            Tag             =   "Altera"
            Top             =   240
            Width           =   9045
         End
      End
      Begin VB.Frame FraPreventiva 
         Caption         =   "Preventiva"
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
         Left            =   3420
         TabIndex        =   28
         Top             =   2520
         Width           =   5805
         Begin MSDataListLib.DataCombo CboPreventiva 
            Bindings        =   "FrmHistorico.frx":04ED
            Height          =   315
            Left            =   120
            TabIndex        =   5
            Top             =   240
            Width           =   5625
            _ExtentX        =   9922
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "mapr_tx_Descricao"
            BoundColumn     =   "mapr_cd_ManuPreventiva"
            Text            =   "CboPreventiva"
         End
         Begin MSAdodcLib.Adodc DatPreventiva 
            Height          =   330
            Left            =   300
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
            Caption         =   "DatPreventiva"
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
      Begin VB.Frame FraManutencao 
         Caption         =   "Tipo de Manutenção:"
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
         Left            =   120
         TabIndex        =   27
         Top             =   2520
         Width           =   3225
         Begin VB.OptionButton OptCorretiva 
            Caption         =   "Corretiva"
            Height          =   315
            Left            =   1920
            TabIndex        =   4
            Top             =   240
            Width           =   1065
         End
         Begin VB.OptionButton OptPreventiva 
            Caption         =   "Preventiva"
            Height          =   315
            Left            =   420
            TabIndex        =   3
            Top             =   240
            Value           =   -1  'True
            Width           =   1065
         End
      End
      Begin VB.Frame FraInformacoes 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   660
         Left            =   -74880
         TabIndex        =   20
         Top             =   960
         Width           =   9150
         Begin VB.TextBox TxtAdicional 
            Height          =   315
            Left            =   4620
            MaxLength       =   8
            TabIndex        =   31
            Top             =   240
            Width           =   1185
         End
         Begin VB.TextBox TxtGarantia 
            Height          =   315
            Left            =   8460
            MaxLength       =   5
            TabIndex        =   8
            Top             =   240
            Width           =   570
         End
         Begin VB.TextBox TxtValor 
            Height          =   315
            Left            =   1620
            MaxLength       =   8
            TabIndex        =   7
            Top             =   240
            Width           =   1185
         End
         Begin VB.Label LblAdicional 
            Alignment       =   1  'Right Justify
            Caption         =   "Valor Adicional:"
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
            Left            =   3180
            TabIndex        =   32
            Top             =   300
            Width           =   1395
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            Caption         =   "Valor do Serviço:"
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
            TabIndex        =   26
            Top             =   270
            Width           =   1515
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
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
            Height          =   255
            Left            =   6120
            TabIndex        =   25
            Top             =   300
            Width           =   2235
         End
      End
      Begin VB.Frame FraSolicitacao 
         Caption         =   "Solicitação"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   915
         Left            =   120
         TabIndex        =   10
         Top             =   360
         Width           =   9150
         Begin VB.TextBox TxtSolicitacao 
            Height          =   630
            Left            =   105
            MaxLength       =   250
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   2
            Top             =   195
            Width           =   8850
         End
      End
      Begin MSAdodcLib.Adodc DatFornecedor 
         Height          =   330
         Left            =   -71040
         Top             =   480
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
         Caption         =   "DatFornecedor"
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
      Begin MSDataListLib.DataCombo CboFornecedor 
         Bindings        =   "FrmHistorico.frx":0509
         Height          =   315
         Left            =   -73740
         TabIndex        =   6
         Top             =   480
         Width           =   4725
         _ExtentX        =   8334
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "focl_tx_RazaoSocial"
         BoundColumn     =   "focl_cd_FornCli"
         Text            =   "CboFornecedor"
      End
      Begin MSComCtl2.DTPicker DtpDevolucao 
         Height          =   330
         Left            =   -67335
         TabIndex        =   44
         Top             =   480
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   582
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "dd/MM/yy"
         DateIsNull      =   -1  'True
         Format          =   3866627
         CurrentDate     =   37728.5397106481
      End
      Begin Threed.SSCommand CmdLimparFornecedor 
         Height          =   330
         Left            =   -68880
         TabIndex        =   46
         Top             =   480
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   582
         _StockProps     =   78
         ForeColor       =   -2147483633
         MouseIcon       =   "FrmHistorico.frx":0525
         Picture         =   "FrmHistorico.frx":0977
      End
      Begin VB.Label Label5 
         Caption         =   "Devolução:"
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
         Left            =   -68400
         TabIndex        =   45
         Top             =   540
         Width           =   1035
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "Fornecedor:"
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
         Left            =   -74865
         TabIndex        =   24
         Top             =   540
         Width           =   1065
      End
   End
   Begin Threed.SSPanel PanDadosGerais 
      Height          =   1455
      Left            =   0
      TabIndex        =   11
      Top             =   60
      Width           =   9345
      _Version        =   65536
      _ExtentX        =   16484
      _ExtentY        =   2566
      _StockProps     =   15
      BackColor       =   -2147483644
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BorderWidth     =   1
      BevelInner      =   1
      Begin MSAdodcLib.Adodc DatPatrimonio 
         Height          =   330
         Left            =   4740
         Top             =   60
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
         Left            =   1200
         TabIndex        =   0
         Top             =   75
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   20
         PromptChar      =   " "
      End
      Begin MSDataListLib.DataCombo CboPatrimonios 
         Bindings        =   "FrmHistorico.frx":0A89
         Height          =   315
         Left            =   2520
         TabIndex        =   1
         Top             =   60
         Width           =   5685
         _ExtentX        =   10028
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "patr_tx_Especificacao"
         BoundColumn     =   "patr_cd_Patrimonio"
         Text            =   "CboPatrimonio"
      End
      Begin VB.Label LblLocalizacao 
         BackStyle       =   0  'Transparent
         Caption         =   "Desenvolvimento"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   240
         Left            =   1320
         TabIndex        =   23
         Top             =   1140
         Width           =   7710
      End
      Begin VB.Label Label1 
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
         Left            =   180
         TabIndex        =   22
         Top             =   120
         Width           =   960
      End
      Begin VB.Label lbLocalizacao 
         Caption         =   "Localização:"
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
         Left            =   180
         TabIndex        =   21
         Top             =   1140
         Width           =   1260
      End
      Begin VB.Label LblUltManutencao 
         BackStyle       =   0  'Transparent
         Caption         =   "10/02/03"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   240
         Left            =   8400
         TabIndex        =   19
         Top             =   540
         Width           =   855
      End
      Begin VB.Label LblUltManutencaoII 
         Caption         =   "Última Manutenção:"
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
         Left            =   6660
         TabIndex        =   18
         Top             =   540
         Width           =   1725
      End
      Begin VB.Label LblGarantia 
         BackStyle       =   0  'Transparent
         Caption         =   "10/10/03"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   240
         Left            =   5520
         TabIndex        =   17
         Top             =   540
         Width           =   945
      End
      Begin VB.Label LblGarantiaII 
         Caption         =   "Garantia até:"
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
         Left            =   4380
         TabIndex        =   16
         Top             =   525
         Width           =   1140
      End
      Begin VB.Label LblFornecedorII 
         Caption         =   "Fornecedor:"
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
         Left            =   180
         TabIndex        =   15
         Top             =   840
         Width           =   1095
      End
      Begin VB.Label LblFornecedor 
         BackStyle       =   0  'Transparent
         Caption         =   "Qualidados"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   240
         Left            =   1320
         TabIndex        =   14
         Top             =   825
         Width           =   7860
      End
      Begin VB.Label Label14 
         Caption         =   "Situação Atual do Bem:"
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
         Left            =   180
         TabIndex        =   13
         Top             =   540
         Width           =   2025
      End
      Begin VB.Label LblSituacao 
         BackStyle       =   0  'Transparent
         Caption         =   "Em Uso"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   240
         Left            =   2220
         TabIndex        =   12
         Top             =   540
         Width           =   1875
      End
   End
   Begin Threed.SSCommand CmdGravar 
      Height          =   330
      Left            =   2565
      TabIndex        =   29
      Top             =   4920
      Width           =   1365
      _Version        =   65536
      _ExtentX        =   2408
      _ExtentY        =   582
      _StockProps     =   78
      Caption         =   "&Gravar"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin Threed.SSCommand CmdDesistir 
      Height          =   330
      Left            =   5400
      TabIndex        =   30
      Top             =   4920
      Width           =   1365
      _Version        =   65536
      _ExtentX        =   2408
      _ExtentY        =   582
      _StockProps     =   78
      Caption         =   "&Sair"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
End
Attribute VB_Name = "FrmMovHistorico"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Function FunChecarCampos()
  
  FunChecarCampos = False
  If FunObrigatorioCBO(CboPatrimonios, "O preenchimento do campo Bem é obrigatório.") Then Exit Function
  If FunObrigatorioTXT(TxtSolicitacao, "O preenchimento do campo Solicitação é obrigatório.") Then Exit Function
      
  If CboSituacao.ListIndex = 2 Then
      If IsNull(DtpCliente.Value) Then
          MsgBox "A data de atendimento ao cliente é obrigatória.", vbCritical, "ATENÇÃO"
          DtpCliente.SetFocus
          Exit Function
      End If
  ElseIf CboSituacao.ListIndex = 3 Then
      If IsNull(DtpDevolucao.Value) Then
          MsgBox "A data de previsão de devolução é obrigatória.", vbCritical, "ATENÇÃO"
          DtpDevolucao.SetFocus
          Exit Function
      End If
  ElseIf CboSituacao.ListIndex = 4 Then
      If IsNull(DtpConclusao.Value) Then
          MsgBox "A data de conclusão é obrigatória.", vbCritical, "ATENÇÃO"
          DtpConclusao.SetFocus
          Exit Function
      End If
  End If
  If CboSituacao.Text = "" Then
    MsgBox "A situação é obrigatória", vbCritical, "ATENÇÃO"
    CboSituacao.SetFocus
    Exit Function
  End If
  If OptPreventiva.Value = True Then
    If CboPreventiva.Text = "" Then
      MsgBox "A preventiva é obrigatória", vbCritical, "ATENÇÃO"
      Exit Function
    End If
  End If
  FunChecarCampos = True
  
End Function

Sub SubPreencherCampos1()
  
  Dim XLO_HISTORICO As New ADODB.Recordset
  
  SubQOpenRecordset XLO_HISTORICO, "SELECT * FROM HistManutencao WHERE hima_cd_Historico = " & Chave, Estatico
  
  
  DtpServico.Value = XLO_HISTORICO!hima_dt_servico
  TxtSolicitacao.Text = XLO_HISTORICO!hima_tx_solicitacao
  DtpCliente.Value = FunNulo(XLO_HISTORICO!hima_dt_atendecliente)
  DtpConclusao.Value = FunNulo(XLO_HISTORICO!hima_dt_conclusao)
  CboSituacao.ListIndex = Val(XLO_HISTORICO!hima_tx_Status) - 1
  TxtValor.Text = Format(XLO_HISTORICO!hima_vl_servico, "standard")
  TxtGarantia.Text = XLO_HISTORICO!hima_nr_garantia
  DtpDevolucao.Value = FunNulo(XLO_HISTORICO!hima_dt_devolucao)
  TxtRealizado.Text = XLO_HISTORICO!hima_tx_servrealizado
  If XLO_HISTORICO!hima_tx_tipo = "P" Then
     OptPreventiva.Value = True
     CboPreventiva.BoundText = XLO_HISTORICO!mapr_cd_Preventiva
  Else
     OptCorretiva.Value = True
  End If
  
  CboPatrimonios.BoundText = XLO_HISTORICO!patr_cd_Patrimonio
  
  XLO_HISTORICO.Close
  Set XLO_HISTORICO = Nothing
  
End Sub

Sub SubPreencherCampos2()
     
   Dim XLO_PATRIMONIO As New ADODB.Recordset
   
   SubQOpenRecordset XLO_PATRIMONIO, "SELECT ConsPATGeral.*," & _
     "(SELECT MAX(hima_dt_Conclusao) FROM HistManutencao WHERE patr_cd_Patrimonio='" & CboPatrimonios.BoundText & "') as UltimaManutencao " & _
     " FROM ConsPATGeral WHERE patr_cd_Patrimonio = '" & CboPatrimonios.BoundText & "'", Estatico
   
   'SubQOpenRecordset XLO_PATRIMONIO, "SELECT ConsPATGeral.*" & _
     " FROM ConsPATGeral WHERE patr_cd_Patrimonio = '" & CboPatrimonios.BoundText & "'", Estatico
   
   Select Case XLO_PATRIMONIO!patr_tx_status
     Case "01"
       LblSituacao.Caption = "01 - Em Uso"
     Case "02"
       LblSituacao.Caption = "02 - Parado"
     Case "03"
       LblSituacao.Caption = "03 - Em Manutenção"
   End Select
   
   If XLO_PATRIMONIO!patr_nr_garantia <> 0 Then
     LblGarantia.Caption = Format(DateAdd("d", XLO_PATRIMONIO!patr_nr_garantia, XLO_PATRIMONIO!patr_dt_compra), "dd/mm/yy")
   Else
     LblGarantia.Caption = ""
   End If
   
   If LblGarantia.Caption <> "" Then
       If CDate(LblGarantia.Caption) >= CDate(Format(Date, "dd/mm/yy")) Then
           LblGarantia.ForeColor = vbBlue
           TxtGarantia.Enabled = True
       Else
           LblGarantia.ForeColor = vbRed
           TxtGarantia.Enabled = False
       End If
   End If
   
   LblFornecedor.Caption = FunNulo(XLO_PATRIMONIO!focl_tx_fantasia)
   LblUltManutencao.Caption = FunNulo(Format(XLO_PATRIMONIO!UltimaManutencao, "dd/mm/yy"))
   LblLocalizacao.Caption = FunNulo(XLO_PATRIMONIO!cere_tx_descricao)
   
   If CboPreventiva.Text <> "" Then
     TxtValor.Enabled = False
   End If
   
End Sub

Private Sub CboFornecedor_Change()
  
  If CboFornecedor.BoundText <> "" Then
    If CboSituacao.ListIndex = 4 Then
      DtpDevolucao.Value = Date
    End If
  Else
    DtpDevolucao.Value = Null
  End If
  
End Sub

Private Sub CboPatrimonios_Change()
  
  If CboPatrimonios.Text <> "" Then
    datPatrimonio.Recordset.bookmark = CboPatrimonios.SelectedItem
    MskPatrimonio.Text = CboPatrimonios.BoundText
    Call SubPreencherCampos2
  End If
  
End Sub

Private Sub CboPreventiva_Change()
  
  Dim XLO_PREVENTIVA As New ADODB.Recordset
  If XOrigem = "TelaMovHistorico" Then
    SubQOpenRecordset XLO_PREVENTIVA, "SELECT * FROM ManuPreventiva WHERE mapr_cd_ManuPreventiva=" & CboPreventiva.BoundText, Estatico
    TxtValor.Text = Format(XLO_PREVENTIVA!mapr_vl_Valor, "standard")
    XLO_PREVENTIVA.Close
    Set XLO_PREVENTIVA = Nothing
  End If
  
End Sub

Private Sub CboSituacao_Click()
   
  
  Select Case CboSituacao.ListIndex
    Case 0
      DtpCliente.Value = Null
      DtpDevolucao.Value = Null
      DtpConclusao.Value = Null
    Case 2
      If IsNull(DtpCliente.Value) Then
        DtpCliente.Value = Date
      End If
      DtpConclusao.Value = Null
    Case 3
      If IsNull(DtpCliente.Value) Then
        DtpCliente.Value = Date
      End If
      DtpConclusao.Value = Null
    Case 4
      If IsNull(DtpCliente.Value) Then
        DtpCliente.Value = Date
      End If
      If IsNull(DtpDevolucao.Value) Then
        If CboFornecedor.BoundText <> "" Then
          DtpDevolucao.Value = Date
        End If
      End If
      If IsNull(DtpConclusao.Value) Then
        DtpConclusao.Value = Date
      End If
  End Select

End Sub

Private Sub CmdGravar_Click()
        
    On Error GoTo TrataErro
    
    Dim XLT_SQL As String
    Dim XLT_TIPO As String 'Tipo da manutenção
    Dim XLT_DEFAULT As String 'Situação default do patrimônio
    Dim XLT_SITUACAO As String 'Situação do patrimônio
    Dim XLO_HISTORICO As New ADODB.Recordset
    Dim XLO_PREVENTIVA As New ADODB.Recordset 'Armazena a periodicidade da preventiva para determinado patrimônio
    Dim XLD_PROXIMADATA As Date 'Data da próxima manutenção preventiva
    
    If FunChecarCampos Then
    
      If OptCorretiva.Value Then 'Verifica o tipo de manutenção selecionada
          XLT_TIPO = "C" 'C: Corretiva
      Else
          XLT_TIPO = "P" 'P: Preventiva
      End If
      
      Conexao.BeginTrans
      
      If XInserir = "I" Then
        SubQOpenRecordset XLO_HISTORICO, "SELECT * FROM HistManutencao WHERE hima_cd_Historico=-1", Dinamico
        XLO_HISTORICO.AddNew
        XLO_HISTORICO!empr_cd_Empresa = PCodEmpresa
        XLO_HISTORICO!patr_cd_Patrimonio = CboPatrimonios.BoundText
      Else
        SubQOpenRecordset XLO_HISTORICO, "SELECT * FROM HistManutencao WHERE hima_cd_Historico=" & Chave, Dinamico
      End If
      
      XLO_HISTORICO!focl_cd_fornecedor = funNull(CboFornecedor.BoundText)
      XLO_HISTORICO!hima_tx_solicitacao = TxtSolicitacao.Text
      XLO_HISTORICO!hima_dt_servico = DtpServico.Value
      XLO_HISTORICO!hima_dt_atendecliente = DtpCliente.Value
      XLO_HISTORICO!hima_dt_conclusao = DtpConclusao.Value
      XLO_HISTORICO!hima_tx_Status = Format(CboSituacao.ListIndex + 1, "00")
      'Se for para Cancelado entao nao existe valor do serviço
      If Not (CboSituacao.ListIndex = 1) Then 'listindex = 01 - Cancelado
        XLO_HISTORICO!hima_vl_servico = FunNuloVal(FunTrataFloat(TxtValor.Text))
        XLO_HISTORICO!hima_vl_Adicional = FunNuloVal(FunTrataFloat(TxtAdicional.Text))
      Else
        XLO_HISTORICO!hima_vl_servico = 0
        XLO_HISTORICO!hima_vl_Adicional = 0
      End If
      XLO_HISTORICO!hima_tx_tipo = XLT_TIPO
      XLO_HISTORICO!hima_nr_garantia = FunNuloVal(TxtGarantia.Text)
      XLO_HISTORICO!hima_dt_devolucao = DtpDevolucao.Value
      XLO_HISTORICO!hima_tx_servrealizado = TxtRealizado.Text
      XLO_HISTORICO!mapr_cd_Preventiva = funNull(CboPreventiva.BoundText)
      XLO_HISTORICO.Update
      Chave = XLO_HISTORICO!hima_cd_Historico
      
      If CboSituacao.ListIndex = 3 Then
        XLT_DEFAULT = "3"
      Else
        XLT_DEFAULT = "1"
      End If
      
      XLT_SITUACAO = "Vazio"
      While Not (XLT_SITUACAO = "" Or XLT_SITUACAO = "1" Or XLT_SITUACAO = "2" Or XLT_SITUACAO = "3")
          XLT_SITUACAO = InputBox("Digite a situação do bem patrimonial:" & Chr(13) & Chr(10) & Chr(13) & Chr(10) & _
          "(1) Em Uso;" & Chr(13) & Chr(10) & _
          "(2) Parado;" & Chr(13) & Chr(10) & _
          "(3) Em Manutenção;" & Chr(13) & Chr(10) & Chr(13) & Chr(10) & _
          "Utilize cancelar para permanecer com a situação atual.", "Situação do Bem Patrimonial", XLT_DEFAULT)
      Wend
      If IsNumeric(XLT_SITUACAO) Then
        Conexao.Execute "UPDATE Patrimonios SET patr_tx_status = '" & Format$(XLT_SITUACAO, "00") & "' WHERE patr_cd_patrimonio = '" & CboPatrimonios.BoundText & "'"
      End If
      
      'If CboSituacao.ListIndex = 4 And IsNumeric(TxtGarantia.Text) And IsDate(DtpDevolucao.Value) Then
      '  Conexao.Execute "UPDATE Patrimonios SET patr_dt_ultmanutencao = " & FunNuloData(DateAdd("d", CLng(TxtGarantia.Text), DtpDevolucao.Value), NomeSgbd) & " WHERE patr_cd_patrimonio = '" & CboPatrimonios.BoundText & "'"
      'End If
      
      'Se está concluído e é preventiva
      If CboSituacao.ListIndex = 4 And OptPreventiva.Value = True Then
        
        SubQOpenRecordset XLO_PREVENTIVA, "SELECT prpa_nr_Periodicidade FROM PrevPAtrimonio " & _
           "WHERE mapr_cd_ManuPreventiva = " & CboPreventiva.BoundText & " AND " & _
           "patr_cd_Patrimonio='" & CboPatrimonios.BoundText & "' AND " & _
           "empr_cd_Empresa=" & PCodEmpresa, Estatico
        
        If Not XLO_PREVENTIVA.EOF Then
        
            XLD_PROXIMADATA = DateAdd("d", XLO_PREVENTIVA!prpa_nr_Periodicidade, DtpConclusao.Value)
            
            Conexao.Execute "UPDATE PrevPatrimonio SET prpa_dt_UltimaManu = " & FunNuloData(DtpConclusao.Value, NomeSgbd) & _
                ",prpa_dt_ProximaManu=" & FunNuloData(XLD_PROXIMADATA, NomeSgbd) & _
                " WHERE empr_cd_Empresa=" & PCodEmpresa & " AND " & _
                " patr_cd_patrimonio = '" & CboPatrimonios.BoundText & "' AND " & _
                " mapr_cd_ManuPreventiva = " & CboPreventiva.BoundText
        End If
            
        XLO_PREVENTIVA.Close
        Set XLO_PREVENTIVA = Nothing
      
      End If
        
      'If XOrigem = "TelaMovPrevPatrimonio" Then
      '  Conexao.Execute "UPDATE PrevPatrimonio SET prpa_dt_ultimamanu = " & FunNuloData(LblUltManutencao.Caption, NomeSgbd) & " WHERE patr_cd_patrimonio = '" & CboPatrimonios.BoundText & "' AND mapr_cd_ManuPreventiva = " & CboPreventiva.BoundText
      'End If
      
      Conexao.CommitTrans
      
      If XInserir = "A" Or XOrigem = "TelaMovPrevPatrimonio" Then
        XOrigem = ""
        Unload Me
      End If
      XOrigem = ""
    
  Unload Me
  
  End If
        
  
  
  Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
    'Conexao.Rollback
    'Resume ResumoDoErro
End Sub

Private Sub CmdDesistir_Click()
    
    Unload Me
    
End Sub

Private Sub CmdLimparFornecedor_Click()
  
  CboFornecedor.BoundText = ""
  
End Sub

Private Sub DtpCliente_Change()
  
  If Not IsNull(DtpCliente.Value) Then
    CboSituacao.ListIndex = 2
  Else
    CboSituacao.ListIndex = 0
  End If
  
End Sub

Private Sub DtpConclusao_Change()
  
  If Not IsNull(DtpConclusao.Value) Then
    CboSituacao.ListIndex = 4
  Else
    CboSituacao.ListIndex = 3
  End If
  
End Sub

Private Sub DtpDevolucao_Change()
  
  If Not IsNull(DtpDevolucao.Value) Then
    If CboFornecedor.BoundText <> "" Then
      CboSituacao.ListIndex = 3
    Else
      DtpDevolucao.Value = Null
    End If
  Else
    CboSituacao.ListIndex = 3
  End If

End Sub

Private Sub Form_Load()
       
  Set Formulario = FrmMovHistorico
      
  subConectarControleDadosNV DatFornecedor, "SELECT focl_cd_FornCli,focl_tx_RazaoSocial FROM FornClientes ORDER BY focl_tx_RazaoSocial", Estatico
  subConectarControleDadosNV DatPreventiva, "SELECT mapr_cd_ManuPreventiva,mapr_tx_Descricao FROM ManuPreventiva ORDER BY mapr_tx_Descricao", Estatico
  subConectarControleDadosNV datPatrimonio, "SELECT patr_cd_Patrimonio,patr_tx_Especificacao FROM Patrimonios ORDER BY patr_tx_Especificacao", Estatico
  
  DtpServico.Value = Date
  
  If XInserir = "I" Then
    Formulario.Caption = "Solicitação de Manutenção"
    If XOrigem = "TelaMovPrevPatrimonio" Then
      CboPatrimonios.BoundText = Chave
      CboPreventiva.Enabled = False
      MskPatrimonio.Enabled = False
      CboPatrimonios.Enabled = False
      OptPreventiva = True
      OptPreventiva.Enabled = False
      OptCorretiva.Enabled = False
      FraPreventiva.Visible = True
      TxtValor.Enabled = False
      TxtSolicitacao.Text = "Solicitação de Manutenção Preventiva"
      DtpCliente.Value = Date
      CboSituacao.ListIndex = 0
    End If
  Else
    'Se for gerar uma consulta - sem permitir modificar dados fazer:
    If XInserir = "C" Then
      CmdGravar.Enabled = False
      Formulario.Caption = "Consulta da Solicitação de Manutenção"
    Else
      Formulario.Caption = "Alteração da Solicitação de Manutenção"
    End If
    SubPreencherCampos1
    CboPatrimonios.Enabled = False
    MskPatrimonio.Enabled = False
    OptPreventiva.Enabled = False
    OptCorretiva.Enabled = False
    'CboPreventiva.Enabled = False
  End If
  
End Sub

Private Sub Form_Unload(Cancel As Integer)
    
    subManutencaoJanelasAtivas "R", "FrmMovHistorico"
    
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

Private Sub OptCorretiva_Click()
  FraPreventiva.Visible = False
End Sub

Private Sub OptPreventiva_Click()
  
  FraPreventiva.Visible = True
  
End Sub

Private Sub TxtAdicional_KeyPress(KeyAscii As Integer)
  
  If KeyAscii = 46 Then KeyAscii = 44
  If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
      KeyAscii = 0
  End If
  
End Sub

Private Sub TxtAdicional_LostFocus()
  
  If Not IsNumeric(TxtAdicional.Text) Then
    TxtAdicional.Text = ""
  Else
    TxtAdicional.Text = Format(TxtAdicional.Text, "Standard")
  End If
  
End Sub

Private Sub TxtGarantia_KeyPress(KeyAscii As Integer)
    
  If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 8 Then
      KeyAscii = 0
  End If
    
End Sub

Private Sub TxtValor_KeyPress(KeyAscii As Integer)
    
  If KeyAscii = 46 Then KeyAscii = 44
  If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
      KeyAscii = 0
  End If
    
End Sub

Private Sub TxtValor_LostFocus()
  
  If Not IsNumeric(TxtValor.Text) Then
    TxtValor.Text = ""
  Else
    TxtValor.Text = Format(TxtValor.Text, "Standard")
  End If
  
End Sub
