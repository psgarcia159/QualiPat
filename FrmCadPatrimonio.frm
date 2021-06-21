VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Begin VB.Form FrmCadPatrimonio 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastro de Patrimônio"
   ClientHeight    =   8205
   ClientLeft      =   975
   ClientTop       =   1410
   ClientWidth     =   11205
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8205
   ScaleWidth      =   11205
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdNovo 
      Caption         =   "&Novo"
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
      Left            =   120
      TabIndex        =   17
      Top             =   7680
      Width           =   1170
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
      Left            =   8715
      TabIndex        =   15
      Top             =   7680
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
      Left            =   9975
      TabIndex        =   16
      Top             =   7680
      Width           =   1170
   End
   Begin TabDlg.SSTab TabPatrimonio 
      Height          =   7515
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11145
      _ExtentX        =   19659
      _ExtentY        =   13256
      _Version        =   393216
      Tabs            =   2
      TabHeight       =   520
      TabCaption(0)   =   "Patrimônio"
      TabPicture(0)   =   "FrmCadPatrimonio.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frainfo"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "fraPatrimonio"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).ControlCount=   2
      TabCaption(1)   =   "Depreciação"
      TabPicture(1)   =   "FrmCadPatrimonio.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "CmdExcluiDepreciacao"
      Tab(1).Control(1)=   "Frame1"
      Tab(1).Control(2)=   "DatDepreciacao"
      Tab(1).Control(3)=   "TDBGrid1"
      Tab(1).ControlCount=   4
      Begin VB.CommandButton CmdExcluiDepreciacao 
         Caption         =   "&Excluir Depreciação"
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
         Left            =   -74880
         TabIndex        =   43
         Top             =   6430
         Width           =   2010
      End
      Begin VB.Frame Frame1 
         Height          =   1275
         Left            =   -74880
         TabIndex        =   36
         Top             =   360
         Width           =   10875
         Begin VB.OptionButton optTaxa 
            Caption         =   "Taxa"
            Height          =   255
            Left            =   4320
            TabIndex        =   51
            Top             =   180
            Width           =   1095
         End
         Begin VB.OptionButton optNumeroMeses 
            Caption         =   "Nº Meses"
            Height          =   195
            Left            =   3120
            TabIndex        =   50
            Top             =   180
            Width           =   1215
         End
         Begin VB.TextBox TxtMeses 
            Alignment       =   1  'Right Justify
            BeginProperty DataFormat 
               Type            =   1
               Format          =   """R$ ""#.##0,0000;(""R$ ""#.##0,0000)"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   2
            EndProperty
            Height          =   300
            Left            =   4020
            MaxLength       =   60
            TabIndex        =   18
            Text            =   "0"
            Top             =   510
            Width           =   870
         End
         Begin VB.TextBox TxtMesJA 
            Alignment       =   1  'Right Justify
            BeginProperty DataFormat 
               Type            =   1
               Format          =   """R$ ""#.##0,0000;(""R$ ""#.##0,0000)"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   2
            EndProperty
            Height          =   300
            Left            =   4020
            MaxLength       =   60
            TabIndex        =   19
            Text            =   "0"
            Top             =   870
            Width           =   870
         End
         Begin VB.TextBox TxtValDepreciado 
            Alignment       =   1  'Right Justify
            BeginProperty DataFormat 
               Type            =   1
               Format          =   """R$ ""#.##0,0000;(""R$ ""#.##0,0000)"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   2
            EndProperty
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
            Height          =   315
            Left            =   7845
            MaxLength       =   10
            TabIndex        =   20
            Text            =   "0,00"
            Top             =   510
            Width           =   1695
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Cálculo:"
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
            Left            =   240
            TabIndex        =   49
            Top             =   180
            Width           =   2790
         End
         Begin VB.Label LblValorBem2 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            BorderStyle     =   1  'Fixed Single
            Caption         =   "0,00"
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
            Height          =   300
            Left            =   7845
            TabIndex        =   41
            Top             =   840
            Width           =   1695
         End
         Begin VB.Label LblValorBem1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Valor do Bem:"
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
            Left            =   5895
            TabIndex        =   40
            Top             =   915
            Width           =   1920
         End
         Begin VB.Label LblMeses 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Nº de Meses para Depreciação:"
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
            Height          =   375
            Left            =   1200
            TabIndex        =   39
            Top             =   540
            Width           =   2790
         End
         Begin VB.Label LblMesJa 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Nº de Meses já Depreciados:"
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
            Height          =   375
            Left            =   1215
            TabIndex        =   38
            Top             =   915
            Width           =   2790
         End
         Begin VB.Label LblValDepreciado 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Valor já Depreciado:"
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
            Left            =   5895
            TabIndex        =   37
            Top             =   540
            Width           =   1920
         End
      End
      Begin VB.Frame fraPatrimonio 
         Height          =   3795
         Left            =   200
         TabIndex        =   28
         Top             =   360
         Width           =   10755
         Begin VB.TextBox TxtCPatrimonio 
            Height          =   300
            Left            =   2100
            MaxLength       =   50
            TabIndex        =   46
            Top             =   1800
            Width           =   8025
         End
         Begin VB.TextBox TxtEspecificacao 
            Height          =   615
            Left            =   2100
            MaxLength       =   200
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   6
            Top             =   1080
            Width           =   8040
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
            Height          =   315
            Left            =   2100
            MaxLength       =   15
            TabIndex        =   1
            Top             =   225
            Width           =   2100
         End
         Begin MSAdodcLib.Adodc datCategoria 
            Height          =   330
            Left            =   4080
            Top             =   600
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
         Begin MSDataListLib.DataCombo CboCategoria 
            Bindings        =   "FrmCadPatrimonio.frx":0038
            DataSource      =   "datCategoria"
            Height          =   330
            Left            =   3420
            TabIndex        =   4
            Top             =   645
            Width           =   6720
            _ExtentX        =   11853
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
         Begin Threed.SSCommand cmdLimparCategoria 
            Height          =   315
            Left            =   10230
            TabIndex        =   5
            Top             =   630
            Width           =   360
            _Version        =   65536
            _ExtentX        =   635
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmCadPatrimonio.frx":0053
            Picture         =   "FrmCadPatrimonio.frx":04A5
         End
         Begin MSAdodcLib.Adodc DatPcr 
            Height          =   330
            Left            =   3480
            Top             =   2160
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
         Begin MSMask.MaskEdBox MskPcr 
            Height          =   315
            Left            =   2100
            TabIndex        =   7
            Top             =   2265
            Width           =   840
            _ExtentX        =   1482
            _ExtentY        =   556
            _Version        =   393216
            MaxLength       =   20
            PromptChar      =   " "
         End
         Begin MSDataListLib.DataCombo CboPcr 
            Bindings        =   "FrmCadPatrimonio.frx":05B7
            DataSource      =   "DatPcr"
            Height          =   330
            Left            =   2985
            TabIndex        =   8
            Top             =   2250
            Width           =   7155
            _ExtentX        =   12621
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
            Left            =   10230
            TabIndex        =   29
            Top             =   2250
            Width           =   360
            _Version        =   65536
            _ExtentX        =   635
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmCadPatrimonio.frx":05CC
            Picture         =   "FrmCadPatrimonio.frx":0A1E
         End
         Begin MSMask.MaskEdBox MskCategoria 
            Height          =   315
            Left            =   2100
            TabIndex        =   3
            Top             =   660
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            _Version        =   393216
            MaxLength       =   12
            Mask            =   "999.99.99.99"
            PromptChar      =   " "
         End
         Begin MSComCtl2.DTPicker DtpCadastro 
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
            Left            =   8955
            TabIndex        =   2
            Top             =   195
            Width           =   1185
            _ExtentX        =   2090
            _ExtentY        =   582
            _Version        =   393216
            CustomFormat    =   "dd/MM/yy"
            Format          =   117964803
            CurrentDate     =   37727
         End
         Begin VB.TextBox TxtObservacao 
            Height          =   855
            Left            =   2100
            MaxLength       =   200
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   9
            Top             =   2750
            Width           =   8040
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            Caption         =   "Nº de Série do Patrimônio:"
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
            Height          =   435
            Left            =   320
            TabIndex        =   45
            Top             =   1755
            Width           =   1680
         End
         Begin VB.Label LblObservacao 
            Caption         =   "Observação:"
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
            Left            =   900
            TabIndex        =   42
            Top             =   2750
            Width           =   1095
         End
         Begin VB.Label LblDtCadastro 
            BackStyle       =   0  'Transparent
            Caption         =   "Data do Cadastro:"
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
            Left            =   7335
            TabIndex        =   34
            Top             =   255
            Width           =   1575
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
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   810
            TabIndex        =   33
            Top             =   2310
            Width           =   1200
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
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
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   0
            TabIndex        =   32
            Top             =   270
            Width           =   1980
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Especificação do Patrimônio:"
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
            Height          =   495
            Left            =   390
            TabIndex        =   31
            Top             =   1095
            Width           =   1590
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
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
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   970
            TabIndex        =   30
            Top             =   705
            Width           =   1020
         End
      End
      Begin VB.Frame Frainfo 
         Height          =   3090
         Left            =   200
         TabIndex        =   21
         Top             =   4200
         Width           =   10755
         Begin VB.CheckBox ChkErgonomico 
            Caption         =   "Ergonômico"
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
            Left            =   4800
            TabIndex        =   58
            Top             =   2640
            Width           =   2350
         End
         Begin VB.CommandButton CmdVisualizar 
            Caption         =   "Visualizar"
            Height          =   375
            Left            =   9105
            TabIndex        =   55
            Top             =   2160
            Width           =   1000
         End
         Begin VB.CommandButton CmdProcurar 
            Caption         =   "Procurar..."
            Height          =   375
            Left            =   8010
            TabIndex        =   54
            Top             =   2160
            Width           =   1000
         End
         Begin VB.TextBox TxtNotaFiscal 
            Height          =   315
            Left            =   2100
            TabIndex        =   48
            Top             =   1695
            Width           =   4695
         End
         Begin VB.CheckBox ChkDepreciacao 
            Caption         =   "Permite depreciação?"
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
            Left            =   2100
            TabIndex        =   44
            Top             =   2640
            Width           =   2350
         End
         Begin VB.TextBox TxtVlCompra 
            Alignment       =   1  'Right Justify
            Height          =   300
            Left            =   2100
            MaxLength       =   10
            TabIndex        =   11
            Text            =   "0,00"
            Top             =   795
            Width           =   2565
         End
         Begin VB.ComboBox CboStatus 
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            ItemData        =   "FrmCadPatrimonio.frx":0B30
            Left            =   7635
            List            =   "FrmCadPatrimonio.frx":0B46
            Style           =   2  'Dropdown List
            TabIndex        =   12
            Top             =   795
            Width           =   2500
         End
         Begin VB.TextBox TxtGarantia 
            Alignment       =   1  'Right Justify
            Height          =   300
            Left            =   9120
            MaxLength       =   10
            TabIndex        =   14
            Top             =   1695
            Width           =   1005
         End
         Begin MSComCtl2.DTPicker DtpCompra 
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
            Left            =   2100
            TabIndex        =   13
            Top             =   1215
            Width           =   1485
            _ExtentX        =   2619
            _ExtentY        =   582
            _Version        =   393216
            CheckBox        =   -1  'True
            CustomFormat    =   "dd/MM/yy"
            Format          =   117964803
            CurrentDate     =   37727
         End
         Begin MSAdodcLib.Adodc Datfornecedor 
            Height          =   330
            Left            =   4410
            Top             =   315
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
         Begin Threed.SSCommand CmdLimparFornecedor 
            Height          =   315
            Left            =   10230
            TabIndex        =   22
            Top             =   300
            Width           =   360
            _Version        =   65536
            _ExtentX        =   635
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmCadPatrimonio.frx":0BA3
            Picture         =   "FrmCadPatrimonio.frx":0FF5
         End
         Begin MSDataListLib.DataCombo CboFornecedor 
            Bindings        =   "FrmCadPatrimonio.frx":1107
            DataSource      =   "Datfornecedor"
            Height          =   330
            Left            =   2100
            TabIndex        =   10
            Top             =   300
            Width           =   8055
            _ExtentX        =   14208
            _ExtentY        =   582
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "DESC_FORNCLIENTE"
            BoundColumn     =   "focl_cd_FornCli"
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
         Begin MSComCtl2.DTPicker DtpVendaDescarte 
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
            Left            =   8640
            TabIndex        =   53
            Top             =   1215
            Width           =   1485
            _ExtentX        =   2619
            _ExtentY        =   582
            _Version        =   393216
            Enabled         =   0   'False
            CheckBox        =   -1  'True
            CustomFormat    =   "dd/MM/yy"
            DateIsNull      =   -1  'True
            Format          =   117964803
            CurrentDate     =   37727
         End
         Begin Threed.SSPanel TxtAnexo 
            DataField       =   "Logomarca"
            DataSource      =   "DataPadroes"
            Height          =   375
            Left            =   2100
            TabIndex        =   56
            Top             =   2160
            Width           =   5775
            _Version        =   65536
            _ExtentX        =   10186
            _ExtentY        =   661
            _StockProps     =   15
            BackColor       =   12632256
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.24
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BorderWidth     =   1
            BevelOuter      =   1
            BevelInner      =   1
            Alignment       =   1
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            Caption         =   "Anexo:"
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
            Left            =   1250
            TabIndex        =   57
            Top             =   2160
            Width           =   795
         End
         Begin VB.Label Label10 
            BackStyle       =   0  'Transparent
            Caption         =   "Data Venda/Descarte:"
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
            Left            =   6675
            TabIndex        =   52
            Top             =   1275
            Width           =   2055
         End
         Begin VB.Label lblNotaFiscal 
            Caption         =   "Nota Fiscal:"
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
            Left            =   1000
            TabIndex        =   47
            Top             =   1700
            Width           =   1095
         End
         Begin VB.Label LblFornecedor 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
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
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   800
            TabIndex        =   27
            Top             =   360
            Width           =   1230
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
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   550
            TabIndex        =   26
            Top             =   840
            Width           =   1485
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
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   850
            TabIndex        =   25
            Top             =   1275
            Width           =   1215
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
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   6930
            TabIndex        =   24
            Top             =   1695
            Width           =   2175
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
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   6855
            TabIndex        =   23
            Top             =   855
            Width           =   630
         End
      End
      Begin MSAdodcLib.Adodc DatDepreciacao 
         Height          =   330
         Left            =   -67800
         Top             =   6480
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
         Caption         =   "DatDepreciacao"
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
      Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
         Bindings        =   "FrmCadPatrimonio.frx":1123
         Height          =   4650
         Left            =   -74880
         TabIndex        =   35
         Top             =   1680
         Width           =   10875
         _ExtentX        =   19182
         _ExtentY        =   8202
         _LayoutType     =   4
         _RowHeight      =   16
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Mês/Ano"
         Columns(0).DataField=   "MesAno"
         Columns(0).NumberFormat=   "mm/yyyy"
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Valor"
         Columns(1).DataField=   "depr_vl_Depreciacao"
         Columns(1).NumberFormat=   "Standard"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Centro de Custo"
         Columns(2).DataField=   "cere_tx_Descricao"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Conta Despesa"
         Columns(3).DataField=   "Despesa"
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "Conta Redutora"
         Columns(4).DataField=   "Ativo"
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   5
         Splits(0)._UserFlags=   0
         Splits(0).MarqueeStyle=   3
         Splits(0).RecordSelectorWidth=   503
         Splits(0)._SavedRecordSelectors=   0   'False
         Splits(0).AllowColMove=   -1  'True
         Splits(0).DividerColor=   12632256
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=5"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=1561"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1482"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=2097681"
         Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
         Splits(0)._ColumnProps(7)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(8)=   "Column(1).Width=2064"
         Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=1984"
         Splits(0)._ColumnProps(11)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(12)=   "Column(1)._ColStyle=530"
         Splits(0)._ColumnProps(13)=   "Column(1).WrapText=1"
         Splits(0)._ColumnProps(14)=   "Column(1).AllowFocus=0"
         Splits(0)._ColumnProps(15)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(16)=   "Column(2).Width=5927"
         Splits(0)._ColumnProps(17)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(18)=   "Column(2)._WidthInPix=5847"
         Splits(0)._ColumnProps(19)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(20)=   "Column(2)._ColStyle=2097680"
         Splits(0)._ColumnProps(21)=   "Column(2).WrapText=1"
         Splits(0)._ColumnProps(22)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(23)=   "Column(3).Width=2699"
         Splits(0)._ColumnProps(24)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(25)=   "Column(3)._WidthInPix=2619"
         Splits(0)._ColumnProps(26)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(27)=   "Column(3)._ColStyle=2097680"
         Splits(0)._ColumnProps(28)=   "Column(3).WrapText=1"
         Splits(0)._ColumnProps(29)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(30)=   "Column(4).Width=2725"
         Splits(0)._ColumnProps(31)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(32)=   "Column(4)._WidthInPix=2646"
         Splits(0)._ColumnProps(33)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(34)=   "Column(4)._ColStyle=2097680"
         Splits(0)._ColumnProps(35)=   "Column(4).WrapText=1"
         Splits(0)._ColumnProps(36)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(37)=   "Column(4)._MinWidth=64010080"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   3
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         AllowDelete     =   -1  'True
         AllowUpdate     =   0   'False
         DefColWidth     =   0
         HeadLines       =   2
         FootLines       =   2
         MultipleLines   =   0
         CellTipsWidth   =   0
         DeadAreaBackColor=   12632256
         RowDividerColor =   12632256
         RowSubDividerColor=   12632256
         DirectionAfterEnter=   1
         MaxRows         =   250000
         ViewColumnCaptionWidth=   0
         ViewColumnWidth =   0
         _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
         _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
         _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
         _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
         _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
         _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
         _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(11)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
         _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=35,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(14)  =   ":id=3,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(15)  =   ":id=3,.fontname=MS Sans Serif"
         _StyleDefs(16)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(17)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
         _StyleDefs(18)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(19)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
         _StyleDefs(20)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
         _StyleDefs(21)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
         _StyleDefs(22)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
         _StyleDefs(23)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
         _StyleDefs(24)  =   "Splits(0).Style:id=13,.parent=1,.valignment=2,.wraptext=-1"
         _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
         _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=14,.parent=2,.bold=-1,.fontsize=825,.italic=0"
         _StyleDefs(27)  =   ":id=14,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(28)  =   ":id=14,.fontname=MS Sans Serif"
         _StyleDefs(29)  =   "Splits(0).FooterStyle:id=15,.parent=3"
         _StyleDefs(30)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
         _StyleDefs(31)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
         _StyleDefs(32)  =   "Splits(0).EditorStyle:id=17,.parent=7,.wraptext=-1"
         _StyleDefs(33)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8"
         _StyleDefs(34)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
         _StyleDefs(35)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
         _StyleDefs(36)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
         _StyleDefs(37)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
         _StyleDefs(38)  =   "Splits(0).Columns(0).Style:id=54,.parent=13"
         _StyleDefs(39)  =   "Splits(0).Columns(0).HeadingStyle:id=51,.parent=14"
         _StyleDefs(40)  =   "Splits(0).Columns(0).FooterStyle:id=52,.parent=15"
         _StyleDefs(41)  =   "Splits(0).Columns(0).EditorStyle:id=53,.parent=17"
         _StyleDefs(42)  =   "Splits(0).Columns(1).Style:id=28,.parent=13,.alignment=1,.locked=0"
         _StyleDefs(43)  =   "Splits(0).Columns(1).HeadingStyle:id=25,.parent=14,.alignment=2"
         _StyleDefs(44)  =   "Splits(0).Columns(1).FooterStyle:id=26,.parent=15,.alignment=3"
         _StyleDefs(45)  =   "Splits(0).Columns(1).EditorStyle:id=27,.parent=17,.alignment=3"
         _StyleDefs(46)  =   "Splits(0).Columns(2).Style:id=32,.parent=13,.alignment=0"
         _StyleDefs(47)  =   "Splits(0).Columns(2).HeadingStyle:id=29,.parent=14"
         _StyleDefs(48)  =   "Splits(0).Columns(2).FooterStyle:id=30,.parent=15"
         _StyleDefs(49)  =   "Splits(0).Columns(2).EditorStyle:id=31,.parent=17"
         _StyleDefs(50)  =   "Splits(0).Columns(3).Style:id=50,.parent=13,.alignment=0"
         _StyleDefs(51)  =   "Splits(0).Columns(3).HeadingStyle:id=47,.parent=14"
         _StyleDefs(52)  =   "Splits(0).Columns(3).FooterStyle:id=48,.parent=15"
         _StyleDefs(53)  =   "Splits(0).Columns(3).EditorStyle:id=49,.parent=17"
         _StyleDefs(54)  =   "Splits(0).Columns(4).Style:id=46,.parent=13,.alignment=0"
         _StyleDefs(55)  =   "Splits(0).Columns(4).HeadingStyle:id=43,.parent=14"
         _StyleDefs(56)  =   "Splits(0).Columns(4).FooterStyle:id=44,.parent=15"
         _StyleDefs(57)  =   "Splits(0).Columns(4).EditorStyle:id=45,.parent=17"
         _StyleDefs(58)  =   "Named:id=33:Normal"
         _StyleDefs(59)  =   ":id=33,.parent=0,.alignment=2"
         _StyleDefs(60)  =   "Named:id=34:Heading"
         _StyleDefs(61)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(62)  =   ":id=34,.wraptext=-1"
         _StyleDefs(63)  =   "Named:id=35:Footing"
         _StyleDefs(64)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(65)  =   "Named:id=36:Selected"
         _StyleDefs(66)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(67)  =   "Named:id=37:Caption"
         _StyleDefs(68)  =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(69)  =   "Named:id=38:HighlightRow"
         _StyleDefs(70)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(71)  =   "Named:id=39:EvenRow"
         _StyleDefs(72)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(73)  =   "Named:id=40:OddRow"
         _StyleDefs(74)  =   ":id=40,.parent=33"
         _StyleDefs(75)  =   "Named:id=41:RecordSelector"
         _StyleDefs(76)  =   ":id=41,.parent=34"
         _StyleDefs(77)  =   "Named:id=42:FilterBar"
         _StyleDefs(78)  =   ":id=42,.parent=33"
      End
   End
   Begin MSAdodcLib.Adodc datCat_Patr_PlanoContas 
      Height          =   330
      Left            =   3600
      Top             =   2880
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
      Caption         =   "datCat_Patr_PlanoContas"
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
   Begin MSComDlg.CommonDialog DlgAbrirFigura 
      Left            =   2280
      Top             =   7560
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      FileName        =   "*.pdf"
   End
End
Attribute VB_Name = "FrmCadPatrimonio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim XFO_RSDEPRECICAO As New ADODB.Recordset
Dim XFI_TAXA_OU_MENSAL As Boolean 'Declaração em 08/09/08 - Patrícia
Private XLI_QTDINSERIDOS As Integer 'Registra quantos registros foram inseridos

Private Type SHITEMID
    cb As Long
    abID As Byte
End Type

Private Type ITEMIDLIST
    mkid As SHITEMID
End Type

Private Const CSIDL_PERSONAL As Long = &H5
Private Declare Function SHGetSpecialFolderLocation Lib "shell32.dll" _
                        (ByVal hwndOwner As Long, ByVal nFolder As Long, _
                         pidl As ITEMIDLIST) As Long
Private Declare Function SHGetPathFromIDList Lib "shell32.dll" Alias "SHGetPathFromIDListA" _
                        (ByVal pidl As Long, ByVal pszPath As String) As Long

Private Declare Function ShellExecute Lib "shell32.dll" Alias _
      "ShellExecuteA" (ByVal hwnd As Long, ByVal lpszOp As _
      String, ByVal lpszFile As String, ByVal lpszParams As String, _
      ByVal lpszDir As String, ByVal FsShowCmd As Long) As Long

Private Declare Function GetDesktopWindow Lib "user32" () As Long

Private Const MAX_PATH = 260
Private Const BLOCK_SIZE = 10000

Const SW_SHOWNORMAL = 1
Const SE_ERR_FNF = 2&
Const SE_ERR_PNF = 3&
Const SE_ERR_ACCESSDENIED = 5&
Const SE_ERR_OOM = 8&
Const SE_ERR_DLLNOTFOUND = 32&
Const SE_ERR_SHARE = 26&
Const SE_ERR_ASSOCINCOMPLETE = 27&
Const SE_ERR_DDETIMEOUT = 28&
Const SE_ERR_DDEFAIL = 29&
Const SE_ERR_DDEBUSY = 30&
Const SE_ERR_NOASSOC = 31&
Const ERROR_BAD_FORMAT = 11&

Property Get QuantidadeInserida()

  QuantidadeInserida = XLI_QTDINSERIDOS

End Property

Private Sub CboCategoria_Change()
  
  If Not CboCategoria.Text = "" Then
    datCategoria.Recordset.bookmark = CboCategoria.SelectedItem
    MskCategoria.PromptInclude = False
    MskCategoria.Text = datCategoria.Recordset.Fields("capa_cd_Estruturado").Value
    MskCategoria.PromptInclude = True
    If datCategoria.Recordset.Fields("capa_tx_tipo") = "S" Then
      MsgBox "Escolha uma categoria Analitica para cadastrar o Patrimonio", vbCritical, "Atenção"
      CboCategoria.SetFocus
      Exit Sub
    End If
    
    'Rotina para checar existência do Plano de contas nos níveis superiores
    'para que no momento da contabilização dê tudo certo.
    Dim XLT_MASCARA As String
    Dim XLI_X As Integer
    Dim XLT_ACHOU As String
    Dim XLT_CARACTER As String
    Dim XLT_BUSCA As String
    Dim XLO_CONTAS As Object
        
    XFI_TAXA_OU_MENSAL = False 'Inserido em 08/09/08 - Patrícia
    
    XLT_ACHOU = "N"
    If XGB_PQUALICONT Then
        If Not IsNull(datCategoria.Recordset.Fields("plco_cd_conta").Value) And _
           Not IsNull(datCategoria.Recordset.Fields("plco_cd_ContaAtivo").Value) Then
            XLT_ACHOU = "S"
        End If
        'Inserido em 08/09/08 - Patrícia
        If (IsNull(datCategoria.Recordset.Fields("capp_tx_Taxa_Ou_Mensal").Value)) Then 'Se o cálculo da depreciação for pela taxa entao capp_tx_Taxa_Ou_Mensal=1, se o cálculo for pelo número de meses então capp_tx_Taxa_Ou_Mensal=0
            TxtMeses.Text = "0"
            LblMeses.Caption = "Nº de Meses para Depreciação:"
            XFI_TAXA_OU_MENSAL = False
        ElseIf datCategoria.Recordset.Fields("capp_tx_Taxa_Ou_Mensal").Value = 1 Then
                TxtMeses.Text = datCategoria.Recordset.Fields("capp_pt_TaxaDep").Value
                LblMeses.Caption = "Taxa para Depreciação:"
                XFI_TAXA_OU_MENSAL = True
            ElseIf datCategoria.Recordset.Fields("capp_tx_Taxa_Ou_Mensal").Value = 0 Then
                TxtMeses.Text = datCategoria.Recordset.Fields("capp_nr_mesesdep").Value
                LblMeses.Caption = "Nº de Meses para Depreciação:"
                XFI_TAXA_OU_MENSAL = False
        End If
    End If
    If XGB_PQUALICONT And XLT_ACHOU = "N" Then
        XLT_MASCARA = Trim(MskCategoria.Text)
        For XLI_X = Len(XLT_MASCARA) To 1 Step -1
            XLT_CARACTER = Mid(XLT_MASCARA, XLI_X, 1)
            If XLT_CARACTER = "." Then
                XLT_BUSCA = Left(XLT_MASCARA, XLI_X)
                XGT_SQL = "SELECT * FROM ConsPATComboCategoria WHERE LEFT(capa_cd_Estruturado, " & Len(XLT_BUSCA) & ") = '" & XLT_BUSCA & "' AND empr_cd_empresa = " & Str(PCodEmpresa) & " ORDER BY capa_cd_Estruturado"
                SubQOpenRecordset XLO_CONTAS, XGT_SQL, Estatico
                 If Not XLO_CONTAS.EOF And _
                    Not IsNull(XLO_CONTAS!plco_cd_conta) And _
                    Not IsNull(XLO_CONTAS!plco_cd_contaAtivo) Then
                    'Inserido em 08/09/08 - Patrícia
                    If (IsNull(XLO_CONTAS!capp_tx_Taxa_Ou_Mensal)) Then 'Se o cálculo da depreciação for pela taxa entao capp_tx_Taxa_Ou_Mensal=1, se o cálculo for pelo número de meses então capp_tx_Taxa_Ou_Mensal=0
                        TxtMeses.Text = "0"
                        LblMeses.Caption = "Nº de Meses para Depreciação:"
                        XFI_TAXA_OU_MENSAL = False
                    ElseIf (XLO_CONTAS!capp_tx_Taxa_Ou_Mensal = 1) Then
                        TxtMeses.Text = XLO_CONTAS!capp_pt_TaxaDep
                        LblMeses.Caption = "Taxa para Depreciação:"
                        XFI_TAXA_OU_MENSAL = True
                        ElseIf (XLO_CONTAS!capp_tx_Taxa_Ou_Mensal = 0) Then
                            TxtMeses.Text = XLO_CONTAS!capp_nr_MesesDep
                            LblMeses.Caption = "Nº de Meses para Depreciação:"
                            XFI_TAXA_OU_MENSAL = False
                    End If
                    
                    XLT_ACHOU = "S"
                    Exit For
                 End If
            End If
        Next
    End If
    If XGB_PQUALICONT And XLT_ACHOU = "N" Then
        MsgBox "Esta Categoria não possui contas associadas.", vbCritical + vbOKOnly, "ATENÇÃO"
        If CboCategoria.Visible = True Then 'Precisa se for no evento Load
          CboCategoria.SetFocus
        End If
    End If
  End If

End Sub

Private Sub CboCategoria_LostFocus()
  If Not CboCategoria.Text = "" Then
    If datCategoria.Recordset.Fields("capa_tx_tipo") = "S" Then
      MsgBox "Escolha uma categoria Analitica para cadastrar o Patrimonio", vbCritical, "Atenção"
      CboCategoria.SetFocus
    End If
  End If

End Sub


Private Sub CboFornecedor_Click(Area As Integer)
  
  If CboFornecedor.Text <> "" Then
    Datfornecedor.Recordset.bookmark = CboFornecedor.SelectedItem
  End If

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
    MskPcr.PromptInclude = False
    MskPcr.Text = CboPcr.BoundText
    MskPcr.PromptInclude = True
  End If
  
End Sub

Private Sub CboPcr_LostFocus()

  If CboPcr.Text <> "" Then
    DatPcr.Recordset.bookmark = CboPcr.SelectedItem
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

Private Sub CboStatus_LostFocus()
    If CboStatus.ListIndex = 4 Or CboStatus.ListIndex = 3 Then
        TabPatrimonio.TabEnabled(1) = False
    ElseIf TxtVlCompra >= 326.61 Then
        TabPatrimonio.TabEnabled(1) = True
    End If
    If (CboStatus.ListIndex + 1) > 3 And CboStatus.ListIndex <> 5 Then
        DtpVendaDescarte.Enabled = True
    Else
        DtpVendaDescarte.Enabled = False
    End If
End Sub

Private Sub ChkDepreciacao_Click()
    If ChkDepreciacao.Value = 1 Then
        TabPatrimonio.TabEnabled(1) = True
    Else
        TabPatrimonio.TabEnabled(1) = False
    End If
End Sub

Private Sub CmdExcluiDepreciacao_Click()
'Criação em  05/09/08 - Patrícia
Dim XLO_DEPRECIACAO             As ADODB.Recordset
Dim XLO_NUMERODEPRECIACOES      As ADODB.Recordset
'Dim XLO_NUMERODEPRECIACOES1     As ADODB.Recordset
Dim XLO_LANCAMENTO              As ADODB.Recordset
Dim XLO_PATRIMONIO              As ADODB.Recordset
Dim XLT_SQL                     As String
Dim XLD_COMPETENCIA             As Date
Dim XLT_VALDEPRECIADO           As Variant
Dim XLV_PERCENTDEPRECIADO       As Variant
Dim XLV_DEPRECIADO              As Variant
Dim XLV_DEPRECIACAO             As Variant

On Error GoTo TrataErro

If DatDepreciacao.Recordset.RecordCount = 0 Then
          MsgBox "Não Existe depreciação para ser excluída.", vbCritical + vbOKOnly, "ATENÇÃO"
          Exit Sub
End If

If funMesFechado(CVDate("01/" & Trim(Str(DatDepreciacao.Recordset!depr_cd_Mes)) & "/" & Trim(Str(DatDepreciacao.Recordset!depr_cd_ano)))) <> "A" Then
   XLT_SQL = "Não é possível excluir depreciações neste mês, pois o mês contábil já foi fechado. " _
            + Chr(13) + "Será necessário realizar a abertura do mês para excluir a depreciação."
   MsgBox XLT_SQL, vbCritical, "ATENÇÃO"
   Exit Sub
End If


XLT_SQL = "SELECT * FROM Depreciacao " & _
          "WHERE depr_cd_mes = " & DatDepreciacao.Recordset!depr_cd_Mes & _
          "  AND depr_cd_ano = " & DatDepreciacao.Recordset!depr_cd_ano & _
          " AND patr_cd_Patrimonio ='" & Chave & "'  AND empr_cd_empresa = " & CStr(PCodEmpresa)
    SubQOpenRecordset XLO_DEPRECIACAO, XLT_SQL, Estatico
    

XLT_SQL = "SELECT * FROM LANCAMENTOS WHERE MONTH(lanc_dt_Data) = " & DatDepreciacao.Recordset!depr_cd_Mes & " AND YEAR(lanc_dt_Data) = " & DatDepreciacao.Recordset!depr_cd_ano & _
    " AND empr_cd_empresa= " & CStr(PCodEmpresa) & " AND plco_cd_Debito= " & DatDepreciacao.Recordset!ContaDespesa & " AND plco_cd_Credito= " & DatDepreciacao.Recordset!ContaAtivo & _
    " AND lanc_cd_Patrimonio= '" & DatDepreciacao.Recordset!patr_cd_Patrimonio & "' AND lanc_tx_Origem= 'PD'"
    SubQOpenRecordset XLO_LANCAMENTO, XLT_SQL, Estatico

XLT_SQL = "SELECT * FROM PATRIMONIOS WHERE patr_cd_Patrimonio = '" & Chave & "'"
    SubQOpenRecordset XLO_PATRIMONIO, XLT_SQL, Estatico

Me.MousePointer = vbHourglass

If (Not XLO_DEPRECIACAO.EOF) Then
        
        If MsgBox("Confirma Remoção da Depreciação?", vbYesNo + vbCritical + vbDefaultButton2, "ATENÇÃO") = vbYes Then 'Confirma exclusão
            Conexao.BeginTrans
            'Verifica a quantidade de registros referente ao patrimônio e exclui da tabela Depreciacao
            XLT_SQL = "SELECT COUNT(*) AS Num_Depreciacoes FROM DEPRECIACAO WHERE patr_cd_Patrimonio = '" & Chave & "'"
                SubQOpenRecordset XLO_NUMERODEPRECIACOES, XLT_SQL, Estatico
            If XLO_NUMERODEPRECIACOES.Fields("Num_Depreciacoes").Value = 1 Then ' Se só existir uma depreciação para o patrimônio, então a taxa de depreciação do patrimônio voltará a ser igual a taxa da categoria do mesmo.
                If IsNull(datCategoria.Recordset!capp_pt_TaxaDep) Then '09/12/08 - Patrícia
                    XLT_SQL = "UPDATE PATRIMONIOS SET patr_pt_TaxaDep = 0 WHERE patr_cd_Patrimonio = '" & Chave & "' AND empr_cd_empresa = " & CStr(PCodEmpresa)
                Else
                    XLT_SQL = "UPDATE PATRIMONIOS SET patr_pt_TaxaDep = " & datCategoria.Recordset!capp_pt_TaxaDep & " WHERE patr_cd_Patrimonio = '" & Chave & " ' AND empr_cd_empresa = " & CStr(PCodEmpresa)
                End If
                Conexao.Execute XLT_SQL
            End If

            XLT_SQL = "DELETE FROM Depreciacao " & _
                "WHERE patr_cd_Patrimonio = '" & Chave & _
                "' AND depr_cd_Mes = " & DatDepreciacao.Recordset!depr_cd_Mes & _
                " AND depr_cd_Ano = " & DatDepreciacao.Recordset!depr_cd_ano & _
                " AND empr_cd_empresa = " & CStr(PCodEmpresa)

            Conexao.Execute XLT_SQL
            'Exclui o registro da tabela Lancamentos
            
            If Not XLO_LANCAMENTO.EOF Then
                XLT_SQL = "DELETE FROM LANCAMENTOS WHERE Month(lanc_dt_Data) = " & DatDepreciacao.Recordset!depr_cd_Mes & " And Year(lanc_dt_Data) = " & DatDepreciacao.Recordset!depr_cd_ano & _
                    " and empr_cd_empresa= " & CStr(PCodEmpresa) & " and plco_cd_Debito= " & DatDepreciacao.Recordset!ContaDespesa & " and plco_cd_Credito= " & DatDepreciacao.Recordset!ContaAtivo & _
                    " and lanc_cd_Patrimonio= '" & DatDepreciacao.Recordset!patr_cd_Patrimonio & "' AND lanc_tx_Origem= 'PD'"
                Conexao.Execute XLT_SQL
            End If
            
            XLT_VALDEPRECIADO = (XLO_PATRIMONIO!patr_vl_ValDepreciado) - (DatDepreciacao.Recordset!depr_vl_depreciacao)
            XLV_PERCENTDEPRECIADO = funTransfVirgPontoVariant(((XLT_VALDEPRECIADO) / (XLO_PATRIMONIO!patr_vl_compra)) * 100) '- Alteração em 15/09/08 - Patrícia
            
            If (XLO_NUMERODEPRECIACOES.Fields("Num_Depreciacoes").Value = 1) Then
                XLV_PERCENTDEPRECIADO = 0
            End If
            'Atualiza o valor drepreciado na tabela Patrinonios
            If XLO_PATRIMONIO!patr_tx_depreciado = "S" Then
                    XLT_SQL = "UPDATE Patrimonios set patr_vl_ValDepreciado= " & funTransfVirgPontoVariant(XLT_VALDEPRECIADO) & _
                    ", patr_pt_PercentDepr = " & funTransfVirgPontoVariant(XLV_PERCENTDEPRECIADO) & ", patr_nr_QtdMeses = (patr_nr_QtdMeses - 1), patr_tx_depreciado = 'N'  WHERE patr_cd_Patrimonio = '" & DatDepreciacao.Recordset!patr_cd_Patrimonio & "' AND empr_cd_empresa = " & CStr(PCodEmpresa)
            Else
                    XLT_SQL = "UPDATE Patrimonios set patr_vl_ValDepreciado= " & funTransfVirgPontoVariant(XLT_VALDEPRECIADO) & _
                    ", patr_pt_PercentDepr= " & funTransfVirgPontoVariant(XLV_PERCENTDEPRECIADO) & ", patr_nr_QtdMeses = (patr_nr_QtdMeses - 1)  WHERE patr_cd_Patrimonio = '" & DatDepreciacao.Recordset!patr_cd_Patrimonio & "' AND empr_cd_empresa = " & CStr(PCodEmpresa)
            End If
            
            Conexao.Execute XLT_SQL
            XLO_NUMERODEPRECIACOES.Close
            Conexao.CommitTrans
            
        Else
            XLO_DEPRECIACAO.Close
            XLO_LANCAMENTO.Close
            XLO_PATRIMONIO.Close
            subConectarControleDadosNV DatDepreciacao, XGT_SQL, Estatico
            Me.MousePointer = vbDefault
            Exit Sub

        End If
    Else
        XLO_DEPRECIACAO.Close
        XLO_LANCAMENTO.Close
        XLO_PATRIMONIO.Close
        subConectarControleDadosNV DatDepreciacao, XGT_SQL, Estatico
        Me.MousePointer = vbDefault
        Exit Sub

End If
XLO_DEPRECIACAO.Close
XLO_LANCAMENTO.Close
XLO_PATRIMONIO.Close
subConectarControleDadosNV DatDepreciacao, XGT_SQL, Estatico
Me.MousePointer = vbDefault
Exit Sub

Me.MousePointer = vbDefault
TrataErro:
    Conexao.RollbackTrans
    MsgBox Err.Description, vbCritical, "ERRO"
End Sub

Private Sub CmdGravar_Click()
    
    Dim XLO_RSPATRIMONIO             As New ADODB.Recordset
    Dim XLO_RSFECHAMENTO             As New ADODB.Recordset
    Dim XLO_RSLANCAMENTOS            As New ADODB.Recordset
    Dim XLD_VALDEPRECIADO            As Double
    Dim XLD_PERCENTPATR              As Double
    Dim XLI_NUM_LANCAMENTOS          As Integer
    Dim XLO_COMANDO                  As New ADODB.Command
    Dim XLT_EMPRESA                  As String
    Dim XLO_RSEMPRESA                As ADODB.Recordset
    Dim XLB_VENDADESCARTE            As Boolean
    Dim XLO_RSFECHAMENTODATAATUAL    As New ADODB.Recordset
    Dim XLI_STATUSANTERIOR           As Integer
    Dim XLD_VENDADESCARTEANTERIOR    As Date
    Dim XLO_RSFECHAMENTODATAANTERIOR As New ADODB.Recordset
    Dim XLD_VALORDIARIO              As Double
    Dim XLI_QTDDIASADEPRECIACAO      As Integer
    
    'Variáveis Anexo
    Dim file_num As String
    Dim file_length As Long
    Dim bytes() As Byte
    Dim num_blocks As Long
    Dim left_over As Long
    Dim block_num As Long
    
    SubQOpenRecordset XLO_RSEMPRESA, "SELECT empr_tx_cliente FROM Empresas", "Estatico"
    If Not (XLO_RSEMPRESA.EOF) Then
        XLT_EMPRESA = XLO_RSEMPRESA!empr_tx_cliente
    End If
    XLO_RSEMPRESA.Close
    Set XLO_RSEMPRESA = Nothing
    
    XLB_VENDADESCARTE = False
    
    
    On Error GoTo TrataErro
   
    'Função para verificar preenchimento dos campos obrigatórios
    If FunObrigatorioTXT(TxtEspecificacao, "O preenchimento do campo Especificação é Obrigatório") Then Exit Sub
    If XGB_PQUALICONT Then
      If FunObrigatorioCBO(CboCategoria, " Uma Categoria deve ser escolhida") Then Exit Sub
      If FunObrigatorioTXT(TxtMeses, "O Nº de meses para depreciação deve ser definido.") Then Exit Sub
      If FunObrigatorioCBO(CboPcr, " Um Centro de Custo deve ser definido") Then Exit Sub
      'Verifica se a categoria selecionada, ou qualquer de nível superior, possui plano de contas relacionado
    End If
    
    If PCliente = "APAE" Then
        If FunObrigatorioTXT(TxtNotaFiscal, "O preenchimento do campo Nota Fiscal é Obrigatório") Then Exit Sub
    End If
    
    If XInserir = "I" Then
      'Abre o banco de Dados para inserção
      XGT_SQL = "SELECT * FROM Patrimonios WHERE patr_cd_patrimonio = '-1'"
      SubQOpenRecordset XLO_RSPATRIMONIO, XGT_SQL, Dinamico
      XLO_RSPATRIMONIO.AddNew
      XLO_RSPATRIMONIO!patr_cd_Patrimonio = FunNulo(Trim(TxtCodigo.Text))
    
    Else 'Alteração
      XGT_SQL = "SELECT * FROM Patrimonios WHERE patr_cd_patrimonio = '" & Chave & "' AND empr_cd_empresa = '" & PCodEmpresa & "'"
      SubQOpenRecordset XLO_RSPATRIMONIO, XGT_SQL, Dinamico
    End If
    
    XLO_RSPATRIMONIO!patr_tx_especificacao = FunNulo(TxtEspecificacao.Text)
    XLO_RSPATRIMONIO!patr_tx_NumSerie = FunNulo(TxtCPatrimonio.Text)                                  '27/07/2011 - Daniel Coelho
    XLO_RSPATRIMONIO!patr_tx_observacao = FunNulo(TxtObservacao.Text)
    XLO_RSPATRIMONIO!patr_dt_cadastro = DtpCadastro.Value
    
    If TxtGarantia.Text <> "" Then
        XLO_RSPATRIMONIO!patr_nr_garantia = CDbl(TxtGarantia.Text)
    End If
    
    If XGB_EXPMOVPATCONT And (CboStatus.ListIndex + 1) > 3 And (IsNull(datCategoria.Recordset.Fields("capa_tx_MaterialControlado").Value) Or datCategoria.Recordset.Fields("capa_tx_MaterialControlado").Value = "N") And (IsNull(datCategoria.Recordset.Fields("plco_cd_ContaGanhoCapital").Value) Or IsNull(datCategoria.Recordset.Fields("plco_cd_ContaPerdaCapital").Value) Or IsNull(datCategoria.Recordset.Fields("plco_cd_conta").Value) Or IsNull(datCategoria.Recordset.Fields("plco_cd_contaAtivo").Value) Or IsNull(datCategoria.Recordset.Fields("plco_cd_contaInvestimento").Value)) Then
        MsgBox "As contas contábeis da categoria desse patrimônio não foram cadastradas. Não será possível criar os registros contábies para esse movimento.", vbInformation, "INFORMAÇÃO"
        Exit Sub
    End If
    
    If (CboStatus.ListIndex + 1) > 3 And IsNull(DtpVendaDescarte.Value) And CboStatus.ListIndex <> 5 Then
        MsgBox "É obrigatório informar a data de venda ou descarte para o status selecionado.", vbInformation, "INFORMAÇÃO"
        Exit Sub
    End If
    
    If Not CboStatus.Text = "" Then
        XLI_STATUSANTERIOR = IIf(Not IsNull(XLO_RSPATRIMONIO!patr_tx_status), CInt(XLO_RSPATRIMONIO!patr_tx_status), 0)
        XLO_RSPATRIMONIO!patr_tx_status = Format$(CboStatus.ListIndex + 1, "00")
        'Verifique se o usuário tem permissão para alterar o status do patrimônio
        If ((CboStatus.ListIndex + 1) > 3 Or (XLI_STATUSANTERIOR <> 0 And XLI_STATUSANTERIOR > 3 And (CboStatus.ListIndex + 1) < 4)) And Not FunVerifica_Permissao_SemMsg("TelaCadPatrimonio", 5) Then
            MsgBox "Você não tem permissão para alterar o status de patrimônio para (Descartado ou Vendido) ou de (Descartado ou Vendido) para outro status.", vbInformation, "INFORMAÇÃO"
            Exit Sub
        End If
    End If
    
    If Not CboPcr.Text = "" Then
        XLO_RSPATRIMONIO!cere_cd_pcr = funNull(DatPcr.Recordset.Fields("cere_cd_pcr"))
    End If
    
    If TxtNotaFiscal.Text <> "" Then
        XLO_RSPATRIMONIO!patr_tx_NotaFiscal = TxtNotaFiscal.Text
    End If
    
    If XLT_EMPRESA = "APAE" Then
            '15/04/10 verifica se a data de compra foi alterada e só permite alteração se o mês da data da compra não foi fechado.
            If XInserir <> "I" Then
                    If Not (IsNull(XLO_RSPATRIMONIO!patr_dt_compra)) Then
                        If XLO_RSPATRIMONIO!patr_dt_compra <> DtpCompra.Value Then
                            If IsDate(DtpCompra.Value) Then
                                If funMesFechado(CVDate(Format(DtpCompra, "MM/yyyy"))) <> "A" Then
                                    XGT_SQL = "A Data da Compra do Patrimônio não pode ser alterada, pois o mês de compra está fechado. " _
                                    + Chr(13) + "Entre em contato com a Contabilidade."
                                    MsgBox XGT_SQL, vbCritical, "ATENÇÃO"
                                    
                                    TabPatrimonio.TabEnabled(1) = False
                                Else
                                    XLO_RSPATRIMONIO!patr_dt_compra = DtpCompra.Value
                                End If
                            End If
                        Else
                            XLO_RSPATRIMONIO!patr_dt_compra = DtpCompra.Value
                        End If
                    Else
                        If IsDate(DtpCompra.Value) Then
                            If funMesFechado(CVDate(Format(DtpCompra, "MM/yyyy"))) <> "A" Then
                                XGT_SQL = "O mês da Data da Compra do Patrimônio está fechado. " _
                                + Chr(13) + "Entre em contato com a Contabilidade."
                                MsgBox XGT_SQL, vbCritical, "ATENÇÃO"
                                
                                TabPatrimonio.TabEnabled(1) = False
                                Exit Sub
                            Else
                                XLO_RSPATRIMONIO!patr_dt_compra = DtpCompra.Value
                            End If
                        End If
                    End If
            
            Else
                    If funMesFechado(CVDate(Format(DtpCompra, "MM/yyyy"))) <> "A" Then
                        XGT_SQL = "A Data da Compra do Patrimônio não pode ser incluída, pois o mês de compra está fechado. " _
                        + Chr(13) + "Entre em contato com a Contabilidade."
                        MsgBox XGT_SQL, vbCritical, "ATENÇÃO"
                        TabPatrimonio.TabEnabled(1) = False
                        Exit Sub
                    Else
                        XLO_RSPATRIMONIO!patr_dt_compra = DtpCompra.Value
                    End If
            End If
                
            '15/04/10 verifica se o Valor de compra foi alterado e só permite alteração se o mês da data da compra não foi fechado.
            If XInserir <> "I" Then
                        If Not (IsNull(XLO_RSPATRIMONIO!patr_vl_compra)) Then
                            If TxtVlCompra.Text <> "" And (XLO_RSPATRIMONIO!patr_vl_compra <> CDbl(Format(TxtVlCompra.Text, "standard"))) Then
                                If IsDate(DtpCompra.Value) Then
                                    If funMesFechado(CVDate(Format(DtpCompra, "MM/yyyy"))) <> "A" Then
                                        XGT_SQL = "O valor de Compra do Patrimônio não pode ser alterado, pois o mês da compra está fechado. " _
                                        + Chr(13) + "Entre em contato com a Contabilidade."
                                        MsgBox XGT_SQL, vbCritical, "ATENÇÃO"
                                        Exit Sub
                                    Else
                                        XLO_RSPATRIMONIO!patr_vl_compra = CDbl(Format(TxtVlCompra.Text, "standard"))
                                    End If
                                End If
                            Else
                                XLO_RSPATRIMONIO!patr_vl_compra = CDbl(Format(TxtVlCompra.Text, "standard"))
                            End If
                        Else
                            If TxtVlCompra.Text <> "" Then
                                If IsDate(DtpCompra.Value) Then
                                    If funMesFechado(CVDate(Format(DtpCompra, "MM/yyyy"))) <> "A" Then
                                        XGT_SQL = "O valor de Compra do Patrimônio não pode ser alterado, pois o mês da compra está fechado. " _
                                        + Chr(13) + "Entre em contato com a Contabilidade."
                                        MsgBox XGT_SQL, vbCritical, "ATENÇÃO"
                                        Exit Sub
                                    Else
                                        XLO_RSPATRIMONIO!patr_vl_compra = CDbl(Format(TxtVlCompra.Text, "standard"))
                                    End If
                                End If
                            End If
                        End If
            Else
                        If IsDate(DtpCompra.Value) Then
                            If funMesFechado(CVDate(Format(DtpCompra, "MM/yyyy"))) <> "A" Then
                                XGT_SQL = "O valor de Compra do Patrimônio não pode ser alterado, pois o mês da compra está fechado. " _
                                + Chr(13) + "Entre em contato com a Contabilidade."
                                MsgBox XGT_SQL, vbCritical, "ATENÇÃO"
                                Exit Sub
                            Else
                                XLO_RSPATRIMONIO!patr_vl_compra = CDbl(Format(TxtVlCompra.Text, "standard"))
                            End If
                        End If
            End If
            
            '19/04/10 verifica se a categoria foi alterada e só permite alteração se o mês da data da compra não foi fechado.
            If XInserir <> "I" Then
                        If Not (IsNull(XLO_RSPATRIMONIO!capa_cd_categoria)) Then
                            If CboCategoria.Text <> "" And (XLO_RSPATRIMONIO!capa_cd_categoria <> funNull(datCategoria.Recordset.Fields("capa_cd_categoria"))) Then
                                If IsDate(DtpCompra.Value) Then
                                    If funMesFechado(CVDate(Format(DtpCompra, "MM/yyyy"))) <> "A" Then
                                        XGT_SQL = "A categoria do Patrimônio não pode ser alterada, pois o mês da compra está fechado. " _
                                        + Chr(13) + "Entre em contato com a Contabilidade."
                                        MsgBox XGT_SQL, vbCritical, "ATENÇÃO"
                                        Exit Sub
                                    Else
                                        XLO_RSPATRIMONIO!capa_cd_categoria = funNull(datCategoria.Recordset.Fields("capa_cd_categoria"))
                                    End If
                                End If
                            Else
                                XLO_RSPATRIMONIO!capa_cd_categoria = funNull(datCategoria.Recordset.Fields("capa_cd_categoria"))
                            End If
                        Else
                            If CboCategoria.Text <> "" Then
                                If IsDate(DtpCompra.Value) Then
                                    If funMesFechado(CVDate(Format(DtpCompra, "MM/yyyy"))) <> "A" Then
                                        XGT_SQL = "A categoria do Patrimônio não pode ser alterada, pois o mês da compra está fechado. " _
                                        + Chr(13) + "Entre em contato com a Contabilidade."
                                        MsgBox XGT_SQL, vbCritical, "ATENÇÃO"
                                        Exit Sub
                                    Else
                                        XLO_RSPATRIMONIO!capa_cd_categoria = funNull(datCategoria.Recordset.Fields("capa_cd_categoria"))
                                    End If
                                End If
                            End If
                        End If
        
            Else
                        If IsDate(DtpCompra.Value) Then
                            If funMesFechado(CVDate(Format(DtpCompra, "MM/yyyy"))) <> "A" Then
                                XGT_SQL = "A categoria do Patrimônio não pode ser alterada, pois o mês da compra está fechado. " _
                                + Chr(13) + "Entre em contato com a Contabilidade."
                                MsgBox XGT_SQL, vbCritical, "ATENÇÃO"
                                Exit Sub
                            Else
                                XLO_RSPATRIMONIO!capa_cd_categoria = funNull(datCategoria.Recordset.Fields("capa_cd_categoria"))
                            End If
                        End If
            End If
            
            '19/04/10 verifica se o fornecedor foi alterado e só permite alteração se o mês da data da compra não foi fechado.
            
            
            If XInserir <> "I" Then
                            If Not (IsNull(XLO_RSPATRIMONIO!focl_cd_forncli)) Then
                            If CboFornecedor.Text <> "" And (XLO_RSPATRIMONIO!focl_cd_forncli <> Val(funNull(CboFornecedor.BoundText))) Then
                                If IsDate(DtpCompra.Value) Then
                                    If funMesFechado(CVDate(Format(DtpCompra, "MM/yyyy"))) <> "A" Then
                                        XGT_SQL = "O fornecedor do Patrimônio não pode ser alterado, pois o mês da compra está fechado. " _
                                        + Chr(13) + "Entre em contato com a Contabilidade."
                                        MsgBox XGT_SQL, vbCritical, "ATENÇÃO"
                                        Exit Sub
                                    Else
                                        XLO_RSPATRIMONIO!focl_cd_forncli = funNull(CboFornecedor.BoundText)
                                    End If
                                End If
                            Else
                                XLO_RSPATRIMONIO!focl_cd_forncli = funNull(CboFornecedor.BoundText)
                            End If
                        Else
                            If CboFornecedor.Text <> "" Then
                                If IsDate(DtpCompra.Value) Then
                                    If funMesFechado(CVDate(Format(DtpCompra, "MM/yyyy"))) <> "A" Then
                                        XGT_SQL = "O fornecedor do Patrimônio não pode ser alterado, pois o mês da compra está fechado. " _
                                        + Chr(13) + "Entre em contato com a Contabilidade."
                                        MsgBox XGT_SQL, vbCritical, "ATENÇÃO"
                                        Exit Sub
                                    Else
                                        XLO_RSPATRIMONIO!focl_cd_forncli = funNull(CboFornecedor.BoundText)
                                    End If
                                End If
                            End If
                        End If
            Else
                        If IsDate(DtpCompra.Value) Then
                            If funMesFechado(CVDate(Format(DtpCompra, "MM/yyyy"))) <> "A" Then
                                XGT_SQL = "O fornecedor do Patrimônio não pode ser alterado, pois o mês da compra está fechado. " _
                                + Chr(13) + "Entre em contato com a Contabilidade."
                                MsgBox XGT_SQL, vbCritical, "ATENÇÃO"
                                Exit Sub
                            Else
                                XLO_RSPATRIMONIO!focl_cd_forncli = funNull(CboFornecedor.BoundText)
                            End If
                        End If
            End If
         
  '------------------------------------------------------------------------------
    Else '21/07/10
            If IsDate(DtpCompra.Value) Then
                XLO_RSPATRIMONIO!patr_dt_compra = DtpCompra.Value
            End If
            XLO_RSPATRIMONIO!patr_vl_compra = CDbl(Format(TxtVlCompra.Text, "standard"))
            XLO_RSPATRIMONIO!capa_cd_categoria = funNull(datCategoria.Recordset.Fields("capa_cd_categoria"))
            XLO_RSPATRIMONIO!focl_cd_forncli = funNull(CboFornecedor.BoundText)
    End If
    
    If XFI_TAXA_OU_MENSAL = False Then
        XLO_RSPATRIMONIO!patr_nr_MesesDep = Val(TxtMeses.Text)
        XLO_RSPATRIMONIO!patr_pt_TaxaDep = 0
        XLO_RSPATRIMONIO!patr_tx_Taxa_Ou_Mensal = 0
    Else
        XLO_RSPATRIMONIO!patr_nr_MesesDep = 0
        XLO_RSPATRIMONIO!patr_pt_TaxaDep = CDbl(TxtMeses.Text)
        XLO_RSPATRIMONIO!patr_tx_Taxa_Ou_Mensal = 1

    End If
    
    'Atualiza as tabelas Lancamentos e Depreciacao
'    If XInserir <> "I" And CDbl(FunNuloVal(TxtMesJA.Text)) <> 0 Then
'        XGT_SQL = "SELECT * FROM LANCAMENTOS WHERE lanc_cd_Patrimonio = '" & Chave & "' AND empr_cd_empresa = " & CStr(PCodEmpresa)
'        SubQOpenRecordset XLO_RSLANCAMENTOS, XGT_SQL, Dinamico
'        If Not XLO_RSLANCAMENTOS.EOF Then
'            XLI_NUM_LANCAMENTOS = XLO_RSLANCAMENTOS.RecordCount
'            XLO_RSLANCAMENTOS.Close
'            Set XLO_RSLANCAMENTOS = Nothing
'        End If
'
'
'        XLD_VALORDIARIO = Format(CDbl(TxtVlCompra.Text) / DateDiff("D", CDate(DtpCompra.Value), DateAdd("M", CInt(TxtMeses.Text), CDate(DtpCompra.Value))), "standard")
'
'        If XLI_NUM_LANCAMENTOS <> 0 Then
                        '                With XLO_COMANDO
                        '                 .CommandTimeout = 0
                        '                 .CommandText = "sp_PATFechamento"
                        '                 .CommandType = adCmdStoredProc
                        '                 Set XLO_COMANDO.ActiveConnection = Conexao
                        '                End With
                        '                XLO_COMANDO.Parameters(1).Value = Chave
                        '                XLO_COMANDO.Parameters(2).Value = PCodEmpresa
                        '                'XLO_COMANDO.Parameters(3).Value = (XLD_VALDEPRECIADO / XLI_NUM_LANCAMENTOS)
                        '                XLO_COMANDO.Parameters(3).Value = CDbl(Format(((CDbl(LblValorBem2.Caption) / CDbl(TxtMeses.Text))), "##,##.##"))
                        '                XLO_COMANDO.Parameters(4).Value = CDbl(FunNuloVal(TxtMesJA.Text))
                        '                XLO_COMANDO.Parameters(5).Value = CDate(DtpCompra.Value)
                        '                XLO_COMANDO.Parameters(6).Value = XLD_VALORDIARIO
                        '                XLO_COMANDO.Execute
                                    'A pedido da APAE. A correção da depreciação dever ser com base na depreciação diária.
'            With XLO_COMANDO
'             .CommandTimeout = 0
'             .CommandText = "sp_PATFechamentoDepreciacaoDiaria"
'             .CommandType = adCmdStoredProc
'             Set XLO_COMANDO.ActiveConnection = Conexao
'            End With
'            XLO_COMANDO.Parameters(1).Value = Chave
'            XLO_COMANDO.Parameters(2).Value = PCodEmpresa
'            XLO_COMANDO.Parameters(3).Value = CDate(DtpCompra.Value)
'            XLO_COMANDO.Parameters(4).Value = XLD_VALORDIARIO
'            XLO_COMANDO.Execute
'        End If
'    End If

'  'Atualiza grid de depreciação
'  XGT_SQL = "SELECT * FROM ConsPATDepreciacaoPatrimonio where patr_cd_Patrimonio= '" & Chave & "' AND empr_cd_empresa = " & PCodEmpresa & " ORDER BY MesAno" ' Verifica se existem registros de depreciação para o patrimônio
'  subConectarControleDadosNV DatDepreciacao, XGT_SQL, Estatico

'****************************Se for alterar o número de meses a depreciar ou a taxa****************************
'   If XFI_TAXA_OU_MENSAL = False And CDbl(FunNuloVal(TxtMeses.Text)) <> 0 And TxtValDepreciado.Text <> "" Then   'Cálculo da depreciação pelo número de meses
''          If CDbl(LblValorBem2.Caption) <> 0 Then
''            XLD_VALDEPRECIADO = Format(((CDbl(LblValorBem2.Caption) / CDbl(TxtMeses.Text))), "##,##.##") * CDbl(TxtMesJA.Text) ' 09/12/08 - Patrícia Anterior: XLD_VALDEPRECIADO = (CDec(LblValorBem2.Caption) / CDbl(TxtMeses.Text)) * CDbl(TxtMesJA.Text)
''          End If
'
'          If Not DatDepreciacao.Recordset.EOF Then
'            XLD_VALDEPRECIADO = 0
'            DatDepreciacao.Recordset.MoveFirst
'          End If
'
'          While Not DatDepreciacao.Recordset.EOF
'
'            XLD_VALDEPRECIADO = XLD_VALDEPRECIADO + CDbl(DatDepreciacao.Recordset.Fields("depr_vl_depreciacao"))
'
'            DatDepreciacao.Recordset.MoveNext
'          Wend
'
'          If (DatDepreciacao.Recordset.RecordCount) <> 0 Then
'                XLD_PERCENTPATR = ((XLD_VALDEPRECIADO / CDbl(LblValorBem2.Caption))) * 100
'          Else
'                XLD_PERCENTPATR = CDbl(FunNuloVal(TxtMesJA))
'          End If
'
'   Else 'Cálculo da depreciação através da Taxa
'
'          If (DatDepreciacao.Recordset.RecordCount) <> 0 Then
'                XLD_VALDEPRECIADO = (CDbl(FunNuloVal(LblValorBem2.Caption))) * (CDbl(FunNuloVal(TxtMeses.Text)) / 100)
'                'XLD_PERCENTPATR = ((CDbl(FunNuloVal(LblValorBem2.Caption)) / XLD_VALDEPRECIADO)) * 100
'                XLD_PERCENTPATR = (XLD_VALDEPRECIADO / (CDbl(FunNuloVal(LblValorBem2.Caption)))) * 100
'          Else
'                XLD_PERCENTPATR = CDbl(FunNuloVal(TxtMesJA))
'                XLD_VALDEPRECIADO = (CDbl(FunNuloVal(LblValorBem2.Caption))) * (CDbl(FunNuloVal(TxtMesJA.Text)) / 100)
'          End If
'   End If

'****************************************************************************************************************
'    If XInserir <> "I" And CDbl(FunNuloVal(TxtMesJA.Text)) <> 0 And CDbl(FunNulo(TxtValDepreciado)) <> 0 Then ' Inserido em 17/09/08 - Patrícia
'        XLO_RSPATRIMONIO!patr_pt_PercentDepr = XLD_PERCENTPATR
'    End If
'
'    If (DatDepreciacao.Recordset.RecordCount) <> 0 And optTaxa.Value = True Then
'        'XLO_RSPATRIMONIO!patr_vl_ValDepreciado = XLD_VALDEPRECIADO * DatDepreciacao.Recordset.RecordCount
'        XLO_RSPATRIMONIO!patr_vl_ValDepreciado = IIf(Not IsNull(XLO_RSPATRIMONIO!patr_vl_ValDepreciado), XLO_RSPATRIMONIO!patr_vl_ValDepreciado, 0) + XLD_VALDEPRECIADO
'        'XLD_VALDEPRECIADO = XLD_VALDEPRECIADO * DatDepreciacao.Recordset.RecordCount
'        XLD_VALDEPRECIADO = IIf(Not IsNull(XLO_RSPATRIMONIO!patr_vl_ValDepreciado), XLO_RSPATRIMONIO!patr_vl_ValDepreciado, 0) + XLD_VALDEPRECIADO
'    End If
'
'    If (DatDepreciacao.Recordset.RecordCount) <> 0 And optNumeroMeses.Value = True Then
'        'XLO_RSPATRIMONIO!patr_vl_ValDepreciado = XLD_VALDEPRECIADO
'        XLO_RSPATRIMONIO!patr_vl_ValDepreciado = IIf(Not IsNull(XLO_RSPATRIMONIO!patr_vl_ValDepreciado), XLO_RSPATRIMONIO!patr_vl_ValDepreciado, 0) + XLD_VALDEPRECIADO
'    End If
'
'    If (DatDepreciacao.Recordset.RecordCount) <> 0 And (TxtMesJA.Text <> "" And optNumeroMeses.Value = True) Then
'        XLO_RSPATRIMONIO!patr_nr_QtdMeses = DatDepreciacao.Recordset.RecordCount
'    End If
    

   
    'O valor mínino para depreciação é 326,61
    'If TxtVlCompra.Text >= 326.61 Then
      'XLO_RSPATRIMONIO!patr_tx_deprecia = "S"
    'Else
      If ChkDepreciacao.Value = 1 Then
        XLO_RSPATRIMONIO!patr_tx_deprecia = "S"
      Else
        XLO_RSPATRIMONIO!patr_tx_deprecia = "N"
      End If
      
      If ChkErgonomico.Value = 1 Then
        XLO_RSPATRIMONIO!patr_tx_ergonomico = "S"
      Else
        XLO_RSPATRIMONIO!patr_tx_ergonomico = "N"
      End If
      
    'End If
    
    If TxtValDepreciado.Text <> "" Then
        If CDbl(Format(TxtValDepreciado.Text, "standard")) >= CDbl(Format(TxtVlCompra.Text, "standard")) Then
          XLO_RSPATRIMONIO!patr_tx_depreciado = "S"
        Else
          XLO_RSPATRIMONIO!patr_tx_depreciado = "N"
        End If
    End If
    
    If XInserir <> "I" And (Not IsNull(XLO_RSPATRIMONIO!patr_dt_VendaDescarte) Or Not IsNull(DtpVendaDescarte.Value)) And (IsNull(datCategoria.Recordset.Fields("capa_tx_MaterialControlado").Value) Or datCategoria.Recordset.Fields("capa_tx_MaterialControlado").Value = "N") Then
    
        If Not IsNull(XLO_RSPATRIMONIO!patr_dt_VendaDescarte) And IsNull(DtpVendaDescarte.Value) Then
            XLD_VENDADESCARTEANTERIOR = XLO_RSPATRIMONIO!patr_dt_VendaDescarte
        Else
            XLD_VENDADESCARTEANTERIOR = CDate(DtpVendaDescarte.Value)
        End If
        
        If XGB_EXPMOVPATCONT Then
            
            'Verifica se o mês para a data atual de descarte/venda está fechado
            If Not IsNull(DtpVendaDescarte.Value) Then
                SubQOpenRecordset XLO_RSFECHAMENTODATAATUAL, "SELECT * FROM Fechamento WHERE fech_dt_Mes = '" & Format(CDate("01/" & Month(DtpVendaDescarte.Value) & "/" & Year(DtpVendaDescarte.Value)), "MM/DD/YYYY") & "' AND fech_tx_Status = 'F' AND empr_cd_empresa = " & PCodEmpresa & "", "Estatico"
            End If
            'Verifica se o mês para a data anterior de descarte/venda está fechado
            SubQOpenRecordset XLO_RSFECHAMENTODATAANTERIOR, "SELECT * FROM Fechamento WHERE fech_dt_Mes = " & Format(CDate("01/" & Month(XLD_VENDADESCARTEANTERIOR) & "/" & Year(XLD_VENDADESCARTEANTERIOR)), "MM/DD/YYYY") & " AND fech_tx_Status = 'F' AND empr_cd_empresa = " & PCodEmpresa & "", "Estatico"
            
        End If
        
        'Se descartado ou vencido
        If (CboStatus.ListIndex + 1) = 4 Or (CboStatus.ListIndex + 1) = 5 Then
            XLO_RSPATRIMONIO!patr_dt_VendaDescarte = IIf(IsDate(DtpVendaDescarte.Value), DtpVendaDescarte.Value, Null)
            XLB_VENDADESCARTE = True
        End If
        
        If XGB_EXPMOVPATCONT Then
        
            'Verifica se foi alterado o status de vendido ou descartado para outro status
            If XLI_STATUSANTERIOR > 3 And (CboStatus.ListIndex + 1) < 4 And XLO_RSFECHAMENTODATAANTERIOR.EOF Then
                'Exclui os lançamentos de descarte/venda da contabilidade
                Conexao.Execute "DELETE FROM Lancamentos WHERE lanc_dt_data = '" & Format(XLD_VENDADESCARTEANTERIOR, "MM/DD/YYYY") & "' AND (lanc_tx_Origem = 'PS' OR lanc_tx_Origem = 'PV') AND empr_cd_empresa = " & PCodEmpresa & " AND lanc_cd_Patrimonio = '" & TxtCodigo.Text & "'"
                XLO_RSPATRIMONIO!patr_dt_VendaDescarte = Null
            ElseIf XLI_STATUSANTERIOR > 3 And (CboStatus.ListIndex + 1) < 4 And Not XLO_RSFECHAMENTODATAANTERIOR.EOF Then
                MsgBox "Não será possivel alterar o status desse registro, o mês contábil referente a data de descarte/venda está fechado.", vbInformation, "INFORMAÇÃO"
                Exit Sub
            End If
            
        End If
    Else
        
        'Se descartado ou vencido
        If (CboStatus.ListIndex + 1) = 4 Or (CboStatus.ListIndex + 1) = 5 Then
            XLO_RSPATRIMONIO!patr_dt_VendaDescarte = IIf(IsDate(DtpVendaDescarte.Value), DtpVendaDescarte.Value, Null)
        ElseIf XLI_STATUSANTERIOR > 3 And (CboStatus.ListIndex + 1) < 4 Then
            XLO_RSPATRIMONIO!patr_dt_VendaDescarte = Null
        End If
        
    End If
    
    If TxtAnexo.Caption <> "" And TxtAnexo.Caption <> "*.pdf" Then
        file_num = FreeFile
        Open TxtAnexo.Caption For Binary Access Read As #file_num
       
        file_length = LOF(file_num)
       
        If file_length > 0 Then
            num_blocks = file_length / BLOCK_SIZE
            left_over = file_length Mod BLOCK_SIZE
           
            ReDim bytes(BLOCK_SIZE)
            For block_num = 1 To num_blocks
                Get #file_num, , bytes()
                XLO_RSPATRIMONIO.Fields("patr_im_Anexo").AppendChunk bytes()
                
            Next block_num
           
            If left_over > 0 Then
                ReDim bytes(left_over)
                Get #file_num, , bytes()
                XLO_RSPATRIMONIO.Fields("patr_im_Anexo").AppendChunk bytes()
            End If
           
            Close #file_num
        End If
    End If
    
    XLO_RSPATRIMONIO!empr_cd_empresa = PCodEmpresa
    XLO_RSPATRIMONIO.Update
    Chave = TxtCodigo.Text
    
    'CONTABILIDADE
    If XGB_EXPMOVPATCONT Then
        
        If XInserir <> "I" And Not IsNull(datCategoria.Recordset.Fields("plco_cd_ContaGanhoCapital").Value) And Not IsNull(datCategoria.Recordset.Fields("plco_cd_ContaPerdaCapital").Value) And Not IsNull(datCategoria.Recordset.Fields("plco_cd_contaAtivo").Value) And Not IsNull(datCategoria.Recordset.Fields("plco_cd_contaInvestimento").Value) And XLB_VENDADESCARTE = True And (IsNull(datCategoria.Recordset.Fields("capa_tx_MaterialControlado").Value) Or datCategoria.Recordset.Fields("capa_tx_MaterialControlado").Value = "N") Then
            
            If XLO_RSFECHAMENTODATAATUAL.EOF Then
                If XLO_RSFECHAMENTODATAANTERIOR.EOF Then
                    'Exclui os lançamentos da data anterior
                    Conexao.Execute "DELETE FROM Lancamentos WHERE lanc_dt_data = '" & Format(XLD_VENDADESCARTEANTERIOR, "MM/DD/YYYY") & "' AND (lanc_tx_Origem = 'PS' OR lanc_tx_Origem = 'PV') AND empr_cd_empresa = " & PCodEmpresa & " AND lanc_cd_Patrimonio = '" & Trim(TxtCodigo.Text) & "'"
                    'Cria os lançamentos
                     Contabilizar
                Else
                    MsgBox "O mês " & Format(Month(XLD_VENDADESCARTEANTERIOR), "00") & "/" & Year(XLD_VENDADESCARTEANTERIOR) & " já está fechado, não será possível excluir os lançamentos desse patrimônio referente a data anterior descarte/venda escolhida."
                End If
            Else
                MsgBox "O mês contábil referente a data de venda/descarte escolhida está fechado, não será possível registrar os lançamentos para esse movimento.", vbInformation, "INFORMAÇÃO"
            End If
               
            XLO_RSFECHAMENTODATAANTERIOR.Close
            XLO_RSFECHAMENTODATAATUAL.Close
            
        End If
        
    End If
    
    If XInserir = "A" Then
      XInserir = "A"
      Me.Caption = "Alteração de Patrimônio"
      Unload Me
    Else
      XLI_QTDINSERIDOS = XLI_QTDINSERIDOS + 1
      CmdNovo_Click
      CmdNovo.Enabled = True
      Unload Me
    End If
XLO_RSPATRIMONIO.Close
Set XLO_RSPATRIMONIO = Nothing
Exit Sub

TrataErro:
   If Err.Number = -2147217873 Then
     MsgBox "Já existe esse código para outro patrimônio!", vbCritical, "ATENÇÃO"
   Else
     MsgBox Err.Description, vbCritical, "ERRO"
   End If
End Sub

Public Sub Contabilizar()
    'Origem = PS - Patrimônio Descarte/Patrimônio Venda
     Dim XLI_LOTE As Long
     Dim XLI_LANCAMENTO As Long
     Dim XLT_HISTORICO As String
     Dim XLI_DEPRECIACAO As Double
     Dim XLI_SALDOPATRIMONIO As Double
     Dim XLO_CHECAGEM As New ADODB.Recordset
     Dim XLI_VALORCOMPRA As Double
     Dim XLI_VALORDEPRECIADO As Double
     Dim XLT_SQL As String
     Dim XLT_MOVIMENTO As String
     Dim XLT_ORIGEM As String
     
     On Error GoTo TrataErro
     
     If (CboStatus.ListIndex + 1) = 4 Then
         XLT_MOVIMENTO = "VENDA"
         XLT_ORIGEM = "PV"
     ElseIf (CboStatus.ListIndex + 1) = 5 Then
         XLT_MOVIMENTO = "DESCARTE"
         XLT_ORIGEM = "PS"
     End If
     
     XLI_SALDOPATRIMONIO = 0
     XLI_VALORCOMPRA = CDbl(TxtVlCompra.Text)
     XLI_VALORDEPRECIADO = IIf(TxtValDepreciado.Text <> "", CDbl(TxtValDepreciado.Text), 0)
     XLI_SALDOPATRIMONIO = XLI_VALORCOMPRA - XLI_VALORDEPRECIADO
     
     XLT_SQL = "SELECT * FROM Lancamentos " & _
               "WHERE lanc_dt_data = " & FunNuloData(DtpVendaDescarte.Value, NomeSgbd) & _
                     " AND lanc_tx_origem = 'PS' AND " & _
                     "empr_cd_empresa = " & PCodEmpresa & _
              " ORDER BY lanc_nr_lote DESC, lanc_cd_lanc DESC"
     SubQOpenRecordset XLO_CHECAGEM, XLT_SQL, Estatico
     
     If XLO_CHECAGEM.EOF Then
         XLI_LOTE = FunDefinirUltimoLote(DtpVendaDescarte.Value)
         XLI_LANCAMENTO = 0
     Else
         XLI_LOTE = XLO_CHECAGEM!lanc_nr_lote
         XLI_LANCAMENTO = XLO_CHECAGEM!lanc_cd_lanc
     End If
     XLO_CHECAGEM.Close
     
     Conexao.BeginTrans
     'Gravação dos registros de transferência de patrimônios na tabela de Lançamentos da contabilidade
    
    'Acumulado Depreciação
    XLI_LANCAMENTO = XLI_LANCAMENTO + 1
    XLT_HISTORICO = "BAIXA POR " & XLT_MOVIMENTO & " DE IMOBILIZADO BP Nº " & TxtCodigo.Text & ", " & TxtEspecificacao.Text & ", " & _
                "DATA DE COMPRA " & IIf(Not IsNull(DtpCompra.Value), DtpCompra.Value, "") & ", " & _
                "FORNECEDOR " & IIf(Not IsNull(Datfornecedor.Recordset.Fields("focl_tx_Fantasia")), Datfornecedor.Recordset.Fields("focl_tx_Fantasia"), "") & ", " & _
                "Nº DA NF " & IIf(TxtNotaFiscal.Text <> "", TxtNotaFiscal, "") & "."

    If XLI_VALORDEPRECIADO <> 0 Then
    
        XLT_SQL = "INSERT INTO Lancamentos (" & _
                         "lanc_dt_Data, " & _
                         "lanc_nr_Lote, " & _
                         "lanc_cd_Lanc, " & _
                         "empr_cd_empresa, " & _
                         "plco_cd_Debito," & _
                         "cere_cd_pcrDebitar, " & _
                         "plco_cd_Credito, " & _
                         "cere_cd_pcrCreditar, " & _
                         "lanc_vl_valor," & _
                         "lanc_tx_historico, " & _
                         "lanc_tx_Origem, " & _
                         "lanc_cd_Patrimonio " & _
                         ") "
         XLT_SQL = XLT_SQL & " VALUES (" & _
                         FunNuloData(DtpVendaDescarte.Value, NomeSgbd) & ", " & _
                         CStr(XLI_LOTE) & "," & _
                         CStr(XLI_LANCAMENTO) & "," & _
                         PCodEmpresa & ",'" & _
                         datCategoria.Recordset.Fields("plco_cd_ContaAtivo").Value & "', '" & _
                         DatPcr.Recordset.Fields("cere_cd_pcr") & "' , '" & _
                         datCategoria.Recordset.Fields("plco_cd_ContaGanhoCapital").Value & "', '" & _
                         DatPcr.Recordset.Fields("cere_cd_pcr") & "' , " & _
                         FunTrataFloat(XLI_VALORDEPRECIADO) & ", '" & _
                         XLT_HISTORICO & "', '" & _
                         XLT_ORIGEM & "','" & _
                         TxtCodigo.Text & "'" & _
                         ")"
                         
         Conexao.Execute XLT_SQL
     
     End If
     
     'Valor da Compra
     XLI_LANCAMENTO = XLI_LANCAMENTO + 1
     XLT_SQL = "INSERT INTO Lancamentos (" & _
                     "lanc_dt_Data, " & _
                     "lanc_nr_Lote, " & _
                     "lanc_cd_Lanc, " & _
                     "empr_cd_empresa, " & _
                     "plco_cd_Debito," & _
                     "cere_cd_pcrDebitar, " & _
                     "plco_cd_Credito, " & _
                     "cere_cd_pcrCreditar, " & _
                     "lanc_vl_valor," & _
                     "lanc_tx_historico, " & _
                     "lanc_tx_Origem, " & _
                     "lanc_cd_Patrimonio " & _
                     ") "
     XLT_SQL = XLT_SQL & " VALUES (" & _
                     FunNuloData(DtpVendaDescarte.Value, NomeSgbd) & ", " & _
                     CStr(XLI_LOTE) & "," & _
                     CStr(XLI_LANCAMENTO) & "," & _
                     PCodEmpresa & ",'" & _
                     datCategoria.Recordset.Fields("plco_cd_ContaPerdaCapital").Value & "', '" & _
                     DatPcr.Recordset.Fields("cere_cd_pcr") & "' , '" & _
                     datCategoria.Recordset.Fields("plco_cd_ContaInvestimento").Value & "', '" & _
                     DatPcr.Recordset.Fields("cere_cd_pcr") & "' , " & _
                     FunTrataFloat(XLI_VALORCOMPRA) & ", '" & _
                     XLT_HISTORICO & "', '" & _
                     XLT_ORIGEM & "','" & _
                     TxtCodigo.Text & "'" & _
                     ")"
                     
     Conexao.Execute XLT_SQL
     
     Conexao.CommitTrans
     
     Exit Sub
     
TrataErro:
     
     Conexao.RollbackTrans
     MsgBox "Ocorreu um erro ao realizar os lançamentos contábeis de " & XLT_MOVIMENTO & " desse patrimônio.", vbCritical, "ERRO"

End Sub

Private Sub CmdLimparCategoria_Click()
  
  CboCategoria.Text = ""
  CboCategoria.BoundText = ""
  MskCategoria.PromptInclude = False
  MskCategoria.Text = ""
  MskCategoria.PromptInclude = True
  
End Sub

Private Sub CmdLimparFornecedor_Click()
  
  CboFornecedor.Text = ""
  CboFornecedor.BoundText = ""
  
End Sub

Private Sub CmdNovo_Click()

  Me.Caption = "Cadastro de Patrimônio"
  XInserir = "I"
  TxtCodigo.Enabled = True
  CboCategoria.Enabled = True
  TxtEspecificacao.Enabled = True
  
  TxtCPatrimonio.Enabled = True
  
  CboFornecedor.Enabled = True
  TxtVlCompra.Enabled = True
  CboStatus.Enabled = True
  TxtGarantia.Enabled = True
  MskPcr.Enabled = True
  CboPcr.Enabled = True
  CmdNovo.Enabled = False
  
  TxtCodigo.Text = ""
  CboCategoria.Text = ""
  TxtEspecificacao.Text = ""
  
  TxtCPatrimonio.Text = ""
  
  CboFornecedor.Text = ""
  CboFornecedor.BoundColumn = ""
  TxtVlCompra.Text = "0,00"
  LblValorBem2.Caption = TxtVlCompra.Text
  CboStatus.ListIndex = 0
  TxtGarantia.Text = ""
  MskPcr.PromptInclude = False
  MskPcr.Text = ""
  MskPcr.PromptInclude = True
  MskPcr_LostFocus
  CboPcr.Text = ""
  CmdGravar.Enabled = True
  MskCategoria.PromptInclude = False
  MskCategoria.Text = ""
  MskCategoria.PromptInclude = True
  MskCategoria_LostFocus
  TabPatrimonio.TabEnabled(1) = False
  ChkDepreciacao.Value = Unchecked
  ChkErgonomico.Value = Unchecked
  DtpCompra.Value = Date
  DtpCadastro.Value = Date
  TxtObservacao.Text = ""
  TxtValDepreciado.Text = ""
  TxtMeses.Text = ""
  TxtMesJA.Text = ""
  LblValorBem1.Caption = ""
  LblValorBem2.Caption = ""
  
End Sub

Private Sub CmdProcurar_Click()
    On Error GoTo TrataErro
    
    DlgAbrirFigura.DialogTitle = "Procurar arquivo em PDF"
    DlgAbrirFigura.InitDir = Rep_Documents()
    DlgAbrirFigura.Filter = "Arquivo PDF(*.pdf)|*.pdf"

    DlgAbrirFigura.Flags = cdlOFNFileMustExist + cdlOFNHideReadOnly + cdlOFNLongNames + cdlOFNExplorer
    DlgAbrirFigura.CancelError = False
    DlgAbrirFigura.ShowOpen
    
    If DlgAbrirFigura.FileName <> "" Then
        TxtAnexo.Caption = DlgAbrirFigura.FileName
    Else
        TxtAnexo.Caption = ""
    End If
    
    Exit Sub
    
TrataErro:
    If Err Then
        MsgBox "Arquivo inválido !!", vbCritical, "ATENÇÃO"
    End If
End Sub

Private Sub CmdVisualizar_Click()
    On Error GoTo TrataErro
    
    Dim XLO_RS As ADODB.Recordset
    Dim XLO_MSSTREAM As ADODB.Stream
    
    SubQOpenRecordset XLO_RS, "SELECT patr_im_Anexo FROM Patrimonios WHERE patr_cd_patrimonio = '" & Trim(TxtCodigo.Text) & "' AND empr_cd_empresa = " & PCodEmpresa, Estatico
    
    If Not XLO_RS.EOF And Not IsNull(XLO_RS!patr_im_Anexo) Then
        
        DlgAbrirFigura.DialogTitle = "Salvar anexo em PDF"
        DlgAbrirFigura.InitDir = Rep_Documents()
        DlgAbrirFigura.Filter = "Arquivo PDF(*.pdf)|*.pdf"
        
         DlgAbrirFigura.Flags = cdlOFNFileMustExist + cdlOFNHideReadOnly + cdlOFNLongNames + cdlOFNExplorer
        DlgAbrirFigura.CancelError = True
        'DlgAbrirFigura.ShowSave
        'DlgAbrirFigura.FileName = "C:\Users\vinicius.nobre\Desktop\NotaFiscal.pdf"
        DlgAbrirFigura.FileName = App.Path & "\NotaFiscal_" & Trim(Str(Format(DateTime.Now, "ddmmyyyy"))) & ".pdf"
    
        If DlgAbrirFigura.FileName <> "" Then
        
            Set XLO_MSSTREAM = New ADODB.Stream
            XLO_MSSTREAM.Type = adTypeBinary
            XLO_MSSTREAM.Open
            XLO_MSSTREAM.Write XLO_RS.Fields("patr_im_Anexo").Value
            XLO_MSSTREAM.SaveToFile DlgAbrirFigura.FileName, adSaveCreateOverWrite

            'If MsgBox("Arquivo salvo com sucesso em: " & DlgAbrirFigura.FileName & vbCrLf & "Abrir o arquivo?", vbYesNo + vbQuestion, "Pergunta") = vbYes Then
               ' AbreArquivo DlgAbrirFigura.FileName
               
               With FrmVisPDF.AcroPDF1
               
                .ToolTipText = "Nota Fiscal"
                .src = DlgAbrirFigura.FileName
        
                End With
                
                FrmVisPDF.Top = True
                FrmVisPDF.Show 1
                Kill DlgAbrirFigura.FileName
                
           ' End If
        End If
    Else
       MsgBox "Não há arquivo anexado a esse registro.", vbInformation, "Informação"
    End If
    
    DlgAbrirFigura.FileName = ""
    
    Exit Sub
TrataErro:
    MsgBox "Erro. Entre em contato com suporte", vbCritical, "Erro"
End Sub

Private Sub DtpCompra_LostFocus()
Dim XLO_RSPATRIMONIO        As New ADODB.Recordset

XGT_SQL = "SELECT * FROM Patrimonios WHERE patr_cd_patrimonio = '" & Chave & "' AND empr_cd_empresa = '" & PCodEmpresa & "'"
SubQOpenRecordset XLO_RSPATRIMONIO, XGT_SQL, Estatico

If XInserir <> "I" Then
            If Not (XLO_RSPATRIMONIO.EOF) Then
            
                    If Not (IsNull(XLO_RSPATRIMONIO!patr_dt_compra)) Then
                        If XLO_RSPATRIMONIO!patr_dt_compra <> DtpCompra.Value Then
                            If IsDate(DtpCompra.Value) Then
                                If funMesFechado(CVDate(Format(DtpCompra, "MM/yyyy"))) <> "A" Then
                                    XGT_SQL = "A Data da Compra do Patrimônio não pode ser alterada, pois o mês de compra está fechado. " _
                                    + Chr(13) + "Entre em contato com a Contabilidade."
                                    MsgBox XGT_SQL, vbCritical, "ATENÇÃO"
                                    
                                    TabPatrimonio.TabEnabled(1) = False
                                Else
                                    TabPatrimonio.TabEnabled(1) = True
                                End If
                            End If
                        Else
                            TabPatrimonio.TabEnabled(1) = True
                        End If
                    Else
                        If IsDate(DtpCompra.Value) Then
                            If funMesFechado(CVDate(Format(DtpCompra, "MM/yyyy"))) <> "A" Then
                                XGT_SQL = "O mês da Data da Compra do Patrimônio está fechado. " _
                                + Chr(13) + "Entre em contato com a Contabilidade."
                                MsgBox XGT_SQL, vbCritical, "ATENÇÃO"
                                
                                TabPatrimonio.TabEnabled(1) = True
                                Exit Sub
                            Else
                                TabPatrimonio.TabEnabled(1) = True
                            End If
                        End If
                    End If
                    XLO_RSPATRIMONIO.Close
            Else
                    If IsDate(DtpCompra.Value) Then
                        If funMesFechado(CVDate(Format(DtpCompra, "MM/yyyy"))) <> "A" Then
                            XGT_SQL = "A Data da Compra do Patrimônio não pode ser alterada, pois o mês de compra está fechado. " _
                            + Chr(13) + "Entre em contato com a Contabilidade."
                            MsgBox XGT_SQL, vbCritical, "ATENÇÃO"
                            
                            TabPatrimonio.TabEnabled(1) = False
                        Else
                            TabPatrimonio.TabEnabled(1) = True
                        End If
                    End If
            End If
Else
            If funMesFechado(CVDate(Format(DtpCompra, "MM/yyyy"))) <> "A" Then
                XGT_SQL = "A Data da Compra do Patrimônio não pode ser incluída, pois o mês de compra está fechado. " _
                + Chr(13) + "Entre em contato com a Contabilidade."
                MsgBox XGT_SQL, vbCritical, "ATENÇÃO"
                TabPatrimonio.TabEnabled(1) = False
                Exit Sub
            End If
End If
End Sub

Private Sub Form_Load()
  XLI_QTDINSERIDOS = 0
  
  subConectarControleDadosNV datCategoria, "SELECT * FROM ConsPATComboCategoria WHERE empr_cd_empresa = " & PCodEmpresa & "AND capa_tx_tipo='A' ORDER BY capa_tx_Descricao", Estatico
  subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcomboAtivoInativo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY cere_cd_estruturado", Estatico
  
  subConectarControleDadosNV Datfornecedor, _
    "SELECT focl_cd_forncli, focl_tx_classe, focl_tx_razaoSocial, focl_tx_fantasia, " & _
    "LEFT(focl_tx_razaoSocial + SPACE(45), 45) + ' - ' + focl_tx_CgcCpf AS DESC_FORNCLIENTE " & _
    "FROM FornClientes WHERE focl_tx_classe = 'F' ORDER BY focl_tx_razaoSocial", Estatico
  
  CboStatus.ListIndex = 0
  
  MskCategoria.PromptInclude = False
  MskCategoria.Mask = pCategoriaMascara
  MskCategoria.PromptInclude = True
  
  
  If XInserir = "A" Then
    Me.Caption = "Alteração de Patrimônio"
    TxtCodigo.Enabled = False
    Dim XLO_RSPATRIMONIO As New ADODB.Recordset
    Dim XLO_RSMOVIMENTACAO As New ADODB.Recordset
    
    
    XGT_SQL = "SELECT * FROM consPATGeral WHERE patr_cd_patrimonio = '" & Chave & "' AND empr_cd_empresa = " & PCodEmpresa
    SubQOpenRecordset XLO_RSPATRIMONIO, XGT_SQL, Estatico
    
    XGT_SQL = "SELECT * FROM patrMovimentacao WHERE patr_cd_patrimonio = '" & Chave & "' AND empr_cd_empresa = " & PCodEmpresa
    SubQOpenRecordset XLO_RSMOVIMENTACAO, XGT_SQL, Estatico
    If XLO_RSMOVIMENTACAO.EOF = False Then
      MskPcr.Enabled = False
      CboPcr.Enabled = False
      CmdLimparPcr.Enabled = False
    End If
    XLO_RSMOVIMENTACAO.Close
    Set XLO_RSMOVIMENTACAO = Nothing
    
    TxtCodigo = FunNuloVal(XLO_RSPATRIMONIO.Fields("patr_cd_patrimonio"))
    DtpCadastro.Value = XLO_RSPATRIMONIO.Fields("patr_dt_cadastro")
    TxtGarantia = FunNuloVal(XLO_RSPATRIMONIO.Fields("patr_nr_garantia"))
    TxtEspecificacao = XLO_RSPATRIMONIO.Fields("patr_tx_especificacao")
    If Not IsNull(XLO_RSPATRIMONIO.Fields("patr_tx_NumSerie")) Then
        TxtCPatrimonio = FunNuloVal(XLO_RSPATRIMONIO.Fields("patr_tx_NumSerie"))
    End If
   'Daniel Coelho 27/07/2011
    If Not IsNull(XLO_RSPATRIMONIO.Fields("patr_tx_observacao")) Then
        TxtObservacao = XLO_RSPATRIMONIO.Fields("patr_tx_observacao")
    End If
    CboStatus.ListIndex = XLO_RSPATRIMONIO.Fields("patr_tx_status") - 1
    CboStatus_LostFocus
    If Not IsNull(XLO_RSPATRIMONIO.Fields("patr_dt_compra")) Then
      DtpCompra.Value = XLO_RSPATRIMONIO.Fields("patr_dt_compra")
    End If
    If Not IsNull(XLO_RSPATRIMONIO.Fields("capa_cd_estruturado")) Then
      MskCategoria.PromptInclude = False
      MskCategoria.Text = XLO_RSPATRIMONIO.Fields("capa_cd_estruturado")
      MskCategoria.PromptInclude = True
      CboCategoria.BoundText = XLO_RSPATRIMONIO.Fields("capa_cd_estruturado")
    End If

    If Not IsNull(XLO_RSPATRIMONIO.Fields("focl_tx_fantasia")) Then
      CboFornecedor.BoundText = XLO_RSPATRIMONIO.Fields("focl_cd_fornCli")
    End If
    
    If Not IsNull(XLO_RSPATRIMONIO.Fields("cere_cd_pcr")) Then
      MskPcr.Text = XLO_RSPATRIMONIO.Fields("cere_cd_estruturado")
      MskPcr_LostFocus
    End If
    
    If XLO_RSPATRIMONIO.Fields("patr_tx_deprecia") = "S" Then
        ChkDepreciacao.Value = 1
    End If
    
    If XLO_RSPATRIMONIO.Fields("patr_tx_ergonomico") = "S" Then
        ChkErgonomico.Value = 1
    End If
    
    If Not IsNull(XLO_RSPATRIMONIO.Fields("patr_tx_NotaFiscal")) Then
        TxtNotaFiscal.Text = XLO_RSPATRIMONIO.Fields("patr_tx_NotaFiscal")
    End If
    
    TxtVlCompra.Text = Format(XLO_RSPATRIMONIO.Fields("patr_vl_compra"), "standard")
    LblValorBem2.Caption = TxtVlCompra.Text
    
    If FunNulo(XLO_RSPATRIMONIO.Fields("patr_tx_Taxa_Ou_Mensal").Value) = "1" Then
        XFI_TAXA_OU_MENSAL = True
    Else
        XFI_TAXA_OU_MENSAL = False
    End If
    
    'Linhas de código inseridas em 08/09/08 - Patrícia
    If XFI_TAXA_OU_MENSAL = True Then
           optTaxa.Value = True
           TxtMeses.Text = XLO_RSPATRIMONIO.Fields("patr_pt_TaxaDep")
           LblMeses.Caption = "Taxa para Depreciação:"
           TxtMesJA.Text = FunNuloVal(XLO_RSPATRIMONIO.Fields("patr_pt_PercentDepr")) 'inserido em 09/09/08 - Patrícia - Alerado em 15/09/08 - Patrícia
           LblMesJa = "Percentual já depreciado:"
    Else
           optNumeroMeses.Value = True
           TxtMeses.Text = XLO_RSPATRIMONIO.Fields("patr_nr_mesesdep")
           LblMeses.Caption = "Nº de Meses para Depreciação:"
           TxtMesJA.Text = FunNulo(XLO_RSPATRIMONIO.Fields("patr_nr_qtdmeses"))
    End If
    
    TxtValDepreciado.Text = Format(XLO_RSPATRIMONIO.Fields("patr_vl_valdepreciado"), "standard")
    
    If XLO_RSPATRIMONIO!patr_tx_deprecia = "S" Then
       ' TxtVlCompra.Text >= 326.61 then
        TabPatrimonio.TabEnabled(1) = True
    Else
        TabPatrimonio.TabEnabled(1) = False
    End If
    
    If Not IsNull(XLO_RSPATRIMONIO.Fields("patr_dt_VendaDescarte").Value) Then
        DtpVendaDescarte.Value = XLO_RSPATRIMONIO.Fields("patr_dt_VendaDescarte")
    End If

    
  Else
    MskPcr.Mask = pPCRmascara
    DtpCadastro.Value = Date
    DtpCompra.Value = Date
    TabPatrimonio.TabEnabled(1) = False
  End If
  
  XGT_SQL = "SELECT * FROM ConsPATDepreciacaoPatrimonio where patr_cd_Patrimonio= '" & Chave & "' AND empr_cd_empresa = " & PCodEmpresa & " ORDER BY MesAno" ' Verifica se existem registros de depreciação para o patrimônio
  subConectarControleDadosNV DatDepreciacao, XGT_SQL, Estatico
  If DatDepreciacao.Recordset.RecordCount = 0 Then ' Se não existem depreciações para o patrimônio, executa as linhas de código seguintes. - Inserido em 05-09/08 - Patrícia
        CmdExcluiDepreciacao.Visible = False
  End If
  If Not DatDepreciacao.Recordset.EOF Then
    DatDepreciacao.Recordset.MoveFirst
  End If
  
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

Private Sub CmdSairLib_Click()
    
    Unload Me
    
End Sub

Private Sub optNumeroMeses_Click()
    XFI_TAXA_OU_MENSAL = False
    'TxtMeses.Text = XLO_RSPATRIMONIO.Fields("patr_nr_mesesdep")
    LblMeses.Caption = "Nº de Meses para Depreciação:"
    'TxtMesJA.Text = FunNulo(XLO_RSPATRIMONIO.Fields("patr_nr_qtdmeses"))
     LblMesJa = "Nº de Meses já Depreciados:"
End Sub

Private Sub optTaxa_Click()
    XFI_TAXA_OU_MENSAL = True
    'TxtMeses.Text = XLO_RSPATRIMONIO.Fields("patr_pt_TaxaDep")
    LblMeses.Caption = "Taxa para Depreciação:"
    'TxtMesJA.Text = FunNulo(XLO_RSPATRIMONIO.Fields("patr_pt_PercentDepr")) 'inserido em 09/09/08 - Patrícia - Alerado em 15/09/08 - Patrícia
    'txtTaxaDepreciacao.Text = funNull(XLO_RSPATRIMONIO.Fields("patr_pt_TaxaDep"))
    LblMesJa = "Percentual já depreciado:"

End Sub

Private Sub TabPatrimonio_GotFocus()
  If DatDepreciacao.Recordset.RecordCount = 0 Then 'Inserido em 05/09/08 - Patrícia
    CmdExcluiDepreciacao.Visible = False
  End If
End Sub

Private Sub TxtCodigo_LostFocus()
  
  Dim XLO_RSPATRIMONIO As New ADODB.Recordset
  
  XGT_SQL = "SELECT * FROM Patrimonios WHERE patr_cd_patrimonio = '" & TxtCodigo & "'"
  SubQOpenRecordset XLO_RSPATRIMONIO, XGT_SQL, Estatico
  
  If Not XLO_RSPATRIMONIO.EOF Then
'    CmdPreventiva.Enabled = True
    'caso exista o codigo mudar a tela para alteracao?
  Else
'    CmdPreventiva.Enabled = False
  End If
  
  XLO_RSPATRIMONIO.Close
  Set XLO_RSPATRIMONIO = Nothing
  
End Sub

Private Sub TxtGarantia_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = 46 Then KeyAscii = 44
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
    
End Sub

Private Sub TxtMeses_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = 46 Then KeyAscii = 44
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
    
End Sub

Private Sub TxtMesJA_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = 46 Then KeyAscii = 44
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
    
End Sub

Private Sub TxtValDepreciado_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = 46 Then KeyAscii = 44
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
    
End Sub

Private Sub TxtVlCompra_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = 46 Then KeyAscii = 44
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If

End Sub

Private Sub TxtNotaFiscal_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = 46 Then KeyAscii = 44
    If Len(TxtNotaFiscal.Text) = 15 Then KeyAscii = 0
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
    
End Sub

Private Sub TxtVlCompra_LostFocus()
    
    If IsNumeric(TxtVlCompra.Text) Then
        TxtVlCompra.Text = Format$(TxtVlCompra.Text, "##,##0.00")
    Else
        TxtVlCompra.Text = "0,00"
    End If
    
    If TxtVlCompra.Text >= 326.61 Then
        TabPatrimonio.TabEnabled(1) = True
    Else
        TabPatrimonio.TabEnabled(1) = False
    End If
    
    LblValorBem2.Caption = TxtVlCompra.Text

End Sub

Private Sub LimparCampos()
  
  TxtCodigo.Text = ""
  TxtEspecificacao.Text = ""
  
  TxtCPatrimonio.Text = ""
  
  TxtGarantia.Text = ""
  TxtVlCompra.Text = ""
  LblValorBem2.Caption = TxtVlCompra.Text
  MskPcr.Text = ""
  MskPcr_LostFocus
  CboCategoria.Text = ""
  
End Sub

Public Function Rep_Documents() As String
    Dim lRet As Long, IDL As ITEMIDLIST, sPath As String
    lRet = SHGetSpecialFolderLocation(100&, CSIDL_PERSONAL, IDL)
    If lRet = 0 Then
        sPath = String$(512, Chr$(0))
        lRet = SHGetPathFromIDList(ByVal IDL.mkid.cb, ByVal sPath)
        Rep_Documents = Left$(sPath, InStr(sPath, Chr$(0)) - 1)
    Else
        Rep_Documents = vbNullString
    End If
End Function

Function StartDoc(DocName As String) As Long
    Dim Scr_hDC As Long
    Scr_hDC = GetDesktopWindow()
    StartDoc = ShellExecute(Scr_hDC, "Open", DocName, _
    "", "C:\", SW_SHOWNORMAL)
End Function

Private Sub AbreArquivo(arquivo As String)

  Dim r As Long, msg As String
  r = StartDoc(arquivo)
  If r <= 32 Then
      'There was an error
      Select Case r
          Case SE_ERR_FNF
              msg = "File not found"
          Case SE_ERR_PNF
              msg = "Path not found"
          Case SE_ERR_ACCESSDENIED
              msg = "Access denied"
          Case SE_ERR_OOM
              msg = "Out of memory"
          Case SE_ERR_DLLNOTFOUND
              msg = "DLL not found"
          Case SE_ERR_SHARE
              msg = "A sharing violation occurred"
          Case SE_ERR_ASSOCINCOMPLETE
              msg = "Incomplete or invalid file association"
          Case SE_ERR_DDETIMEOUT
              msg = "DDE Time out"
          Case SE_ERR_DDEFAIL
              msg = "DDE transaction failed"
          Case SE_ERR_DDEBUSY
              msg = "DDE busy"
          Case SE_ERR_NOASSOC
              msg = "No association for file extension"
          Case ERROR_BAD_FORMAT
              msg = "Invalid EXE file or error in EXE image"
          Case Else
              msg = "Unknown error"
      End Select
      MsgBox msg
  End If
          
End Sub



