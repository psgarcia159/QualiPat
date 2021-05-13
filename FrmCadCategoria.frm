VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form FrmCadCategoria 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastro de Categorias"
   ClientHeight    =   7185
   ClientLeft      =   690
   ClientTop       =   2685
   ClientWidth     =   8220
   Icon            =   "FrmCadCategoria.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7185
   ScaleWidth      =   8220
   StartUpPosition =   2  'CenterScreen
   Begin MSAdodcLib.Adodc DatContaReceitaConvenio 
      Height          =   330
      Left            =   3360
      Top             =   4200
      Visible         =   0   'False
      Width           =   3345
      _ExtentX        =   5900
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
      Caption         =   "DatContaReceitaConvenio"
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
   Begin MSAdodcLib.Adodc DatContaReceitaDiferida 
      Height          =   330
      Left            =   3360
      Top             =   3840
      Visible         =   0   'False
      Width           =   3345
      _ExtentX        =   5900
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
      Caption         =   "DatContaReceitaDiferida"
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
   Begin VB.Frame Frame4 
      Caption         =   "Reconhecimento da Receita de Equipamentos Adquiridos com Recurso de Convênio"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1215
      Left            =   60
      TabIndex        =   38
      Top             =   5400
      Width           =   8085
      Begin MSMask.MaskEdBox MskContaReceitaDiferida 
         Height          =   300
         Left            =   1875
         TabIndex        =   39
         Top             =   300
         Width           =   840
         _ExtentX        =   1482
         _ExtentY        =   529
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   7
         PromptChar      =   "_"
      End
      Begin Threed.SSCommand CmdLimparContaReceitaDiferida 
         Height          =   330
         Left            =   7560
         TabIndex        =   40
         Top             =   280
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   582
         _StockProps     =   78
         ForeColor       =   -2147483633
         MouseIcon       =   "FrmCadCategoria.frx":000C
         Picture         =   "FrmCadCategoria.frx":045E
      End
      Begin MSDataListLib.DataCombo CboContaReceitaDiferida 
         Bindings        =   "FrmCadCategoria.frx":0570
         Height          =   315
         Left            =   2760
         TabIndex        =   41
         Top             =   300
         Width           =   4770
         _ExtentX        =   8414
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "plco_cd_codreduzido"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSMask.MaskEdBox MskContaReceitaConvenio 
         Height          =   300
         Left            =   1875
         TabIndex        =   42
         Top             =   720
         Width           =   840
         _ExtentX        =   1482
         _ExtentY        =   529
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   7
         PromptChar      =   "_"
      End
      Begin Threed.SSCommand CmdLimparContaReceitaConvenio 
         Height          =   330
         Left            =   7560
         TabIndex        =   43
         Top             =   690
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   582
         _StockProps     =   78
         ForeColor       =   -2147483633
         MouseIcon       =   "FrmCadCategoria.frx":0596
         Picture         =   "FrmCadCategoria.frx":09E8
      End
      Begin MSDataListLib.DataCombo CboContaReceitaConvenio 
         Bindings        =   "FrmCadCategoria.frx":0AFA
         Height          =   315
         Left            =   2760
         TabIndex        =   44
         Top             =   720
         Width           =   4770
         _ExtentX        =   8414
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "plco_cd_codreduzido"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         Caption         =   "C. Rec. Convênio:"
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
         Left            =   170
         TabIndex        =   46
         Top             =   705
         Width           =   1635
      End
      Begin VB.Label Label3 
         Caption         =   "C. Receita Diferida:"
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
         TabIndex        =   45
         Top             =   300
         Width           =   1815
      End
   End
   Begin VB.CheckBox ChkMaterialControlado 
      Caption         =   "Material Controlado?"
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
      TabIndex        =   37
      Top             =   6720
      Width           =   2100
   End
   Begin MSAdodcLib.Adodc DatContaGanhoCapital 
      Height          =   330
      Left            =   3480
      Top             =   3480
      Visible         =   0   'False
      Width           =   2385
      _ExtentX        =   4207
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
      Caption         =   "DatContaGanhoCapital"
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
   Begin MSAdodcLib.Adodc DatContaPerdaCapital 
      Height          =   330
      Left            =   3600
      Top             =   3120
      Visible         =   0   'False
      Width           =   2385
      _ExtentX        =   4207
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
      Caption         =   "DatContaPerdaCapital"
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
   Begin VB.Frame Frame2 
      Caption         =   "Informações para Baixa, Descarte e Venda"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1215
      Left            =   60
      TabIndex        =   28
      Top             =   4080
      Width           =   8085
      Begin MSMask.MaskEdBox MskContaPerdaCapital 
         Height          =   300
         Left            =   1875
         TabIndex        =   29
         Top             =   300
         Width           =   840
         _ExtentX        =   1482
         _ExtentY        =   529
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   7
         PromptChar      =   "_"
      End
      Begin Threed.SSCommand CmdLimparContaPerdaCapital 
         Height          =   330
         Left            =   7560
         TabIndex        =   30
         Top             =   280
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   582
         _StockProps     =   78
         ForeColor       =   -2147483633
         MouseIcon       =   "FrmCadCategoria.frx":0B20
         Picture         =   "FrmCadCategoria.frx":0F72
      End
      Begin MSDataListLib.DataCombo CboContaPerdaCapital 
         Bindings        =   "FrmCadCategoria.frx":1084
         Height          =   315
         Left            =   2760
         TabIndex        =   31
         Top             =   300
         Width           =   4770
         _ExtentX        =   8414
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "plco_cd_codreduzido"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSMask.MaskEdBox MskContaGanhoCapital 
         Height          =   300
         Left            =   1875
         TabIndex        =   32
         Top             =   700
         Width           =   840
         _ExtentX        =   1482
         _ExtentY        =   529
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   7
         PromptChar      =   "_"
      End
      Begin Threed.SSCommand CmdLimparContaGanhoCapital 
         Height          =   330
         Left            =   7560
         TabIndex        =   33
         Top             =   690
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   582
         _StockProps     =   78
         ForeColor       =   -2147483633
         MouseIcon       =   "FrmCadCategoria.frx":10A7
         Picture         =   "FrmCadCategoria.frx":14F9
      End
      Begin MSDataListLib.DataCombo CboContaGanhoCapital 
         Bindings        =   "FrmCadCategoria.frx":160B
         Height          =   315
         Left            =   2760
         TabIndex        =   34
         Top             =   700
         Width           =   4770
         _ExtentX        =   8414
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "plco_cd_codreduzido"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label Label2 
         Caption         =   "C. Perda de Capital:"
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
         TabIndex        =   36
         Top             =   300
         Width           =   1935
      End
      Begin VB.Label Label1 
         Caption         =   "C. Ganho de Capital:"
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
         Left            =   75
         TabIndex        =   35
         Top             =   705
         Width           =   1890
      End
   End
   Begin VB.Frame FraDepreciacao 
      Caption         =   "Informações para Depreciação:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2340
      Left            =   60
      TabIndex        =   21
      Top             =   1635
      Width           =   8085
      Begin VB.TextBox TxtTaxa 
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
         Left            =   1875
         MaxLength       =   60
         TabIndex        =   11
         Text            =   "0"
         Top             =   1875
         Width           =   870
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
         Left            =   1875
         MaxLength       =   60
         TabIndex        =   10
         Text            =   "0"
         Top             =   1485
         Width           =   870
      End
      Begin MSAdodcLib.Adodc DatConta 
         Height          =   330
         Left            =   3975
         Top             =   405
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
         Height          =   300
         Left            =   1875
         TabIndex        =   4
         Top             =   315
         Width           =   840
         _ExtentX        =   1482
         _ExtentY        =   529
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   7
         PromptChar      =   "_"
      End
      Begin Threed.SSCommand CmdLimparplanoContas 
         Height          =   330
         Left            =   7560
         TabIndex        =   12
         Top             =   300
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   582
         _StockProps     =   78
         ForeColor       =   -2147483633
         MouseIcon       =   "FrmCadCategoria.frx":162E
         Picture         =   "FrmCadCategoria.frx":1A80
      End
      Begin MSDataListLib.DataCombo CboPlanoContas 
         Bindings        =   "FrmCadCategoria.frx":1B92
         Height          =   315
         Left            =   2760
         TabIndex        =   5
         Top             =   315
         Width           =   4770
         _ExtentX        =   8414
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "plco_cd_codreduzido"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSAdodcLib.Adodc DatContaAtivo 
         Height          =   330
         Left            =   3645
         Top             =   780
         Visible         =   0   'False
         Width           =   2385
         _ExtentX        =   4207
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
         Caption         =   "DatContaAtivo"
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
      Begin MSMask.MaskEdBox MskContaAtivo 
         Height          =   300
         Left            =   1875
         TabIndex        =   6
         Top             =   705
         Width           =   840
         _ExtentX        =   1482
         _ExtentY        =   529
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   7
         PromptChar      =   "_"
      End
      Begin Threed.SSCommand CmdLimpaContaAtivo 
         Height          =   330
         Left            =   7560
         TabIndex        =   13
         Top             =   675
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   582
         _StockProps     =   78
         ForeColor       =   -2147483633
         MouseIcon       =   "FrmCadCategoria.frx":1BA9
         Picture         =   "FrmCadCategoria.frx":1FFB
      End
      Begin MSDataListLib.DataCombo CboContaAtivo 
         Bindings        =   "FrmCadCategoria.frx":210D
         Height          =   315
         Left            =   2760
         TabIndex        =   7
         Top             =   705
         Width           =   4770
         _ExtentX        =   8414
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "plco_cd_codreduzido"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSAdodcLib.Adodc DatContaInvestimento 
         Height          =   330
         Left            =   3615
         Top             =   1185
         Visible         =   0   'False
         Width           =   2385
         _ExtentX        =   4207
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
         Caption         =   "DatContaInvestimento"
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
      Begin MSMask.MaskEdBox MskContaInvestimento 
         Height          =   300
         Left            =   1875
         TabIndex        =   8
         Top             =   1095
         Width           =   840
         _ExtentX        =   1482
         _ExtentY        =   529
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   7
         PromptChar      =   "_"
      End
      Begin Threed.SSCommand CmdLimpaContaInvestimento 
         Height          =   330
         Left            =   7560
         TabIndex        =   25
         Top             =   1080
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   582
         _StockProps     =   78
         ForeColor       =   -2147483633
         MouseIcon       =   "FrmCadCategoria.frx":2129
         Picture         =   "FrmCadCategoria.frx":257B
      End
      Begin MSDataListLib.DataCombo CboContaInvestimento 
         Bindings        =   "FrmCadCategoria.frx":268D
         Height          =   315
         Left            =   2760
         TabIndex        =   9
         Top             =   1095
         Width           =   4770
         _ExtentX        =   8414
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "plco_cd_codreduzido"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label LblTaxa 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Taxa (%):"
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
         Left            =   690
         TabIndex        =   27
         Top             =   1905
         Width           =   1170
      End
      Begin VB.Label LblContaInvestimento 
         Alignment       =   1  'Right Justify
         Caption         =   "Conta Aquisição :"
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
         TabIndex        =   26
         Top             =   1140
         Width           =   1650
      End
      Begin VB.Label LblMeses 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Nº de Meses:"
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
         Left            =   690
         TabIndex        =   24
         Top             =   1515
         Width           =   1170
      End
      Begin VB.Label LblContaAtivo 
         Alignment       =   1  'Right Justify
         Caption         =   "Conta Redutora :"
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
         Left            =   315
         TabIndex        =   23
         Top             =   735
         Width           =   1530
      End
      Begin VB.Label LblConta 
         Alignment       =   1  'Right Justify
         Caption         =   "Conta Despesa :"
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
         Left            =   390
         TabIndex        =   22
         Top             =   360
         Width           =   1455
      End
   End
   Begin VB.Frame Frame3 
      Height          =   1590
      Left            =   60
      TabIndex        =   16
      Top             =   0
      Width           =   8085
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
         Left            =   1800
         MaxLength       =   60
         MultiLine       =   -1  'True
         TabIndex        =   3
         Top             =   900
         Width           =   6120
      End
      Begin VB.Frame Frame1 
         Caption         =   "Tipo :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   585
         Left            =   5160
         TabIndex        =   17
         Top             =   180
         Width           =   2760
         Begin VB.OptionButton OptSintetico 
            Caption         =   "Sintético"
            Height          =   210
            Left            =   1605
            TabIndex        =   2
            Top             =   240
            Width           =   1020
         End
         Begin VB.OptionButton OptAnalitico 
            Caption         =   "Analítico"
            Height          =   255
            Left            =   345
            TabIndex        =   1
            Top             =   225
            Value           =   -1  'True
            Width           =   1260
         End
      End
      Begin MSMask.MaskEdBox MskCategoria 
         Height          =   315
         Left            =   1800
         TabIndex        =   0
         Top             =   375
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   12
         Mask            =   "999.99.99.99"
         PromptChar      =   " "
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
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   360
         TabIndex        =   20
         Top             =   945
         Width           =   1305
      End
      Begin VB.Label LblCodigoEstruturado 
         Alignment       =   1  'Right Justify
         Caption         =   "Código Estruturado:"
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
         TabIndex        =   19
         Top             =   420
         Width           =   1695
      End
      Begin VB.Label LblExemplo 
         Caption         =   "(Ex.: 01.02.023)"
         ForeColor       =   &H000000C0&
         Height          =   255
         Left            =   3360
         TabIndex        =   18
         Top             =   420
         Width           =   1650
      End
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
      Left            =   5640
      TabIndex        =   14
      Top             =   6720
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
      Left            =   6960
      TabIndex        =   15
      Top             =   6720
      Width           =   1170
   End
End
Attribute VB_Name = "FrmCadCategoria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private XLI_QTDINSERIDOS As Integer 'Registra quantos registros foram inseridos

Property Get QuantidadeInserida()

  QuantidadeInserida = XLI_QTDINSERIDOS

End Property

Private Sub CboContaAtivo_Change()
  If CboContaAtivo.Text <> "" Then
    DatContaAtivo.Recordset.bookmark = CboContaAtivo.SelectedItem
    If DatContaAtivo.Recordset.Fields("plco_tx_tipo") <> "A" Then
      MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Conta Ativo de uma Categoria.", vbCritical + vbOKOnly, "ATENÇÃO"
      CboContaAtivo.BoundText = MskContaAtivo.Text
      CboContaAtivo.SetFocus
      Exit Sub
    End If
    MskContaAtivo.Text = CboContaAtivo.BoundText
  End If
End Sub

Private Sub CboContaGanhoCapital_Change()
  If CboContaGanhoCapital.Text <> "" Then
    DatContaGanhoCapital.Recordset.bookmark = CboContaGanhoCapital.SelectedItem
    If DatContaGanhoCapital.Recordset.Fields("plco_tx_tipo") <> "A" Then
      MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
      CboContaGanhoCapital.BoundText = MskContaGanhoCapital.Text
      CboContaGanhoCapital.SetFocus
      Exit Sub
    End If
    MskContaGanhoCapital.Text = CboContaGanhoCapital.BoundText
  End If
End Sub

Private Sub CboContaInvestimento_Change()
  If CboContaInvestimento.Text <> "" Then
    DatContaInvestimento.Recordset.bookmark = CboContaInvestimento.SelectedItem
    If DatContaInvestimento.Recordset.Fields("plco_tx_tipo") <> "A" Then
      MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Conta Investimento de uma Categoria.", vbCritical + vbOKOnly, "ATENÇÃO"
      CboContaInvestimento.BoundText = MskContaInvestimento.Text
      CboContaInvestimento.SetFocus
      Exit Sub
    End If
    MskContaInvestimento.Text = CboContaInvestimento.BoundText
  End If
End Sub


Private Sub CboContaPerdaCapital_Change()
  If CboContaPerdaCapital.Text <> "" Then
    DatContaPerdaCapital.Recordset.bookmark = CboContaPerdaCapital.SelectedItem
    If DatContaGanhoCapital.Recordset.Fields("plco_tx_tipo") <> "A" Then
      MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
      CboContaPerdaCapital.BoundText = MskContaPerdaCapital.Text
      CboContaPerdaCapital.SetFocus
      Exit Sub
    End If
    MskContaPerdaCapital.Text = CboContaPerdaCapital.BoundText
  End If
End Sub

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

Private Sub CboContaReceitaDiferida_Change()
  If CboContaReceitaDiferida.Text <> "" Then
    DatContaReceitaDiferida.Recordset.bookmark = CboContaReceitaDiferida.SelectedItem
    If DatContaReceitaDiferida.Recordset.Fields("plco_tx_tipo") <> "A" Then
      MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
      CboContaReceitaDiferida.BoundText = MskContaReceitaDiferida.Text
      CboContaReceitaDiferida.SetFocus
      Exit Sub
    End If
    MskContaReceitaDiferida.Text = CboContaReceitaDiferida.BoundText
  End If

End Sub


Private Sub CboContaReceitaConvenio_Change()
  If CboContaReceitaConvenio.Text <> "" Then
    DatContaReceitaConvenio.Recordset.bookmark = CboContaReceitaConvenio.SelectedItem
    If DatContaReceitaConvenio.Recordset.Fields("plco_tx_tipo") <> "A" Then
      MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
      CboContaReceitaConvenio.BoundText = MskContaReceitaConvenio.Text
      CboContaReceitaConvenio.SetFocus
      Exit Sub
    End If
    MskContaReceitaConvenio.Text = CboContaReceitaConvenio.BoundText
  End If

End Sub

Private Function FunFormataMascaraComPonto(XLT_TEXTO As String, XLT_MASCARA As String) As String
    
  Dim XLI_CONT As Integer
  Dim XLT_NOVAMASCARA As String
  Dim XLT_TOKEN() As String
  
  XLT_TOKEN = Split(XLT_MASCARA, ".", , vbTextCompare)
  
  If UBound(XLT_TOKEN) > 0 Then
    For XLI_CONT = 0 To UBound(XLT_TOKEN) - 1
      XLT_NOVAMASCARA = XLT_NOVAMASCARA & XLT_TOKEN(XLI_CONT) & "\."
    Next
    XLT_NOVAMASCARA = XLT_NOVAMASCARA & XLT_TOKEN(XLI_CONT)
  End If
  
  XLT_NOVAMASCARA = Replace(XLT_NOVAMASCARA, "9", "0", 1, , vbTextCompare)
  
  FunFormataMascaraComPonto = XLT_NOVAMASCARA
  
End Function

Private Sub CmdGravar_Click()
    Dim XLO_RSCATEGORIA         As New ADODB.Recordset
    Dim XLO_EXISTE              As New ADODB.Recordset
    Dim XLI_ULTNIVEL            As String
    Dim XLT_NIVELSUPER          As String
    Dim XLT_CALCULODEP          As String
    Dim XLO_PATRIMONIO          As New ADODB.Recordset 'Declaração em 09/09/08 - Patrícia
    Dim XLO_RSLANCAMENTOS       As New ADODB.Recordset 'Declaração em 17/09/08 - Patrícia
    Dim XLI_NUM_LANCAMENTOS     As Integer 'Declaração em 17/09/08 - Patrícia
    Dim XLI_CATEGORIA           As Integer 'Declaração em 09/09/08 - Patrícia
    Dim XLI_TAXA_OU_MENSAL      As Integer 'Declaração em 18/09/08 - Patrícia
    On Error GoTo TrataErro
    
    XLI_CATEGORIA = 0
    
    XLT_CALCULODEP = funCalculoDepreciacao(Trim(TxtMeses.Text), Trim(TxtTaxa.Text)) ' Linha de código inserida em: 08/09/08 - Patrícia
    
    'Função para verificar preenchimento dos campos obrigatórios
    If FunObrigatorioMSK(MskCategoria, "O preenchimento do Código estruturado é Obrigatório") Then Exit Sub
    If FunObrigatorioTXT(TxtCategoria, "O preenchimento do campo Especificação é Obrigatório") Then Exit Sub

    If OptAnalitico = True And Len(Trim(MskCategoria.Text)) <> Len(pCategoriaMascara) Then
      MsgBox "O cadastro de uma categoria analítica não deve ocupar todos os níveis!", vbCritical, "ATENÇÃO"
      Exit Sub
    End If

    If OptSintetico.Value = True And Len(Trim(MskCategoria.Text)) = Len(pCategoriaMascara) Then
      MsgBox "O cadastro de uma categoria Sintétia não deve ocupar todos os níveis!", vbCritical, "ATENÇÃO"
      Exit Sub
    End If
      
    XLT_NIVELSUPER = FunVerificaContaAnt(MskCategoria.Text)
    If XLT_NIVELSUPER <> "" Then
        XGT_SQL = "SELECT * FROM CategoriaPatrimonio WHERE capa_cd_estruturado = '" & _
        XLT_NIVELSUPER & "'"
        SubQOpenRecordset XLO_EXISTE, XGT_SQL, Estatico
        If XLO_EXISTE.EOF Then
           MsgBox "O cadastro de uma Categoria de um nível acima é obrigatório.", vbCritical + vbOKOnly, "ATENÇÃO"
           MskCategoria.SetFocus
           XLO_EXISTE.Close
           Exit Sub
        End If
        XLO_EXISTE.Close
    End If
    
    If XInserir = "I" Then
      XGT_SQL = "SELECT * FROM categoriaPatrimonio WHERE capa_cd_Estruturado = '" & MskCategoria & "'"
      SubQOpenRecordset XLO_RSCATEGORIA, XGT_SQL, Estatico
      If Not XLO_RSCATEGORIA.EOF Then
        MsgBox "Código Estruturado existente", vbCritical, "Atenção"
        Exit Sub
      End If
     
      'Abre o banco de Dados para inserção
      XGT_SQL = "SELECT * FROM categoriaPatrimonio WHERE capa_cd_categoria = '-1'"
      SubQOpenRecordset XLO_RSCATEGORIA, XGT_SQL, Dinamico
      XLO_RSCATEGORIA.AddNew
    
    Else    'Alteração
      XGT_SQL = "SELECT * FROM categoriaPatrimonio WHERE capa_cd_categoria = " & Chave
      SubQOpenRecordset XLO_RSCATEGORIA, XGT_SQL, Dinamico
    End If
    
    'Cássio 27/03/2014
    'Conexao.BeginTrans
    
      XLO_RSCATEGORIA!capa_tx_descricao = FunNulo(TxtCategoria.Text)
      If OptAnalitico.Value = True Then
        XLO_RSCATEGORIA!capa_tx_tipo = "A"
      Else
        XLO_RSCATEGORIA!capa_tx_tipo = "S"
      End If
      XLI_ULTNIVEL = FunDefineUltimoNivel(MskCategoria.Text)
      XLO_RSCATEGORIA!capa_nr_Nivel = XLI_ULTNIVEL
      XLO_RSCATEGORIA!capa_cd_Estruturado = MskCategoria.Text
      XLO_RSCATEGORIA!capa_tx_MaterialControlado = IIf(ChkMaterialControlado.Value = 1, "S", "N")
      XLO_RSCATEGORIA.Update
      
      ' inserir na tabela de relacionamento
      Dim XLO_RSCAPAPLCO As New ADODB.Recordset
      If XInserir = "I" Then
        'Abre o banco de Dados para inserção
        XGT_SQL = "SELECT * FROM CategoriaPatrimonioPlanoContas WHERE capa_cd_categoria = '-1'"
        SubQOpenRecordset XLO_RSCAPAPLCO, XGT_SQL, Dinamico
        XLO_RSCAPAPLCO.AddNew
      Else    'Alteração
        XGT_SQL = "SELECT * FROM categoriaPatrimonioPlanoContas WHERE capa_cd_categoria = " & Chave & " AND empr_cd_empresa = " & PCodEmpresa
        SubQOpenRecordset XLO_RSCAPAPLCO, XGT_SQL, Dinamico
      End If
      
      XLO_RSCAPAPLCO!empr_cd_Empresa = PCodEmpresa
      XLO_RSCAPAPLCO!capa_cd_categoria = XLO_RSCATEGORIA!capa_cd_categoria
      If CboPlanoContas.Text <> "" Then
        XLO_RSCAPAPLCO!plco_cd_conta = DatConta.Recordset.Fields("plco_cd_conta")
      Else
        XLO_RSCAPAPLCO!plco_cd_conta = Null
      End If
      If CboContaAtivo.Text <> "" Then
        XLO_RSCAPAPLCO!plco_cd_contaAtivo = DatContaAtivo.Recordset.Fields("plco_cd_conta")
      Else
        XLO_RSCAPAPLCO!plco_cd_contaAtivo = Null
      End If
      If CboContaInvestimento.Text <> "" Then
        XLO_RSCAPAPLCO!plco_cd_ContaInvestimento = DatContaInvestimento.Recordset.Fields("plco_cd_conta")
      Else
        XLO_RSCAPAPLCO!plco_cd_ContaInvestimento = Null
      End If
      
      'Cássio Medeiros, 13/10/2014
      'Contas baixa, descarte e venda
      XLO_RSCAPAPLCO!plco_cd_ContaPerdaCapital = IIf(CboContaPerdaCapital.Text <> "", DatContaPerdaCapital.Recordset.Fields("plco_cd_conta"), Null)
      XLO_RSCAPAPLCO!plco_cd_ContaGanhoCapital = IIf(CboContaGanhoCapital.Text <> "", DatContaGanhoCapital.Recordset.Fields("plco_cd_conta"), Null)
      
      'Cássio Medeiros, 20/10/2016
      'Contas para o reconhecimento de equipamentos adquiridos com recursos de convênios
      XLO_RSCAPAPLCO!plco_cd_ContaReceitaDiferida = IIf(CboContaReceitaDiferida.Text <> "", DatContaReceitaDiferida.Recordset.Fields("plco_cd_conta"), Null)
      XLO_RSCAPAPLCO!plco_cd_ContaReceitaConvenio = IIf(CboContaReceitaConvenio.Text <> "", DatContaReceitaConvenio.Recordset.Fields("plco_cd_conta"), Null)
      
      Select Case XLT_CALCULODEP ' Linhas de código inseridas em: 08/09/08 - Patrícia
            Case Is = "Meses"
                XLO_RSCAPAPLCO!capp_nr_MesesDep = (TxtMeses.Text)
                XLO_RSCAPAPLCO!capp_pt_TaxaDep = 0
                XLO_RSCAPAPLCO!capp_tx_Taxa_Ou_Mensal = 0
            Case Is = "Taxa"
                XLO_RSCAPAPLCO!capp_pt_TaxaDep = (TxtTaxa.Text)
                XLO_RSCAPAPLCO!capp_nr_MesesDep = 0
                XLO_RSCAPAPLCO!capp_tx_Taxa_Ou_Mensal = 1
            Case Else
                XLO_RSCAPAPLCO!capp_pt_TaxaDep = 0
                XLO_RSCAPAPLCO!capp_nr_MesesDep = 0
      End Select
      
      XLI_TAXA_OU_MENSAL = IIf(Not IsNull(XLO_RSCAPAPLCO!capp_tx_Taxa_Ou_Mensal), XLO_RSCAPAPLCO!capp_tx_Taxa_Ou_Mensal, 0)
      XLI_CATEGORIA = XLO_RSCAPAPLCO!capa_cd_categoria
      XLO_RSCAPAPLCO.Update

      Chave = XLO_RSCATEGORIA!capa_cd_Estruturado
      XLO_RSCATEGORIA.Close
      Set XLO_RSCATEGORIA = Nothing
      
      XGT_SQL = "SELECT * FROM Patrimonios WHERE capa_cd_Categoria = " & XLI_CATEGORIA & " AND empr_cd_Empresa = " & CStr(PCodEmpresa)
      SubQOpenRecordset XLO_PATRIMONIO, XGT_SQL, Dinamico ' Linhas de código inseridas em em 09/09/08 - Patrícia
      Do While Not XLO_PATRIMONIO.EOF
            If funTransfVirgPontoDouble(CDbl(TxtTaxa.Text)) <> 0 Then ' Se não existir taxa de depreciação no cadastro do patrimônio então a Taxa vai ser igual a da categoria do mesmo.
                XLO_PATRIMONIO!patr_pt_TaxaDep = funTransfVirgPontoDouble(CDbl(TxtTaxa.Text))
            End If
            XLO_PATRIMONIO!patr_tx_Taxa_Ou_Mensal = XLI_TAXA_OU_MENSAL
            'Atualiza o valor do patrimônio que foi depreciado
            If (XLO_PATRIMONIO!patr_vl_ValDepreciado) <> 0 Then
                If XLI_TAXA_OU_MENSAL = 1 Then
                    XLO_PATRIMONIO!patr_vl_ValDepreciado = (XLO_PATRIMONIO!patr_vl_compra * funTransfVirgPontoDouble(CDbl(TxtTaxa.Text))) / 100
                Else
                    XLO_PATRIMONIO!patr_vl_ValDepreciado = (XLO_PATRIMONIO!patr_vl_compra) / CDbl((TxtMeses.Text))
                    XLO_PATRIMONIO!patr_nr_MesesDep = CDbl((TxtMeses.Text))
                End If
                'Atualiza o percentual depreciado
                XLO_PATRIMONIO!patr_pt_PercentDepr = (XLO_PATRIMONIO!patr_vl_ValDepreciado / XLO_PATRIMONIO!patr_vl_compra) * 100
            Else '26/09/08 - Patrícia
                Select Case XLI_TAXA_OU_MENSAL
                Case 0
                    XLO_PATRIMONIO!patr_nr_MesesDep = TxtMeses.Text
                Case 1
                    XLO_PATRIMONIO!patr_nr_MesesDep = TxtTaxa.Text
                 End Select
            End If
            'Atualiza a tabela Lancamentos - 17/09/08 - Patrícia *********************************
            If XInserir <> "I" Then
                XGT_SQL = "SELECT COUNT(*) AS Num_Lancamentos FROM LANCAMENTOS WHERE lanc_cd_Patrimonio = '" & XLO_PATRIMONIO!patr_cd_Patrimonio & "' AND empr_cd_empresa = " & CStr(PCodEmpresa)
                SubQOpenRecordset XLO_RSLANCAMENTOS, XGT_SQL, Dinamico
                XLI_NUM_LANCAMENTOS = XLO_RSLANCAMENTOS!Num_Lancamentos
                XLO_RSLANCAMENTOS.Close
                Set XLO_RSLANCAMENTOS = Nothing
                
                If XLI_NUM_LANCAMENTOS > 0 Then
                    XGT_SQL = "UPDATE LANCAMENTOS SET lanc_vl_valor = " & funTransfVirgPontoDouble(CDbl(XLO_PATRIMONIO!patr_vl_ValDepreciado / XLI_NUM_LANCAMENTOS)) & " WHERE lanc_cd_Patrimonio = '" & XLO_PATRIMONIO!patr_cd_Patrimonio & "' AND empr_cd_empresa = " & CStr(PCodEmpresa)
                    Conexao.Execute (XGT_SQL)
                End If
            End If
            'Atualiza a tabela Depreciacao
            If XInserir <> "I" And XLI_NUM_LANCAMENTOS > 0 Then
                XGT_SQL = "UPDATE DEPRECIACAO SET depr_vl_depreciacao = " & funTransfVirgPontoDouble(CDbl(XLO_PATRIMONIO!patr_vl_ValDepreciado / XLI_NUM_LANCAMENTOS)) & "WHERE patr_cd_Patrimonio = '" & XLO_PATRIMONIO!patr_cd_Patrimonio & "' AND empr_cd_empresa = " & CStr(PCodEmpresa)
                Conexao.Execute (XGT_SQL)
            End If
            '*******************************************************************17/09/08 - Patrícia
            XLO_PATRIMONIO.MoveNext
      Loop
      'XLO_PATRIMONIO.Close
          
      'Inserir nulo na tabela de relacionamento para as empresas não ativas
      If XInserir = "I" Then
        'pgando o codigo da categoria
          Dim XLL_CATEGORIA As String
          Dim XLO_EMPRESA As New ADODB.Recordset
          XGT_SQL = "SELECT * FROM CategoriaPatrimonio WHERE capa_cd_Estruturado='" & FunNulo(MskCategoria.Text) & "'"
          SubQOpenRecordset XLO_RSCATEGORIA, XGT_SQL, Estatico
          XLL_CATEGORIA = XLO_RSCATEGORIA.Fields("capa_cd_categoria")
          XLO_RSCATEGORIA.Close
          Set XLO_RSCATEGORIA = Nothing

        'Seleciona todas as empresas para inserir nulo na tabela de relacionamento
          XGT_SQL = "SELECT * FROM Empresas"
          SubQOpenRecordset XLO_EMPRESA, XGT_SQL, Estatico
        
        'abre novo registro na tabela do relacionamento para inserir para cada empresa
          Do While Not XLO_EMPRESA.EOF
            'nao insere na empresa ativa denovo
            If XLO_EMPRESA!empr_cd_Empresa <> PCodEmpresa Then
              XGT_SQL = "SELECT * FROM CategoriaPatrimonioPlanoContas WHERE capa_cd_categoria = -1 "
              SubQOpenRecordset XLO_RSCATEGORIA, XGT_SQL, Dinamico
              XLO_RSCATEGORIA.AddNew
              XLO_RSCATEGORIA!empr_cd_Empresa = XLO_EMPRESA!empr_cd_Empresa
              XLO_RSCATEGORIA!capa_cd_categoria = XLL_CATEGORIA
              XLO_RSCATEGORIA.Update
              XLO_RSCATEGORIA.Close
              Set XLO_RSCATEGORIA = Nothing
            End If
            XLO_EMPRESA.MoveNext
          Loop
    
      End If
   'Cássio 27/03/2014
   ' Conexao.CommitTrans 'confirma a transação
    
    LimparCampos
    
    If XInserir = "A" Then
      Unload Me
    Else
      XLI_QTDINSERIDOS = XLI_QTDINSERIDOS + 1
    End If
        
Exit Sub

TrataErro:
   MsgBox Err.Description, vbCritical, "ERRO"

End Sub

Private Sub LimparCampos()

    TxtCategoria.Text = ""
    MskCategoria.PromptInclude = False
    MskCategoria.Text = ""
    MskCategoria.PromptInclude = True
    MskConta.PromptInclude = False
    MskConta.Text = ""
    MskConta.PromptInclude = True
    MskConta_LostFocus
    CboPlanoContas.Text = ""
    CboPlanoContas.BoundText = ""
    MskContaAtivo.PromptInclude = False
    MskContaAtivo.Text = ""
    MskContaAtivo.PromptInclude = True
    MskContaAtivo_LostFocus
    CboContaAtivo.Text = ""
    CboContaAtivo.BoundText = ""
    MskContaInvestimento.PromptInclude = False
    MskContaInvestimento.Text = ""
    MskContaInvestimento.PromptInclude = True
    MskContaInvestimento_LostFocus
    CboContaInvestimento.Text = ""
    CboContaInvestimento.BoundText = ""
    TxtMeses.Text = "0"
    MskCategoria.SetFocus
    
    MskContaGanhoCapital.PromptInclude = False
    MskContaGanhoCapital.Text = ""
    MskContaGanhoCapital.PromptInclude = True
    MskContaGanhoCapital_LostFocus
    CboContaGanhoCapital.Text = ""
    CboContaGanhoCapital.BoundText = ""
    
    MskContaPerdaCapital.PromptInclude = False
    MskContaPerdaCapital.Text = ""
    MskContaPerdaCapital.PromptInclude = True
    MskContaPerdaCapital_LostFocus
    CboContaPerdaCapital.Text = ""
    CboContaPerdaCapital.BoundText = ""
    
    MskContaReceitaDiferida.PromptInclude = False
    MskContaReceitaDiferida.Text = ""
    MskContaReceitaDiferida.PromptInclude = True
    MskContaReceitaDiferida_LostFocus
    CboContaReceitaDiferida.Text = ""
    CboContaReceitaDiferida.BoundText = ""
    
    MskContaReceitaConvenio.PromptInclude = False
    MskContaReceitaConvenio.Text = ""
    MskContaReceitaConvenio.PromptInclude = True
    MskContaReceitaConvenio_LostFocus
    CboContaReceitaConvenio.Text = ""
    CboContaReceitaConvenio.BoundText = ""
    
End Sub

Private Sub CmdLimpaContaAtivo_Click()
  CboContaAtivo.BoundText = ""
  MskContaAtivo.Text = ""
End Sub

Private Sub CmdLimpaContaInvestimento_Click()
  CboContaInvestimento.BoundText = ""
  MskContaInvestimento.Text = ""
End Sub

Private Sub CmdLimparContaGanhoCapital_Click()
  CboContaGanhoCapital.BoundText = ""
  MskContaGanhoCapital.Text = ""
End Sub

Private Sub CmdLimparContaPerdaCapital_Click()
  CboContaPerdaCapital.BoundText = ""
  MskContaPerdaCapital.Text = ""
End Sub

Private Sub CmdLimparContaReceitaConvenio_Click()
    CboContaReceitaConvenio.BoundText = ""
    MskContaReceitaConvenio.Text = ""
End Sub

Private Sub CmdLimparContaReceitaDiferida_Click()
  CboContaReceitaDiferida.BoundText = ""
  MskContaReceitaDiferida.Text = ""
End Sub

Private Sub CmdLimparplanoContas_Click()
  CboPlanoContas.BoundText = ""
  MskConta.Text = ""
End Sub

Private Sub Form_Load()
  
  Dim XLO_RSCATEGORIA As New ADODB.Recordset
  
  'Inserido em 05/09/08 - Patrícia
  If Val(TxtTaxa.Text) > 0 Then
    TxtMeses.Enabled = False
    LblMeses.Enabled = False
    TxtTaxa.Enabled = True
    LblTaxa.Enabled = True
  Else
    TxtMeses.Enabled = True
    LblMeses.Enabled = True
    TxtTaxa.Enabled = False
    LblTaxa.Enabled = False
  End If

  XLI_QTDINSERIDOS = 0
  LblExemplo.Caption = "(Ex: " & pCategoriaMascara & ")"
  MskCategoria.PromptInclude = False
  MskCategoria.Mask = pCategoriaMascara
  MskCategoria.PromptInclude = True
  
  If XInserir = "A" Then Me.Caption = "Manuntenção de Categorias"
    'Carrega o combo de Plano de contas apenas com contas de Despesa, _
    ordenado por Codigo Estruturado
  
   subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_Tipo = 'A' AND natu_cd_natureza = 4 ORDER BY plco_tx_desccontabil", Estatico
   subConectarControleDadosNV DatContaAtivo, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_Tipo = 'A' AND natu_cd_natureza = 1 ORDER BY plco_tx_desccontabil", Estatico
   subConectarControleDadosNV DatContaInvestimento, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_Tipo = 'A' AND natu_cd_natureza = 1 ORDER BY plco_tx_desccontabil", Estatico
   
   'Cássio Medeiros, 13/10/2014
   'Contas para a baixa por perda e venda de patrimônio
   subConectarControleDadosNV DatContaPerdaCapital, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_Tipo = 'A' AND natu_cd_natureza = 4 ORDER BY plco_tx_desccontabil", Estatico
   subConectarControleDadosNV DatContaGanhoCapital, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_Tipo = 'A' AND natu_cd_natureza = 3 ORDER BY plco_tx_desccontabil", Estatico
   
   'Cássio Medeiros, 20/10/2016
   'Contas para o reconhecimento de equipamentos adquiridos com recursos de convênios
   subConectarControleDadosNV DatContaReceitaDiferida, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_Tipo = 'A' AND natu_cd_natureza = 2 ORDER BY plco_tx_desccontabil", Estatico
   subConectarControleDadosNV DatContaReceitaConvenio, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_Tipo = 'A' AND natu_cd_natureza = 3 ORDER BY plco_tx_desccontabil", Estatico
   
   If XInserir = "A" Then
        Dim XLO_RSPLCO As New ADODB.Recordset
        
        XGT_SQL = "SELECT * FROM ConsPATCategoria WHERE capa_cd_categoria = " & Chave & " AND empr_cd_empresa = " & PCodEmpresa
        SubQOpenRecordset XLO_RSCATEGORIA, XGT_SQL, Estatico
        TxtCategoria.Text = XLO_RSCATEGORIA!capa_tx_descricao
        If Not IsNull(XLO_RSCATEGORIA!CodReduzidoDespesa) Then
          MskConta.PromptInclude = False
          MskConta.Text = XLO_RSCATEGORIA!CodReduzidoDespesa
          MskConta.PromptInclude = True
        End If
        If Not IsNull(XLO_RSCATEGORIA!CodReduzidoAtivo) Then
          MskContaAtivo.PromptInclude = False
          MskContaAtivo.Text = XLO_RSCATEGORIA!CodReduzidoAtivo
          MskContaAtivo.PromptInclude = True
        End If
        If Not IsNull(XLO_RSCATEGORIA!CodReduzidoInvestimento) Then
          MskContaInvestimento.PromptInclude = False
          MskContaInvestimento.Text = XLO_RSCATEGORIA!CodReduzidoInvestimento
          MskContaInvestimento.PromptInclude = True
        End If
        MskCategoria.PromptInclude = False
        MskCategoria.Text = XLO_RSCATEGORIA!capa_cd_Estruturado
        MskCategoria.PromptInclude = True
        If XLO_RSCATEGORIA!capa_tx_tipo = "A" Then
          OptAnalitico.Value = True
        Else
          OptSintetico.Value = True
        End If
        
        'Cássio Medeiros, 13/10/2014
        'Contas baixa, descarte e venda
        If Not IsNull(XLO_RSCATEGORIA!CodReduzidoGanhoCapital) Then
          MskContaGanhoCapital.PromptInclude = False
          MskContaGanhoCapital.Text = XLO_RSCATEGORIA!CodReduzidoGanhoCapital
          MskContaGanhoCapital.PromptInclude = True
          MskContaGanhoCapital_LostFocus
        End If
        If Not IsNull(XLO_RSCATEGORIA!CodReduzidoPerdaCapital) Then
          MskContaPerdaCapital.PromptInclude = False
          MskContaPerdaCapital.Text = XLO_RSCATEGORIA!CodReduzidoPerdaCapital
          MskContaPerdaCapital.PromptInclude = True
          MskContaPerdaCapital_LostFocus
        End If
        If XLO_RSCATEGORIA!capa_tx_MaterialControlado = "S" Then
            ChkMaterialControlado.Value = 1
        End If
        
        'Cássio Medeiros, 20/10/2016
        'Contas para o reconhecimento de equipamentos adquiridos com recursos de convênios
        If Not IsNull(XLO_RSCATEGORIA!CodReduzidoReceitaDiferida) Then
          MskContaReceitaDiferida.PromptInclude = False
          MskContaReceitaDiferida.Text = XLO_RSCATEGORIA!CodReduzidoReceitaDiferida
          MskContaReceitaDiferida.PromptInclude = True
          MskContaReceitaDiferida_LostFocus
        End If
        
        If Not IsNull(XLO_RSCATEGORIA!CodReduzidoReceitaConvenio) Then
          MskContaReceitaConvenio.PromptInclude = False
          MskContaReceitaConvenio.Text = XLO_RSCATEGORIA!CodReduzidoReceitaConvenio
          MskContaReceitaConvenio.PromptInclude = True
          MskContaReceitaConvenio_LostFocus
        End If
        
        'Linhas de código inserifdas em 08/09/08 -Patrícia
        If Not IsNull(XLO_RSCATEGORIA!capp_nr_MesesDep) Then
            TxtMeses.Text = XLO_RSCATEGORIA!capp_nr_MesesDep
            If XLO_RSCATEGORIA!capp_nr_MesesDep > 0 Then
                TxtMeses.Enabled = True
                LblMeses.Enabled = True
                LblTaxa.Enabled = False
                TxtTaxa.Enabled = False
            End If

        End If
        
        'Linhas de código inseridas em 08/09/08 -Patrícia
        If Not IsNull(XLO_RSCATEGORIA!capp_pt_TaxaDep) Then
            TxtTaxa.Text = XLO_RSCATEGORIA!capp_pt_TaxaDep
            If XLO_RSCATEGORIA!capp_pt_TaxaDep > 0 Then
                LblTaxa.Enabled = True
                TxtTaxa.Enabled = True
                TxtMeses.Enabled = False
                LblMeses.Enabled = False

            End If

        End If
        MskConta_LostFocus
        MskContaAtivo_LostFocus
        MskContaInvestimento_LostFocus
   End If

End Sub
Private Function funLimpaCampos()
  
  TxtCategoria.Text = ""
  CboPlanoContas.BoundText = ""
  MskConta.Text = ""
  MskCategoria = ""
  
End Function

Private Sub CmdSairLib_Click()
    Unload Me
End Sub

Private Sub Form_Unload(Cancel As Integer)

  subManutencaoJanelasAtivas "R", "FrmCadCateoria"

End Sub



Private Sub MskConta_LostFocus()
  If MskConta.Text <> "" Then
    CboPlanoContas.BoundText = MskConta.Text
    If CboPlanoContas.Text = "" Then
      MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
    End If
  End If

End Sub

Private Sub MskContaAtivo_LostFocus()
  If MskContaAtivo.Text <> "" Then
    CboContaAtivo.BoundText = MskContaAtivo.Text
    If CboContaAtivo.Text = "" Then
      MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
    End If
  End If
End Sub

Private Sub MskContaGanhoCapital_LostFocus()
  If MskContaGanhoCapital.Text <> "" Then
    CboContaGanhoCapital.BoundText = MskContaGanhoCapital.Text
    If CboContaGanhoCapital.Text = "" Then
      MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
    End If
  End If
End Sub

Private Sub MskContaInvestimento_LostFocus()
  If MskContaInvestimento.Text <> "" Then
    CboContaInvestimento.BoundText = MskContaInvestimento.Text
    If CboContaInvestimento.Text = "" Then
      MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
    End If
  End If
End Sub

Private Sub Text1_Change()
TxtMeses.Enabled = False
End Sub

Private Sub MskContaPerdaCapital_LostFocus()
 If MskContaPerdaCapital.Text <> "" Then
    CboContaPerdaCapital.BoundText = MskContaPerdaCapital.Text
    If CboContaPerdaCapital.Text = "" Then
      MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
    End If
  End If
End Sub


Private Sub MskContaReceitaDiferida_LostFocus()
 If MskContaReceitaDiferida.Text <> "" Then
    CboContaReceitaDiferida.BoundText = MskContaReceitaDiferida.Text
    If CboContaReceitaDiferida.Text = "" Then
      MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
    End If
  End If
End Sub

Private Sub MskContaReceitaConvenio_LostFocus()
 If MskContaReceitaConvenio.Text <> "" Then
    CboContaReceitaConvenio.BoundText = MskContaReceitaConvenio.Text
    If CboContaReceitaConvenio.Text = "" Then
      MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
    End If
  End If
End Sub

Private Sub TxtMeses_KeyPress(KeyAscii As Integer)
    If KeyAscii = 46 Then KeyAscii = 44
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
End Sub

Private Sub TxtMeses_LostFocus()
  'Inserido em 05/09/08 - Patrícia
  If Val(TxtMeses.Text) > 0 Then
    TxtTaxa.Enabled = False
    LblTaxa.Enabled = False
    TxtMeses.Enabled = True
    LblMeses.Enabled = True
  Else
    TxtTaxa.Enabled = True
    LblTaxa.Enabled = True
    TxtMeses.Enabled = False
    LblMeses.Enabled = False
  End If

End Sub

Private Sub TxtTaxa_LostFocus()
'Inserido em 05/09/08 - Patrícia
If Val(TxtTaxa.Text) > 0 Then
    TxtMeses.Enabled = False
    LblMeses.Enabled = False
    TxtTaxa.Enabled = True
    LblTaxa.Enabled = True
  Else
    TxtMeses.Enabled = True
    LblMeses.Enabled = True
    TxtTaxa.Enabled = False
    LblTaxa.Enabled = False
  End If

End Sub
Private Function funCalculoDepreciacao(sMeses As String, sTaxa As String) As String
    
If Val(sMeses) > 0 Then
    funCalculoDepreciacao = "Meses"
ElseIf Val(sTaxa) > 0 Then
    funCalculoDepreciacao = "Taxa"
Else
    funCalculoDepreciacao = ""
End If
End Function
