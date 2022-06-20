VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Begin VB.Form TelaCadPatrimonio 
   Caption         =   "Tabela de Manutenção do Patrimônio"
   ClientHeight    =   5385
   ClientLeft      =   1005
   ClientTop       =   2220
   ClientWidth     =   12330
   Icon            =   "TelaCadPatrimonio.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   5385
   ScaleWidth      =   12330
   WindowState     =   2  'Maximized
   Begin MSComDlg.CommonDialog DlgAbrirFigura 
      Index           =   1
      Left            =   4080
      Top             =   4680
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      FileName        =   "*.pdf"
   End
   Begin Threed.SSPanel PanDepreciacao 
      Height          =   1530
      Left            =   3060
      TabIndex        =   13
      Top             =   1200
      Visible         =   0   'False
      Width           =   2910
      _Version        =   65536
      _ExtentX        =   5133
      _ExtentY        =   2699
      _StockProps     =   15
      Caption         =   "Gerar Depreciação"
      ForeColor       =   16711680
      BackColor       =   14737632
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BorderWidth     =   1
      BevelInner      =   1
      Alignment       =   0
      Begin VB.Frame Frame1 
         BackColor       =   &H00E0E0E0&
         Height          =   615
         Left            =   180
         TabIndex        =   16
         Top             =   360
         Width           =   2535
         Begin MSComCtl2.DTPicker dtpMesAno 
            Height          =   315
            Left            =   1140
            TabIndex        =   14
            Top             =   180
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            _Version        =   393216
            Format          =   107085827
            CurrentDate     =   37803
         End
         Begin VB.Label Label1 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Data:"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   180
            TabIndex        =   18
            Top             =   240
            Width           =   810
         End
      End
      Begin VB.CommandButton CmdConfirmaDEP 
         Caption         =   "&Confirmar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   660
         TabIndex        =   15
         Top             =   1080
         Width           =   975
      End
      Begin VB.CommandButton CmdDesisteDEP 
         Caption         =   "&Desistir"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   1725
         TabIndex        =   17
         Top             =   1080
         Width           =   975
      End
   End
   Begin Threed.SSPanel PanAlterarCodigo 
      Height          =   1890
      Left            =   2760
      TabIndex        =   19
      Top             =   960
      Visible         =   0   'False
      Width           =   3510
      _Version        =   65536
      _ExtentX        =   6191
      _ExtentY        =   3334
      _StockProps     =   15
      Caption         =   "Alteração de Código"
      ForeColor       =   16711680
      BackColor       =   14737632
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BorderWidth     =   1
      BevelInner      =   1
      Alignment       =   0
      Begin VB.CommandButton CmdRetornar 
         Caption         =   "&Retornar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   2235
         TabIndex        =   21
         Top             =   1485
         Width           =   975
      End
      Begin VB.CommandButton CmdConfirmar 
         Caption         =   "&Confirmar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   1200
         TabIndex        =   20
         Top             =   1485
         Width           =   975
      End
      Begin MSMask.MaskEdBox MskCodNovo 
         Height          =   315
         Left            =   1560
         TabIndex        =   22
         Top             =   960
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   556
         _Version        =   393216
         PromptChar      =   " "
      End
      Begin VB.Label LblNovo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Código Novo:"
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
         Left            =   375
         TabIndex        =   25
         Top             =   1020
         Width           =   1185
      End
      Begin VB.Label LblCodOriginal 
         BackColor       =   &H00E0E0E0&
         Caption         =   "999.999.999-99"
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
         Height          =   255
         Left            =   1620
         TabIndex        =   24
         Top             =   540
         Width           =   1755
      End
      Begin VB.Label LblOriginal 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Código Original:"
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
         Left            =   240
         TabIndex        =   23
         Top             =   540
         Width           =   1365
      End
   End
   Begin MSAdodcLib.Adodc adodc1 
      Height          =   330
      Left            =   6885
      Top             =   2250
      Visible         =   0   'False
      Width           =   1815
      _ExtentX        =   3201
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
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Bindings        =   "TelaCadPatrimonio.frx":0442
      Height          =   3525
      Left            =   15
      TabIndex        =   0
      Top             =   15
      Width           =   12255
      _ExtentX        =   21616
      _ExtentY        =   6218
      _LayoutType     =   4
      _RowHeight      =   25
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Código"
      Columns(0).DataField=   "patr_cd_patrimonio"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Especificação"
      Columns(1).DataField=   "patr_tx_especificacao"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Nº Série"
      Columns(2).DataField=   "patr_tx_NumSerie"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Categoria"
      Columns(3).DataField=   "capa_tx_descricao"
      Columns(3).NumberFormat=   "Standard"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Fornecedor"
      Columns(4).DataField=   "focl_tx_Fantasia"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Nota Fiscal"
      Columns(5).DataField=   "patr_tx_NotaFiscal"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Data da Compra"
      Columns(6).DataField=   "patr_dt_compra"
      Columns(6).NumberFormat=   "dd/mm/yy"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "Valor da Compra"
      Columns(7).DataField=   "patr_vl_compra"
      Columns(7).NumberFormat=   "Standard"
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).Caption=   "Valor Depreciado"
      Columns(8).DataField=   "patr_vl_ValDepreciado"
      Columns(8).NumberFormat=   "Standard"
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   0
      Columns(9)._MaxComboItems=   5
      Columns(9).Caption=   "Observação"
      Columns(9).DataField=   "patr_tx_observacao"
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(10)._VlistStyle=   0
      Columns(10)._MaxComboItems=   5
      Columns(10).Caption=   "Garantia (dias)"
      Columns(10).DataField=   "patr_nr_garantia"
      Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(11)._VlistStyle=   0
      Columns(11)._MaxComboItems=   5
      Columns(11).Caption=   "Status"
      Columns(11).DataField=   "status"
      Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(12)._VlistStyle=   0
      Columns(12)._MaxComboItems=   5
      Columns(12).Caption=   "Localização"
      Columns(12).DataField=   "cere_tx_descricao"
      Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(13)._VlistStyle=   0
      Columns(13)._MaxComboItems=   5
      Columns(13).Caption=   "Taxa Depreciação"
      Columns(13).DataField=   "patr_pt_TaxaDep"
      Columns(13).NumberFormat=   "Standard"
      Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(14)._VlistStyle=   0
      Columns(14)._MaxComboItems=   5
      Columns(14).Caption=   "Anexo"
      Columns(14).DataField=   "PossuiAnexo"
      Columns(14)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(15)._VlistStyle=   0
      Columns(15)._MaxComboItems=   5
      Columns(15).Caption=   "Ergonômico"
      Columns(15).DataField=   "patr_tx_ergonomico"
      Columns(15)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   16
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   503
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).AllowColMove=   -1  'True
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=16"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=1852"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1773"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=532"
      Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(7)=   "Column(1).Width=7779"
      Splits(0)._ColumnProps(8)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(9)=   "Column(1)._WidthInPix=7699"
      Splits(0)._ColumnProps(10)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(11)=   "Column(1)._ColStyle=532"
      Splits(0)._ColumnProps(12)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(13)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(14)=   "Column(2).Width=2725"
      Splits(0)._ColumnProps(15)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(16)=   "Column(2)._WidthInPix=2646"
      Splits(0)._ColumnProps(17)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(18)=   "Column(2)._ColStyle=20"
      Splits(0)._ColumnProps(19)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(20)=   "Column(3).Width=7779"
      Splits(0)._ColumnProps(21)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(22)=   "Column(3)._WidthInPix=7699"
      Splits(0)._ColumnProps(23)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(24)=   "Column(3)._ColStyle=528"
      Splits(0)._ColumnProps(25)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(26)=   "Column(4).Width=6165"
      Splits(0)._ColumnProps(27)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(28)=   "Column(4)._WidthInPix=6085"
      Splits(0)._ColumnProps(29)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(30)=   "Column(4)._ColStyle=20"
      Splits(0)._ColumnProps(31)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(32)=   "Column(5).Width=2725"
      Splits(0)._ColumnProps(33)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(34)=   "Column(5)._WidthInPix=2646"
      Splits(0)._ColumnProps(35)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(36)=   "Column(5)._ColStyle=20"
      Splits(0)._ColumnProps(37)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(38)=   "Column(6).Width=2064"
      Splits(0)._ColumnProps(39)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(40)=   "Column(6)._WidthInPix=1984"
      Splits(0)._ColumnProps(41)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(42)=   "Column(6)._ColStyle=529"
      Splits(0)._ColumnProps(43)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(44)=   "Column(7).Width=2408"
      Splits(0)._ColumnProps(45)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(46)=   "Column(7)._WidthInPix=2328"
      Splits(0)._ColumnProps(47)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(48)=   "Column(7)._ColStyle=530"
      Splits(0)._ColumnProps(49)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(50)=   "Column(8).Width=2725"
      Splits(0)._ColumnProps(51)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(52)=   "Column(8)._WidthInPix=2646"
      Splits(0)._ColumnProps(53)=   "Column(8)._EditAlways=0"
      Splits(0)._ColumnProps(54)=   "Column(8)._ColStyle=18"
      Splits(0)._ColumnProps(55)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(56)=   "Column(9).Width=7938"
      Splits(0)._ColumnProps(57)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(58)=   "Column(9)._WidthInPix=7858"
      Splits(0)._ColumnProps(59)=   "Column(9)._EditAlways=0"
      Splits(0)._ColumnProps(60)=   "Column(9)._ColStyle=20"
      Splits(0)._ColumnProps(61)=   "Column(9).Order=10"
      Splits(0)._ColumnProps(62)=   "Column(10).Width=1508"
      Splits(0)._ColumnProps(63)=   "Column(10).DividerColor=0"
      Splits(0)._ColumnProps(64)=   "Column(10)._WidthInPix=1429"
      Splits(0)._ColumnProps(65)=   "Column(10)._EditAlways=0"
      Splits(0)._ColumnProps(66)=   "Column(10)._ColStyle=530"
      Splits(0)._ColumnProps(67)=   "Column(10).Order=11"
      Splits(0)._ColumnProps(68)=   "Column(11).Width=1746"
      Splits(0)._ColumnProps(69)=   "Column(11).DividerColor=0"
      Splits(0)._ColumnProps(70)=   "Column(11)._WidthInPix=1667"
      Splits(0)._ColumnProps(71)=   "Column(11)._EditAlways=0"
      Splits(0)._ColumnProps(72)=   "Column(11)._ColStyle=532"
      Splits(0)._ColumnProps(73)=   "Column(11).Order=12"
      Splits(0)._ColumnProps(74)=   "Column(12).Width=5980"
      Splits(0)._ColumnProps(75)=   "Column(12).DividerColor=0"
      Splits(0)._ColumnProps(76)=   "Column(12)._WidthInPix=5900"
      Splits(0)._ColumnProps(77)=   "Column(12)._EditAlways=0"
      Splits(0)._ColumnProps(78)=   "Column(12)._ColStyle=532"
      Splits(0)._ColumnProps(79)=   "Column(12).Order=13"
      Splits(0)._ColumnProps(80)=   "Column(13).Width=2725"
      Splits(0)._ColumnProps(81)=   "Column(13).DividerColor=0"
      Splits(0)._ColumnProps(82)=   "Column(13)._WidthInPix=2646"
      Splits(0)._ColumnProps(83)=   "Column(13)._EditAlways=0"
      Splits(0)._ColumnProps(84)=   "Column(13)._ColStyle=20"
      Splits(0)._ColumnProps(85)=   "Column(13).Order=14"
      Splits(0)._ColumnProps(86)=   "Column(14).Width=2725"
      Splits(0)._ColumnProps(87)=   "Column(14).DividerColor=0"
      Splits(0)._ColumnProps(88)=   "Column(14)._WidthInPix=2646"
      Splits(0)._ColumnProps(89)=   "Column(14)._EditAlways=0"
      Splits(0)._ColumnProps(90)=   "Column(14)._ColStyle=17"
      Splits(0)._ColumnProps(91)=   "Column(14).Order=15"
      Splits(0)._ColumnProps(92)=   "Column(15).Width=2725"
      Splits(0)._ColumnProps(93)=   "Column(15).DividerColor=0"
      Splits(0)._ColumnProps(94)=   "Column(15)._WidthInPix=2646"
      Splits(0)._ColumnProps(95)=   "Column(15)._EditAlways=0"
      Splits(0)._ColumnProps(96)=   "Column(15)._ColStyle=20"
      Splits(0)._ColumnProps(97)=   "Column(15).Order=16"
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
      FootLines       =   1
      MultipleLines   =   0
      CellTipsWidth   =   0
      MultiSelect     =   2
      DeadAreaBackColor=   -2147483633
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
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bgcolor=&H80000005&,.bold=0,.fontsize=825"
      _StyleDefs(7)   =   ":id=1,.italic=0,.underline=0,.strikethrough=0,.charset=0"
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
      _StyleDefs(24)  =   "Splits(0).Style:id=13,.parent=1,.valignment=2"
      _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
      _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=14,.parent=2"
      _StyleDefs(27)  =   "Splits(0).FooterStyle:id=15,.parent=3"
      _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
      _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
      _StyleDefs(30)  =   "Splits(0).EditorStyle:id=17,.parent=7"
      _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8"
      _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
      _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
      _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
      _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=28,.parent=13,.valignment=2"
      _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14,.alignment=2"
      _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
      _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
      _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=66,.parent=13,.valignment=2,.wraptext=-1"
      _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=63,.parent=14,.alignment=2"
      _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=64,.parent=15"
      _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=65,.parent=17"
      _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=78,.parent=13"
      _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=75,.parent=14"
      _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=76,.parent=15"
      _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=77,.parent=17"
      _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=74,.parent=13,.alignment=0"
      _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=71,.parent=14,.alignment=2"
      _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=72,.parent=15"
      _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=73,.parent=17"
      _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=94,.parent=13"
      _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=91,.parent=14"
      _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=92,.parent=15"
      _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=93,.parent=17"
      _StyleDefs(56)  =   "Splits(0).Columns(5).Style:id=90,.parent=13"
      _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=87,.parent=14"
      _StyleDefs(58)  =   "Splits(0).Columns(5).FooterStyle:id=88,.parent=15"
      _StyleDefs(59)  =   "Splits(0).Columns(5).EditorStyle:id=89,.parent=17"
      _StyleDefs(60)  =   "Splits(0).Columns(6).Style:id=62,.parent=13,.alignment=2"
      _StyleDefs(61)  =   "Splits(0).Columns(6).HeadingStyle:id=59,.parent=14,.alignment=2"
      _StyleDefs(62)  =   "Splits(0).Columns(6).FooterStyle:id=60,.parent=15"
      _StyleDefs(63)  =   "Splits(0).Columns(6).EditorStyle:id=61,.parent=17"
      _StyleDefs(64)  =   "Splits(0).Columns(7).Style:id=58,.parent=13,.alignment=1"
      _StyleDefs(65)  =   "Splits(0).Columns(7).HeadingStyle:id=55,.parent=14,.alignment=2"
      _StyleDefs(66)  =   "Splits(0).Columns(7).FooterStyle:id=56,.parent=15"
      _StyleDefs(67)  =   "Splits(0).Columns(7).EditorStyle:id=57,.parent=17,.valignment=2"
      _StyleDefs(68)  =   "Splits(0).Columns(8).Style:id=70,.parent=13,.alignment=1"
      _StyleDefs(69)  =   "Splits(0).Columns(8).HeadingStyle:id=67,.parent=14"
      _StyleDefs(70)  =   "Splits(0).Columns(8).FooterStyle:id=68,.parent=15"
      _StyleDefs(71)  =   "Splits(0).Columns(8).EditorStyle:id=69,.parent=17"
      _StyleDefs(72)  =   "Splits(0).Columns(9).Style:id=50,.parent=13"
      _StyleDefs(73)  =   "Splits(0).Columns(9).HeadingStyle:id=47,.parent=14"
      _StyleDefs(74)  =   "Splits(0).Columns(9).FooterStyle:id=48,.parent=15"
      _StyleDefs(75)  =   "Splits(0).Columns(9).EditorStyle:id=49,.parent=17"
      _StyleDefs(76)  =   "Splits(0).Columns(10).Style:id=54,.parent=13,.alignment=1"
      _StyleDefs(77)  =   "Splits(0).Columns(10).HeadingStyle:id=51,.parent=14,.alignment=2"
      _StyleDefs(78)  =   "Splits(0).Columns(10).FooterStyle:id=52,.parent=15"
      _StyleDefs(79)  =   "Splits(0).Columns(10).EditorStyle:id=53,.parent=17"
      _StyleDefs(80)  =   "Splits(0).Columns(11).Style:id=46,.parent=13"
      _StyleDefs(81)  =   "Splits(0).Columns(11).HeadingStyle:id=43,.parent=14,.alignment=2"
      _StyleDefs(82)  =   "Splits(0).Columns(11).FooterStyle:id=44,.parent=15"
      _StyleDefs(83)  =   "Splits(0).Columns(11).EditorStyle:id=45,.parent=17"
      _StyleDefs(84)  =   "Splits(0).Columns(12).Style:id=32,.parent=13"
      _StyleDefs(85)  =   "Splits(0).Columns(12).HeadingStyle:id=29,.parent=14,.alignment=2"
      _StyleDefs(86)  =   "Splits(0).Columns(12).FooterStyle:id=30,.parent=15"
      _StyleDefs(87)  =   "Splits(0).Columns(12).EditorStyle:id=31,.parent=17"
      _StyleDefs(88)  =   "Splits(0).Columns(13).Style:id=82,.parent=13"
      _StyleDefs(89)  =   "Splits(0).Columns(13).HeadingStyle:id=79,.parent=14"
      _StyleDefs(90)  =   "Splits(0).Columns(13).FooterStyle:id=80,.parent=15"
      _StyleDefs(91)  =   "Splits(0).Columns(13).EditorStyle:id=81,.parent=17"
      _StyleDefs(92)  =   "Splits(0).Columns(14).Style:id=86,.parent=13,.alignment=2"
      _StyleDefs(93)  =   "Splits(0).Columns(14).HeadingStyle:id=83,.parent=14"
      _StyleDefs(94)  =   "Splits(0).Columns(14).FooterStyle:id=84,.parent=15"
      _StyleDefs(95)  =   "Splits(0).Columns(14).EditorStyle:id=85,.parent=17"
      _StyleDefs(96)  =   "Splits(0).Columns(15).Style:id=106,.parent=13"
      _StyleDefs(97)  =   "Splits(0).Columns(15).HeadingStyle:id=103,.parent=14"
      _StyleDefs(98)  =   "Splits(0).Columns(15).FooterStyle:id=104,.parent=15"
      _StyleDefs(99)  =   "Splits(0).Columns(15).EditorStyle:id=105,.parent=17"
      _StyleDefs(100) =   "Named:id=33:Normal"
      _StyleDefs(101) =   ":id=33,.parent=0"
      _StyleDefs(102) =   "Named:id=34:Heading"
      _StyleDefs(103) =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(104) =   ":id=34,.wraptext=-1"
      _StyleDefs(105) =   "Named:id=35:Footing"
      _StyleDefs(106) =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(107) =   "Named:id=36:Selected"
      _StyleDefs(108) =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&,.locked=0"
      _StyleDefs(109) =   "Named:id=37:Caption"
      _StyleDefs(110) =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(111) =   "Named:id=38:HighlightRow"
      _StyleDefs(112) =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(113) =   "Named:id=39:EvenRow"
      _StyleDefs(114) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(115) =   "Named:id=40:OddRow"
      _StyleDefs(116) =   ":id=40,.parent=33"
      _StyleDefs(117) =   "Named:id=41:RecordSelector"
      _StyleDefs(118) =   ":id=41,.parent=34"
      _StyleDefs(119) =   "Named:id=42:FilterBar"
      _StyleDefs(120) =   ":id=42,.parent=33"
   End
   Begin Threed.SSPanel PanBotoes 
      Height          =   435
      Left            =   15
      TabIndex        =   11
      Top             =   4080
      Width           =   12345
      _Version        =   65536
      _ExtentX        =   21775
      _ExtentY        =   767
      _StockProps     =   15
      ForeColor       =   -2147483640
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelOuter      =   0
      Begin VB.CommandButton cmdExcluirAnexo 
         Caption         =   "&Excluir Anexo"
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
         Left            =   9930
         TabIndex        =   29
         Top             =   60
         Width           =   1350
      End
      Begin VB.CommandButton CmdVisualizarExterno 
         Caption         =   "Visualizar Anexo"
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
         Left            =   8310
         TabIndex        =   28
         Top             =   60
         Width           =   1590
      End
      Begin VB.CommandButton cmdExport 
         Height          =   330
         Left            =   11900
         Picture         =   "TelaCadPatrimonio.frx":0457
         Style           =   1  'Graphical
         TabIndex        =   27
         Top             =   60
         Width           =   350
      End
      Begin VB.CommandButton CmdAltCodigo 
         Caption         =   "Alt. &Código"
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
         Left            =   2220
         TabIndex        =   26
         Top             =   60
         Width           =   1065
      End
      Begin VB.CommandButton CmdDepreciacao 
         Caption         =   "&Depreciação"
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
         Left            =   6180
         TabIndex        =   8
         Top             =   60
         Width           =   1245
      End
      Begin VB.CommandButton CmdAlterar 
         Caption         =   "&Alterar"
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
         Left            =   720
         TabIndex        =   3
         Top             =   60
         Width           =   705
      End
      Begin VB.CommandButton CmdInserir 
         BackColor       =   &H00000000&
         Caption         =   "&Inserir"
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
         Left            =   15
         TabIndex        =   2
         Top             =   60
         Width           =   660
      End
      Begin VB.CommandButton CmdExcluir 
         Caption         =   "&Excluir"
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
         Left            =   1470
         TabIndex        =   4
         Top             =   60
         Width           =   705
      End
      Begin VB.CommandButton CmdRemoverFiltro 
         Caption         =   "Se&leções"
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
         Left            =   3330
         TabIndex        =   5
         Top             =   60
         Width           =   930
      End
      Begin VB.CommandButton CmdOrdem 
         Caption         =   "&Ordem"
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
         Left            =   4305
         TabIndex        =   6
         Top             =   60
         Width           =   705
      End
      Begin VB.CommandButton CmdSair 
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
         Height          =   330
         Left            =   11330
         TabIndex        =   10
         Top             =   60
         Width           =   525
      End
      Begin VB.CommandButton CmdPreventiva 
         Caption         =   "&Preventiva"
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
         Left            =   5055
         TabIndex        =   7
         Top             =   60
         Width           =   1080
      End
      Begin VB.CommandButton CmdImprimir 
         Caption         =   "Im&primir"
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
         Left            =   7470
         TabIndex        =   9
         Top             =   60
         Width           =   795
      End
   End
   Begin MSDataListLib.DataCombo cboLocalizar 
      Bindings        =   "TelaCadPatrimonio.frx":0606
      Height          =   315
      Left            =   2460
      TabIndex        =   1
      Top             =   3660
      Width           =   5160
      _ExtentX        =   9102
      _ExtentY        =   556
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "patr_cd_Patrimonio"
      BoundColumn     =   "patr_cd_patrimonio"
      Text            =   ""
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   0
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSComDlg.CommonDialog DlgAbrirFigura 
      Index           =   0
      Left            =   0
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      FileName        =   "*.pdf"
   End
   Begin VB.Label lblLocalizar 
      Alignment       =   1  'Right Justify
      Caption         =   "Localizar Código:"
      ForeColor       =   &H00800000&
      Height          =   255
      Left            =   90
      TabIndex        =   12
      Top             =   3705
      Width           =   2340
   End
End
Attribute VB_Name = "TelaCadPatrimonio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
    Option Explicit
Dim Tipos() As String * 1
'Dim Quantid As Long
Dim xQuantANT As Long
Dim xNumRegANT As Long
Dim ResFormulario As Object
Dim CodigoDocumento As Long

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




'*****************************************************************************************
'Variaveis que guardarão valores específicos de cada formulário
Dim PRIMEIRAVEZ As Boolean

Dim FRM_CONTFIL As Integer ' Contador que armazena o número de filtros ativos
Dim FRM_ORDEM As String ' Nome do Campo que tem a chave da Tabela ativa
Dim FRM_CAMPOS_OBRIG As String ' Lista dos campos que são obrigatórios na tabela
Dim FRM_TIPOVAR As String ' Tipo do campo a ser filtrado
Dim FRM_FILTROORIG As String ' Indica os filtros determinados pelo próprio sistema
Dim FRM_FILTROATUAL As String ' Indica o filtro atual da tabela corrente
Dim FRM_FILTRA_ESPECIAL As Integer ' Indica se a tabela utilizada possui filtros pré-definidos pelo sistema em FiltroOrig
Dim FRM_TEM_FILTRO As Boolean ' Informa se já foi relizado um filtro na tabela pelo usuário
Dim FRM_CONTELAORDEM As Integer ' Indica o número de chaves utilizados para ordenação
Dim FRM_QUANTID As Long  ' Quantidade de registros da tabela
Dim FRM_FILTROU As Boolean ' Informa se Algum campo foi filtrado
Dim FRM_ORDENS() As Integer    ' Vetor que mantem a ordem dos campos
Dim FRM_FILTROS() As String ' Array para armazenar os Filtros da Tabela

Dim FRM_BARRAFERRAMENTASPRESSIONADA As Boolean
Dim FRM_VARIASVEZES As Boolean    'Indica se vai executar a insercao na TelaPadrao varias ou uma vez
Dim FRM_XINSERIR As String        'Flag para identificar se entrou na rotina para inserir ou alterar ('I'Inserir, 'A'Alterar, 'C'Consultar)
Dim FRM_XORIGEM As String         'Identifica a origem (que formulario) chamou o formulário ativo
Dim FRM_SQLATIVO As String        'Atualizar o SQL Ativo após modificações de filtro e ordem

Private Sub SubHabilitaBotoes()

    Dim SN As Boolean
    If FunTabelaVazia(adodc1) Then
        SN = False
    Else
        SN = True
    End If
    
    'Objetivo: Habilita os Botões da Tela
    CmdInserir.Enabled = True
    CmdAlterar.Enabled = SN
    CmdExcluir.Enabled = SN
    CmdImprimir.Enabled = SN
    CmdOrdem.Enabled = SN
    CmdPreventiva.Enabled = SN
    CmdDepreciacao.Enabled = SN
    
    'Verifica se tem Filtro Ativo
    If ContFil = 0 Then
       CmdRemoverFiltro.Enabled = False
    Else
       CmdRemoverFiltro.Enabled = True
    End If
    
End Sub

Sub subTelaValoresGlobais(GuardaOUPegaValores As String)

    Dim Count As Integer, Count2 As Integer
    If GuardaOUPegaValores = "G" Then 'Guardando variáveis de definição da tela
        FRM_CONTFIL = ContFil
        FRM_ORDEM = Ordem
        FRM_CAMPOS_OBRIG = Campos_Obrig
        FRM_TIPOVAR = TipoVar
        FRM_FILTROORIG = FiltroOrig
        FRM_FILTROATUAL = FiltroAtual
        FRM_FILTRA_ESPECIAL = filtra_especial
        FRM_TEM_FILTRO = Tem_Filtro
        FRM_CONTELAORDEM = ConTelaOrdem
        FRM_QUANTID = Quantid
        FRM_FILTROU = Filtrou
        FRM_BARRAFERRAMENTASPRESSIONADA = BarraFerramentasPressionada
        FRM_VARIASVEZES = VariasVezes
        FRM_XINSERIR = XInserir
        FRM_XORIGEM = XOrigem
        FRM_SQLATIVO = SQLAtivo
        
        ReDim FRM_FILTROS(UBound(Filtros, 1), UBound(Filtros, 2))
        ReDim FRM_ORDENS(UBound(Ordens, 1)) As Integer
        
        For Count = LBound(Filtros, 1) To UBound(Filtros, 1)
            For Count2 = LBound(Filtros, 2) To UBound(Filtros, 2)
                FRM_FILTROS(Count, Count2) = Filtros(Count, Count2)
            Next Count2
        Next Count
        For Count = LBound(Ordens) To UBound(Ordens)
            FRM_ORDENS(Count) = Ordens(Count)
        Next Count
    ElseIf GuardaOUPegaValores = "P" Then  'Regravando os valores relativos a tela atual variáveis de definição da tela
        ContFil = FRM_CONTFIL
        Ordem = FRM_ORDEM
        Campos_Obrig = FRM_CAMPOS_OBRIG
        TipoVar = FRM_TIPOVAR
        FiltroOrig = FRM_FILTROORIG
        FiltroAtual = FRM_FILTROATUAL
        filtra_especial = FRM_FILTRA_ESPECIAL
        Tem_Filtro = FRM_TEM_FILTRO
        ConTelaOrdem = FRM_CONTELAORDEM
        Quantid = FRM_QUANTID
        Filtrou = FRM_FILTROU
        BarraFerramentasPressionada = FRM_BARRAFERRAMENTASPRESSIONADA
        VariasVezes = FRM_VARIASVEZES
        XInserir = FRM_XINSERIR
        XOrigem = FRM_XORIGEM
        SQLAtivo = FRM_SQLATIVO

        ReDim Filtros(UBound(FRM_FILTROS, 1), UBound(FRM_FILTROS, 2))
        ReDim Ordens(UBound(FRM_ORDENS, 1))
        
        For Count = LBound(FRM_FILTROS, 1) To UBound(FRM_FILTROS, 1)
            For Count2 = LBound(FRM_FILTROS, 2) To UBound(FRM_FILTROS, 2)
                Filtros(Count, Count2) = FRM_FILTROS(Count, Count2)
            Next Count2
        Next Count
        For Count = LBound(FRM_ORDENS) To UBound(FRM_ORDENS)
            Ordens(Count) = FRM_ORDENS(Count)
        Next Count
    End If
    
End Sub

Private Sub SubDesabilitaBotoes()

    CmdInserir.Enabled = False
    CmdExcluir.Enabled = False
    CmdRemoverFiltro.Enabled = False
    CmdAlterar.Enabled = False
    CmdImprimir.Enabled = False
    CmdOrdem.Enabled = False
    CmdPreventiva.Enabled = False
    CmdDepreciacao.Enabled = False
End Sub

Private Sub cboLocalizar_Change()

  If cboLocalizar.BoundText <> "" Then
      adodc1.Recordset.bookmark = cboLocalizar.SelectedItem
  End If

End Sub

Private Sub CmdAltCodigo_Click()
  
  PanBotoes.Enabled = False
  PanAlterarCodigo.Left = (TDBGrid1.Width - PanAlterarCodigo.Width) / 2
  PanAlterarCodigo.Top = (TDBGrid1.Height - PanAlterarCodigo.Height) / 2
  TDBGrid1.Enabled = False
  PanAlterarCodigo.Visible = True
  LblCodOriginal.Caption = adodc1.Recordset!patr_cd_Patrimonio
  MskCodNovo.PromptInclude = False
  MskCodNovo.Text = ""
  MskCodNovo.PromptInclude = True
  MskCodNovo.SetFocus
  
End Sub

Private Sub CmdAlterar_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Altera o registro selecionado na tabela"
End Sub

Private Sub CmdConfirmaDEP_Click()

    Dim XLO_CHECAGEM                As ADODB.Recordset 'Object
    Dim XLO_PATRIMONIOS             As ADODB.Recordset 'Object
    Dim XLT_SQL                     As String
    Dim XLT_PATRIMONIO              As String
    Dim XLT_CODCATEGORIA            As String
    Dim XLT_CATEGORIA               As String
    Dim XLF_VALCOMPRA               As Double
    Dim XLF_VALDEPRECIADO           As Double
    Dim XLF_VALDEPRECIAR            As Double
    Dim XLF_VALDEPRECIACAONOMES     As Double
    Dim XLF_MESESDEPRECIADO         As Double
    Dim XLF_MESESTOTAL              As Double
    Dim XLT_PCR                     As String
    Dim XLI_CONTADESPESA            As Long
    Dim XLI_CONTAATIVO              As Long
    Dim XLT_FINAL                   As String
    'Variaveis relacionadas com a consulta das contas
    Dim XLO_CONTAS                  As ADODB.Recordset 'Object
    Dim XLT_MASCARA                 As String
    Dim XLI_X                       As Integer
    Dim XLT_ACHOU                   As String
    Dim XLT_CARACTER                As String
    Dim XLT_BUSCA                   As String
    Dim XLD_COMPETENCIA             As Date
    'Variáveis criadas para o cálculo da preciação através da Taxa - 08/09/08 - Patrícia
    Dim XLI_TIPO_CALC_DEPR          As Integer ' XLI_TIPO_CALC_DEPR= 0 se o cálculo da depreciação for pelo número de meses, XLI_TIPO_CALC_DEPR= 1 se o cálculo da depreciação for feito pela Taxa.
    Dim XLV_TAXA                    As Variant ' XLV_TAXA Armazen a taxa de depreciação do patrimônio (se o cálculo da depreciação for através da Taxa)
    Dim XLF_PERCENTPATR             As Double  ' XLL_PERCENTTAXA o percentual do valor de compra do patrimônio que já foi depreciado
    'Dim XLI_VALORCOMPRA             As Long    ' XLI_VALORCOMPRA Armazena o valor de compra do patrimônio
    Dim XLI_VALORCOMPRA             As Double    ' XLI_VALORCOMPRA Armazena o valor de compra do patrimônio
    Dim XLI_MES                     As Integer 'Declaração em 15/09/08 - Patrícia
    Dim XLI_ANO                     As Integer 'Declaração em 15/09/08 - Patrícia
    Dim XLI_QTDDIASRESTANTES        As Integer
    Dim XLI_QTDDIASMES              As Integer
    Dim XLO_DEPRECIACAO             As ADODB.Recordset
    Dim XLT_MSG                     As String
    Dim XLD_ULTIMADEPRECIACAO       As Date
    Dim XLD_DEPRECIACAODIARIA       As Currency
    Dim XLB_PRIMEIRAVEZ             As Boolean
    Dim XLO_CATEGORIA               As ADODB.Recordset

   '-- On Error GoTo TrataErro
    
    XLB_PRIMEIRAVEZ = False
    
    XLT_MSG = ""
    
    '
    ' - Verifica se o mês selecionado está fechado na Contabilidade
    ' -------------------------------------------------------------------------
    If funMesFechado(CVDate("01/" & Format(dtpMesAno, "MM/yyyy"))) <> "A" Then
        XLT_SQL = "Não é possível efetuar depreciações neste mês, pois o mês contábil já foi fechado. " _
            + Chr(13) + "Entre em contato com a Contabilidade."
        MsgBox XLT_SQL, vbCritical, "ATENÇÃO"
        Exit Sub
    End If
    
    '
    ' - Verifica a última data de execução do cálculo da Depreciação
    ' -------------------------------------------------------------------------
    XLD_COMPETENCIA = dtpMesAno.Value
    
    XLT_SQL = "SELECT * FROM " & _
              "(SELECT " & _
              "    empr_cd_empresa, " & _
              "    patr_cd_patrimonio, " & _
              "    MAX(DATEADD(D, -1, DATEADD(M, 1, CONVERT(VARCHAR, depr_cd_Mes) + '/01/' + CONVERT(VARCHAR, depr_cd_Ano)))) UltimaDepreciacao, " & _
              "    DATEDIFF(M, MAX(DATEADD(D, -1,DATEADD(M, 1, CONVERT(VARCHAR, depr_cd_Mes) + '/01/' + CONVERT(VARCHAR, depr_cd_Ano)))), '" & Format(XLD_COMPETENCIA, "MM/DD/YYYY") & "') QtdMeses " & _
              "FROM Depreciacao " & _
              "GROUP BY empr_cd_empresa, patr_cd_Patrimonio) Depreciacao " & _
              "WHERE QtdMeses > 0 AND empr_cd_empresa = " & PCodEmpresa
              
    SubQOpenRecordset XLO_DEPRECIACAO, XLT_SQL, Estatico
    
    If Not XLO_DEPRECIACAO.EOF Then
       If MsgBox("Existem alguns patrimônios com meses anteriores a depreciar. Deseja continuar com a operação mesmo assim?", vbInformation + vbYesNo, "Informação") = vbNo Then
            Exit Sub
       End If
    End If
    
    '
    ' - Define o inicio de transação para rollback
    ' -------------------------------------------------------------------------
    Conexao.BeginTrans
    
    Me.MousePointer = vbHourglass
    
    '
    ' - Verifica se o mês selecionado já foi gerado
    ' -------------------------------------------------------------------------
    XLT_SQL = "SELECT * FROM Depreciacao " & _
                "WHERE depr_cd_mes = " & Format(dtpMesAno, "MM") & _
                "  AND depr_cd_ano = " & Format(dtpMesAno, "yyyy") & _
                "  AND empr_cd_empresa = " & CStr(PCodEmpresa)
                
    SubQOpenRecordset XLO_CHECAGEM, XLT_SQL, Estatico
    
    If Not XLO_CHECAGEM.EOF Then
        '
        ' - Confirma substituição dos registros existentes
        ' ---------------------------------------------------------------------
        If MsgBox("Já foram gerados registros de depreciação para o mês selecionado. Deseja recalcular a depreciação mensal e substituir os registros existentes ?", vbInformation + vbYesNo, "CUIDADO") = vbNo Then
          Conexao.RollbackTrans
          Exit Sub
        End If
        
        '
        ' - Antes de apagar deve resetar os valores de totalização na tabela de patrimonio
        '   Fazer um loop e ir apagando de um em um
        ' ---------------------------------------------------------------------
        Do While Not XLO_CHECAGEM.EOF
           
            If adodc1.Recordset.Fields("patr_nr_MesesDep") > adodc1.Recordset.Fields("patr_nr_QtdMeses") Then
                 
                 XLT_SQL = "UPDATE Patrimonios SET " & _
                               "patr_nr_QtdMeses = (patr_nr_QtdMeses - 1), " & _
                               "patr_vl_ValDepreciado = patr_vl_ValDepreciado - " & Str(XLO_CHECAGEM!depr_vl_depreciacao) & ", " & _
                               "patr_tx_depreciado = 'N' " & _
                           "WHERE patr_cd_patrimonio = '" & XLO_CHECAGEM!patr_cd_Patrimonio & "'"
                           
                Conexao.Execute XLT_SQL
                 
            End If
            
            XLO_CHECAGEM.MoveNext
            
        Loop
                    
        '
        ' - Apagar os registros existentes
        ' ---------------------------------------------------------------------
        XLT_SQL = "DELETE Depreciacao " & _
                    "WHERE depr_cd_mes = " & Format(dtpMesAno, "MM") & _
                    "  AND depr_cd_ano = " & Format(dtpMesAno, "yyyy") & _
                    "  AND empr_cd_empresa = " & CStr(PCodEmpresa)
                    
        Conexao.Execute XLT_SQL
        
        '
        ' - Apagar os registros na tabela de lançamentos (contabilidade)
        ' ---------------------------------------------------------------------
        XLD_COMPETENCIA = CVDate(Format(dtpMesAno.Value, "DD/MM/yyyy")) 'Alterado em 15/09/08 - Patrícia. Anterior: XLD_COMPETENCIA = CVDate("01/" & Format(dtpMesAno.Value, "MM/yyyy")) - documentado em 15/09/08 - Patrícia
        
        XLI_MES = Val(Format(dtpMesAno.Value, "MM"))    'Alterado em 25/09/08 - Patrícia. Anterior: XLD_COMPETENCIA = CVDate("01/" & Format(dtpMesAno.Value, "MM/yyyy"))
        XLI_ANO = Val(Format(dtpMesAno.Value, "YYYY"))  'Alterado em 25/09/08 - Patrícia. Anterior: XLD_COMPETENCIA = CVDate("01/" & Format(dtpMesAno.Value, "MM/yyyy"))

        XLT_SQL = "DELETE Lancamentos " & _
                  "WHERE MONTH(lanc_dt_data) = " & XLI_MES & " AND YEAR(lanc_dt_data) = " & XLI_ANO & " AND " & _
                        "lanc_tx_origem = 'PD' AND " & _
                        "empr_cd_empresa = " & PCodEmpresa
                        
        Conexao.Execute XLT_SQL
        
    End If

    '
    ' - Fazer um loop em todos os Bens Patrimoniais que não possuem status de vendido e descartado
    '   que ainda estão pendentes de depreciação, ou seja, patr_tx_depreciado <> "S" e patr_tx_deprecia = 'S'
    '   e quantidade de meses a depreciar seja menor que a quantidade de meses de depreciação do bem
    ' -------------------------------------------------------------------------
    XLT_SQL = "SELECT empr_cd_Empresa, patr_cd_Patrimonio, Patrimonios.capa_cd_categoria, focl_cd_FornCli, patr_tx_especificacao, patr_tx_status, patr_dt_compra, patr_nr_garantia, cere_cd_Pcr, patr_vl_compra, patr_dt_cadastro, " & _
              "patr_nr_MesesDep, patr_nr_QtdMeses, patr_vl_ValDepreciado, patr_tx_depreciado, patr_tx_deprecia, patr_tx_observacao, patr_pt_TaxaDep, patr_tx_Taxa_Ou_Mensal, " & _
              "patr_pt_PercentDepr , patr_tx_NumSerie, patr_tx_NotaFiscal, patr_dt_VendaDescarte, capa_tx_MaterialControlado " & _
              "FROM Patrimonios " & _
              "LEFT JOIN CategoriaPatrimonio ON CategoriaPatrimonio.capa_cd_Categoria = Patrimonios.capa_cd_categoria " & _
              "WHERE empr_cd_empresa = " & CStr(PCodEmpresa) & _
              " AND patr_tx_status <> '04' AND patr_tx_status <> '05'" & _
              " AND patr_tx_depreciado <> 'S'" & " AND patr_tx_deprecia = 'S' AND (capa_tx_MaterialControlado IS NULL OR capa_tx_MaterialControlado = 'N')" & _
              " AND ((patr_nr_MesesDep > patr_nr_QtdMeses )OR patr_pt_TaxaDep>0) " 'linha de código alterada em: 08/09/08 -Patrícia. Anterior: " AND patr_nr_MesesDep > patr_nr_QtdMeses"
              
    SubQOpenRecordset XLO_PATRIMONIOS, XLT_SQL, Estatico

    Do While Not XLO_PATRIMONIOS.EOF

        XLT_PATRIMONIO = XLO_PATRIMONIOS!patr_cd_Patrimonio
        XLT_PCR = FunNulo(XLO_PATRIMONIOS!cere_cd_pcr)
'        XLT_CODCATEGORIA = CStr(XLO_PATRIMONIOS!capa_cd_categoria) ' Alterado em 25/04/2022 p/Paulo Garcia - Campo não pode receber NULL
        XLT_CODCATEGORIA = CStr(IIf(Not IsNull(XLO_PATRIMONIOS!capa_cd_categoria), XLO_PATRIMONIOS!capa_cd_categoria, 0))
        XLF_MESESDEPRECIADO = Val(FunNulo(XLO_PATRIMONIOS!patr_nr_QtdMeses))
        XLF_MESESTOTAL = XLO_PATRIMONIOS!patr_nr_MesesDep
        XLF_VALDEPRECIADO = IIf(Not IsNull(XLO_PATRIMONIOS!patr_vl_ValDepreciado), XLO_PATRIMONIOS!patr_vl_ValDepreciado, 0)
        XLF_VALDEPRECIAR = XLO_PATRIMONIOS!patr_vl_compra
        XLI_VALORCOMPRA = XLO_PATRIMONIOS!patr_vl_compra 'inserido em 08/09/08 - Patrícia
        XLV_TAXA = IIf(Not IsNull(XLO_PATRIMONIOS!patr_pt_TaxaDep), XLO_PATRIMONIOS!patr_pt_TaxaDep, 0) ' Inserido em 08/09/08 - Patrícia
        XLI_TIPO_CALC_DEPR = IIf(Not IsNull(XLO_PATRIMONIOS!patr_tx_Taxa_Ou_Mensal), XLO_PATRIMONIOS!patr_tx_Taxa_Ou_Mensal, 0)
        XLI_CONTADESPESA = 0
        XLI_CONTAATIVO = 0
        
        '
        ' - Verifica se a data da compra do bem está dentro do período a depreciar
        ' ---------------------------------------------------------------------
        If CLng(Format(XLO_PATRIMONIOS!patr_dt_compra, "yyyyMM")) <= CLng(Format(dtpMesAno.Value, "yyyyMM")) Then

            '
            ' - Rotina para checar existência do Plano de contas nos níveis superiores
            '   para que no momento da contabilização dê tudo certo.
            ' -----------------------------------------------------------------
            XLT_ACHOU = "N"
            XLT_SQL = "SELECT * FROM ConsPATComboCategoria " & _
                      "WHERE capa_cd_categoria = " & XLT_CODCATEGORIA & " AND empr_cd_empresa = " & Str(PCodEmpresa)
                        
            SubQOpenRecordset XLO_CONTAS, XLT_SQL, Estatico
            
            XLT_CATEGORIA = XLO_CONTAS!capa_tx_descricao
            XLT_MASCARA = XLO_CONTAS!capa_cd_Estruturado
            
            If Not IsNull(XLO_CONTAS!plco_cd_conta) And _
               Not IsNull(XLO_CONTAS!plco_cd_contaAtivo) Then
                XLT_ACHOU = "S"
                XLI_CONTADESPESA = XLO_CONTAS!plco_cd_conta
                XLI_CONTAATIVO = XLO_CONTAS!plco_cd_contaAtivo
            End If
            
            If XLT_ACHOU = "N" Then
            
                For XLI_X = Len(XLT_MASCARA) To 1 Step -1
                    XLT_CARACTER = Mid(XLT_MASCARA, XLI_X, 1)
                    
                    If XLT_CARACTER = "." Then
                        XLT_BUSCA = Left(XLT_MASCARA, XLI_X)
                        XLT_SQL = "SELECT * FROM ConsPATComboCategoria " & _
                                    "WHERE LEFT(capa_cd_Estruturado, " & Len(XLT_BUSCA) & ") = '" & XLT_BUSCA & "'" & _
                                    "  AND empr_cd_empresa = " & Str(PCodEmpresa) & " ORDER BY capa_cd_Estruturado"
                                    
                        SubQOpenRecordset XLO_CONTAS, XLT_SQL, Estatico
                        
                        If Not XLO_CONTAS.EOF And _
                           Not IsNull(XLO_CONTAS!plco_cd_conta) And _
                           Not IsNull(XLO_CONTAS!plco_cd_contaAtivo) Then

                            XLI_CONTADESPESA = XLO_CONTAS!plco_cd_conta
                            XLI_CONTAATIVO = XLO_CONTAS!plco_cd_contaAtivo
                            XLT_ACHOU = "S"
                            Exit For
                            
                        End If
                        
                    End If
                    
                Next
                
            End If

'            XLT_SQL = "SELECT * FROM Patrimonios WHERE patr_cd_patrimonio =" & XLT_PATRIMONIO
'            SubQOpenRecordset XLO_CONTAS, XLT_SQL, Estatico
'            If Not XLO_CONTAS.EOF And Not IsNull(XLO_CONTAS!plco_cd_conta) And Not IsNull(XLO_CONTAS!plco_cd_contaAtivo) Then
'                XLI_CONTADESPESA = XLO_CONTAS!plco_cd_conta
'                XLI_CONTAATIVO = XLO_CONTAS!plco_cd_contaAtivo
'                XLT_ACHOU = "S"
'            End If

            XLD_ULTIMADEPRECIACAO = CDate(XLO_PATRIMONIOS!patr_dt_compra)
            
            XLT_SQL = "SELECT '01/' + CONVERT(VARCHAR, MAX(depr_cd_Mes)) + '/' + CONVERT(VARCHAR, MAX(depr_cd_Ano)) UltimaDepreciacao FROM Depreciacao WHERE patr_cd_Patrimonio = '" & XLT_PATRIMONIO & "'"
            
            SubQOpenRecordset XLO_DEPRECIACAO, XLT_SQL, Estatico
            
            If Not XLO_DEPRECIACAO And Not IsNull(XLO_DEPRECIACAO!UltimaDepreciacao) Then
                XLD_ULTIMADEPRECIACAO = XLO_DEPRECIACAO!UltimaDepreciacao
            End If

            If XLT_ACHOU = "N" Then
                MsgBox "A Categoria associada ao patrimonio " & XLT_PATRIMONIO & " não possui contas associadas, logo não será gerado depreciação para este bem patrimonial.", vbCritical + vbOKOnly, "ATENÇÃO"
            Else
                If (XLF_MESESTOTAL <= 0) And (XLV_TAXA = 0) Then
                    MsgBox "O Número de meses ou a Taxa a depreciar não foi definido(a) no cadastro do Patrimônio (" & XLT_PATRIMONIO & ").", vbCritical + vbOKOnly, "ATENÇÃO"
                Else
                    'Cálculo do valor a depreciar
                    If XLT_PCR = "" Then
                        MsgBox "O Centro de Custo de Patrimônio deve ser definido para realizar a depreciação deste Bem Patrimonial (" & XLT_PATRIMONIO & ").", vbCritical + vbOKOnly, "ATENÇÃO"
                    Else
                        
                        'Quantidade de dias no mês
                        XLI_QTDDIASMES = Day(DateSerial(Year(dtpMesAno.Value), Month(dtpMesAno.Value) + 1, 1) - 1)
                        
                        'Valor diário a depreciar
                        If XLF_MESESTOTAL > 0 Then
                            XLD_DEPRECIACAODIARIA = XLI_VALORCOMPRA / DateDiff("D", CDate(XLO_PATRIMONIOS!patr_dt_compra), DateAdd("M", XLF_MESESTOTAL, CDate(XLO_PATRIMONIOS!patr_dt_compra)))
                        Else
                            XLD_DEPRECIACAODIARIA = XLI_VALORCOMPRA * (XLV_TAXA / 100) / XLI_QTDDIASMES
                        End If
                        
                        If XLI_TIPO_CALC_DEPR = 0 Then 'Cálculo da depreciação pelo número de meses

                            'XLF_VALDEPRECIACAONOMES = (XLF_VALDEPRECIAR - XLF_VALDEPRECIADO) / (XLF_MESESTOTAL - XLF_MESESDEPRECIADO)
                            
                            'Valor da depreciação calculada para o mês
                            XLF_VALDEPRECIACAONOMES = CDbl(Format(XLD_DEPRECIACAODIARIA * XLI_QTDDIASMES, "standard"))
                            
                            XLF_PERCENTPATR = (((XLF_VALDEPRECIADO + XLF_VALDEPRECIACAONOMES)) / XLI_VALORCOMPRA) * 100
                            If XLF_PERCENTPATR > 100 Then
                                XLF_VALDEPRECIACAONOMES = XLI_VALORCOMPRA - XLF_VALDEPRECIADO
                                XLF_PERCENTPATR = (((XLF_VALDEPRECIADO + XLF_VALDEPRECIACAONOMES)) / XLI_VALORCOMPRA) * 100
                            End If

                        Else 'Cálculo da depreciação através da Taxa
                            XLF_VALDEPRECIACAONOMES = XLI_VALORCOMPRA * (XLV_TAXA / 100)
                            XLF_PERCENTPATR = (((XLF_VALDEPRECIADO + XLF_VALDEPRECIACAONOMES)) / XLI_VALORCOMPRA) * 100
                            If XLF_PERCENTPATR > 100 Then
                                XLF_VALDEPRECIACAONOMES = XLI_VALORCOMPRA - XLF_VALDEPRECIADO
                                XLF_PERCENTPATR = (((XLF_VALDEPRECIADO + XLF_VALDEPRECIACAONOMES)) / XLI_VALORCOMPRA) * 100
                            End If
                        End If

                        'Pedido da APAE, se a depreciação for igual ao mês da compra
                        If Format(XLO_PATRIMONIOS!patr_dt_compra, "MMYYYY") = Format(dtpMesAno.Value, "MMYYYY") And DateDiff("D", XLO_PATRIMONIOS!patr_dt_compra, dtpMesAno) > 0 Then

                            XLI_QTDDIASRESTANTES = DateDiff("D", XLO_PATRIMONIOS!patr_dt_compra, dtpMesAno)
                            XLF_VALDEPRECIACAONOMES = CDbl(Format(XLD_DEPRECIACAODIARIA * XLI_QTDDIASRESTANTES, "standard"))
                            XLF_PERCENTPATR = (((XLF_VALDEPRECIADO + XLF_VALDEPRECIACAONOMES)) / XLI_VALORCOMPRA) * 100

                        End If
                        
                        'Se a soma da depreciacao acumulada com a última parcela for maior que o valor de compra, ajusta o valor da ultima parcela.
                        If (XLF_MESESDEPRECIADO + 1) = XLF_MESESTOTAL And (XLF_VALDEPRECIAR - (XLF_VALDEPRECIADO + XLF_VALDEPRECIACAONOMES)) < 0 Then
                            XLF_VALDEPRECIACAONOMES = XLF_VALDEPRECIACAONOMES + (XLF_VALDEPRECIAR - (XLF_VALDEPRECIADO + XLF_VALDEPRECIACAONOMES))
                        End If

                        If XLF_VALDEPRECIAR >= (XLF_VALDEPRECIADO + XLF_VALDEPRECIACAONOMES) Then
                        
                             'Gravar tabela de depreciação
                             XLT_SQL = "INSERT INTO Depreciacao (" & _
                                            "patr_cd_patrimonio, " & _
                                            "empr_cd_empresa, " & _
                                            "depr_cd_Mes, " & _
                                            "depr_cd_Ano, " & _
                                            "depr_tx_categoria, " & _
                                            "depr_vl_depreciacao, " & _
                                            "cere_cd_PCR, " & _
                                            "plco_cd_contaDespesa, " & _
                                            "plco_cd_contaAtivo) " & _
                             "VALUES('" & _
                                            XLT_PATRIMONIO & "', " & _
                                            PCodEmpresa & ", " & _
                                            Format(dtpMesAno.Value, "MM") & ", " & _
                                            Format(dtpMesAno.Value, "yyyy") & ", '" & _
                                            XLT_CATEGORIA & "', " & _
                                            Str(XLF_VALDEPRECIACAONOMES) & ", '" & _
                                            XLT_PCR & "', " & _
                                            CStr(XLI_CONTADESPESA) & ", " & _
                                            CStr(XLI_CONTAATIVO) & ")"
                                            
                            Conexao.Execute XLT_SQL
                            
                            If XLF_VALDEPRECIAR = (XLF_VALDEPRECIADO + XLF_VALDEPRECIACAONOMES) Then
                                XLT_FINAL = "S"
                            Else
                                XLT_FINAL = "N"
                            End If
                            
                            XLT_SQL = "UPDATE Patrimonios SET " & _
                                "patr_nr_QtdMeses = (patr_nr_QtdMeses + 1), " & _
                                "patr_vl_ValDepreciado = patr_vl_ValDepreciado + " & Str(XLF_VALDEPRECIACAONOMES) & ", " & _
                                "patr_tx_depreciado = '" & XLT_FINAL & "', patr_pt_PercentDepr= " & funTransfVirgPontoDouble(XLF_PERCENTPATR) & _
                                "WHERE patr_cd_patrimonio = '" & XLT_PATRIMONIO & "' AND " & _
                                "empr_cd_empresa = " & CStr(PCodEmpresa)
                                
                          Conexao.Execute XLT_SQL
                          
                       Else
                             XLT_SQL = "UPDATE Patrimonios SET " & _
                                "patr_tx_depreciado = 'S' " & _
                                "WHERE patr_cd_patrimonio = '" & XLT_PATRIMONIO & "' AND " & _
                                "empr_cd_empresa = " & CStr(PCodEmpresa)
                                
                          Conexao.Execute XLT_SQL
                          
                       End If

'                          'Gravar atualizações na tabela de patrimônios
'
'                          If XLF_VALDEPRECIAR > (XLF_VALDEPRECIADO + XLF_VALDEPRECIACAONOMES) Then
'                                XLT_FINAL = "N"
'                          Else
'                                XLT_FINAL = "S"
'                          End If

'                          XLT_SQL = "UPDATE Patrimonios SET " & _
'                                    "patr_nr_QtdMeses = (patr_nr_QtdMeses + 1), " & _
'                                    "patr_vl_ValDepreciado = patr_vl_ValDepreciado + " & Str(XLF_VALDEPRECIACAONOMES) & ", " & _
'                                    "patr_tx_depreciado = '" & XLT_FINAL & "', patr_pt_PercentDepr= " & funTransfVirgPontoDouble(XLF_PERCENTPATR) & _
'                                    "WHERE patr_cd_patrimonio = '" & XLT_PATRIMONIO & "' AND " & _
'                                    "empr_cd_empresa = " & CStr(PCodEmpresa)
'                              Conexao.Execute XLT_SQL
                    End If
                    
                End If
                
            End If

        Else
        
            If XLB_PRIMEIRAVEZ = False Then
                'Linha de código inserida em: 05/09/08 - Patrícia
                MsgBox "O patrimônio " & XLO_PATRIMONIOS!patr_cd_Patrimonio & "  não pode ser depreciado, pois o período da compra é posterior a data a depreciar.", vbInformation, "ATENÇÃO"
                
                If MsgBox("Deseja ignorar essa mensagem para as próximas ocorrências ?", vbInformation + vbYesNo, "Informação") <> vbNo Then
                    XLB_PRIMEIRAVEZ = True
                End If
                
            End If
            
        End If
        
        XLO_PATRIMONIOS.MoveNext
        
    Loop
    
    'Pegar o número do Lote e Lancamento para cadastrar no mesmo lote do dia
    'Origem = PD - Patrimonio Depreciação
    Dim XLI_LOTE As Long
    Dim XLI_LANCAMENTO As Long
    Dim XLT_HISTORICO As String

    'XLD_COMPETENCIA = CVDate(Format(dtpMesAno.Value, "DD/MM/YYYY"))    'Alterado em 25/09/08 - Patrícia. Anterior: XLD_COMPETENCIA = CVDate("01/" & Format(dtpMesAno.Value, "MM/yyyy"))
    XLI_MES = Val(Format(dtpMesAno.Value, "MM"))    'Alterado em 25/09/08 - Patrícia. Anterior: XLD_COMPETENCIA = CVDate("01/" & Format(dtpMesAno.Value, "MM/yyyy"))
    XLI_ANO = Val(Format(dtpMesAno.Value, "YYYY"))  'Alterado em 25/09/08 - Patrícia. Anterior: XLD_COMPETENCIA = CVDate("01/" & Format(dtpMesAno.Value, "MM/yyyy"))

    XLT_SQL = "SELECT * FROM Lancamentos " & _
              "WHERE MONTH(lanc_dt_data) = " & XLI_MES & " AND YEAR(lanc_dt_data) = " & XLI_ANO & _
                    " AND lanc_tx_origem = 'PD' AND " & _
                    "empr_cd_empresa = " & PCodEmpresa & _
             " ORDER BY lanc_nr_lote DESC, lanc_cd_lanc DESC"
             
    SubQOpenRecordset XLO_CHECAGEM, XLT_SQL, Estatico

    If XLO_CHECAGEM.EOF Then
        XLI_LOTE = (FunDefinirUltimoLote(XLD_COMPETENCIA))
        XLI_LANCAMENTO = 0
    Else
        XLI_LOTE = XLO_CHECAGEM!lanc_nr_lote
        XLI_LANCAMENTO = XLO_CHECAGEM!lanc_cd_lanc
    End If
    
    XLO_CHECAGEM.Close
    
    'Gravação dos registros de depreciação na tabela de Lançamentos da contabilidade
    XLT_SQL = "SELECT * FROM ConsPATDepreciacao " & _
              "WHERE depr_cd_ano = " & Format(dtpMesAno.Value, "yyyy") & " AND " & _
                    "depr_cd_mes = " & Format(dtpMesAno.Value, "MM") & " AND " & _
                    "empr_cd_empresa = " & PCodEmpresa & _
             " ORDER BY depr_tx_categoria"
             
    SubQOpenRecordset XLO_CHECAGEM, XLT_SQL, Estatico
    
    XGT_SQL = "SELECT patr_cd_Patrimonio, plco_cd_ContaReceitaDiferida, plco_cd_ContaReceitaConvenio, patr_tx_NotaFiscal, patr_dt_compra, focl_tx_RazaoSocial " & _
    "FROM Patrimonios " & _
    "INNER JOIN CategoriaPatrimonio ON CategoriaPatrimonio.capa_cd_Categoria = Patrimonios.capa_cd_categoria " & _
    "INNER JOIN CategoriaPatrimonioPlanoContas ON CategoriaPatrimonioPlanoContas.capa_cd_Categoria = CategoriaPatrimonio.capa_cd_Categoria " & _
    "    AND CategoriaPatrimonioPlanoContas.empr_cd_Empresa = Patrimonios.empr_cd_Empresa " & _
    "LEFT JOIN FornClientes ON FornClientes.focl_cd_FornCli = Patrimonios.focl_cd_FornCli " & _
    "WHERE plco_cd_ContaReceitaDiferida IS NOT NULL AND plco_cd_ContaReceitaConvenio IS NOT NULL AND Patrimonios.empr_cd_Empresa = " & PCodEmpresa
    
    SubQOpenRecordset XLO_CATEGORIA, XGT_SQL, Estatico
    
    Dim XLB_ACHOU As Boolean
    XLB_ACHOU = False
    
    Do While Not XLO_CHECAGEM.EOF
    
        XLI_LANCAMENTO = XLI_LANCAMENTO + 1
        XLT_HISTORICO = "DEPRECIACAO MENSAL DE " & UCase(XLO_CHECAGEM!depr_tx_categoria) & "-" & Trim(XLO_CHECAGEM!patr_cd_Patrimonio)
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
                        FunNuloData(XLD_COMPETENCIA, NomeSgbd) & ", " & _
                        XLI_LOTE & "," & _
                        XLI_LANCAMENTO & "," & _
                        PCodEmpresa & ",'" & _
                        XLO_CHECAGEM!plco_cd_ContaDespesa & "'," & _
                        XLO_CHECAGEM!cere_cd_pcr & ", '" & _
                        XLO_CHECAGEM!plco_cd_contaAtivo & "', " & _
                        "Null" & ", " & _
                        FunTrataFloat(XLO_CHECAGEM!Depreciacao) & ", '" & _
                        XLT_HISTORICO & "', '" & _
                        "PD" & "','" & _
                         XLO_CHECAGEM!patr_cd_Patrimonio & "'" & _
                        ")"
                        'Alteração em 05/09/08 - Patrícia.Linha de código anterior: XLT_PATRIMONIO & "')" - Linha de código atual:XLO_CHECAGEM!patr_cd_Patrimonio & "'"
        
        Conexao.Execute XLT_SQL
        
        'Cássio Medeiros 20/10/2016
        'Apropriação da receita referente a patrimônios adquiridos com recursos públicos
        If Not XLO_CATEGORIA.EOF Then
            XLO_CATEGORIA.MoveFirst
        
            XLB_ACHOU = False
            
            While Not XLO_CATEGORIA.EOF
            
                If XLO_CATEGORIA!patr_cd_Patrimonio = XLO_CHECAGEM!patr_cd_Patrimonio And XLB_ACHOU = False Then
                
                    XLI_LANCAMENTO = XLI_LANCAMENTO + 1
                    XLT_HISTORICO = "APROPRIACAO DA RECEITA REFERENTE A PATRIMONIOS ADQUIRIDOS COM RECURSOS PUBLICOS, " & UCase(XLO_CHECAGEM!depr_tx_categoria) & ", N. DO BP " & Trim(XLO_CHECAGEM!patr_cd_Patrimonio)
                    If Not IsNull(XLO_CATEGORIA!focl_tx_RazaoSocial) Then XLT_HISTORICO = XLT_HISTORICO & ", FORNECEDOR " & XLO_CATEGORIA!focl_tx_RazaoSocial
                    If Not IsNull(XLO_CATEGORIA!patr_tx_NotaFiscal) Then XLT_HISTORICO = XLT_HISTORICO & ", NOTA FISCAL " & XLO_CATEGORIA!patr_tx_NotaFiscal
                    If Not IsNull(XLO_CATEGORIA!patr_dt_compra) Then XLT_HISTORICO = XLT_HISTORICO & ", DATA DE AQUISICAO " & Format(XLO_CATEGORIA!patr_dt_compra, "DD/MM/YYYY")
                    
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
                                    FunNuloData(XLD_COMPETENCIA, NomeSgbd) & ", " & _
                                    XLI_LOTE & "," & _
                                    XLI_LANCAMENTO & "," & _
                                    PCodEmpresa & ",'" & _
                                    XLO_CATEGORIA!plco_cd_ContaReceitaDiferida & "'," & _
                                    "Null" & ", '" & _
                                    XLO_CATEGORIA!plco_cd_ContaReceitaConvenio & "', '" & _
                                    XLO_CHECAGEM!cere_cd_pcr & "', " & _
                                    FunTrataFloat(XLO_CHECAGEM!Depreciacao) & ", '" & _
                                    XLT_HISTORICO & "', '" & _
                                    "PD" & "','" & _
                                     XLO_CHECAGEM!patr_cd_Patrimonio & "'" & _
                                    ")"
                                                        
                    Conexao.Execute XLT_SQL
                    
                    XLB_ACHOU = True
                    
                End If
                
                XLO_CATEGORIA.MoveNext
                
            Wend
            
            XLO_CATEGORIA.MoveFirst
        
        End If
        
        XLO_CHECAGEM.MoveNext
    Loop
    
    '
    ' - Encerra o bloco de transação
    ' -------------------------------------------------------------------------
    Conexao.CommitTrans
    
    Me.MousePointer = vbDefault
    
    MsgBox "Depreciação realizada com sucesso!", vbInformation, "ATENÇÃO"
    Call CmdDesisteDEP_Click
    
    Exit Sub

TrataErro:

     Conexao.RollbackTrans
     Me.MousePointer = vbDefault
     MsgBox Err.Description, vbCritical, "ERRO"
    
End Sub


Private Sub CmdConfirmar_Click()
  Dim XLO_CODIGO As New ADODB.Recordset
  Dim XLT_SQL As String
   
  Conexao.BeginTrans
  
  XLT_SQL = "SELECT patr_cd_Patrimonio FROM Patrimonios WHERE" & _
    " patr_cd_Patrimonio = '" & MskCodNovo.Text & "'" & _
    " AND empr_cd_empresa =" & PCodEmpresa & ""
    
  SubQOpenRecordset XLO_CODIGO, XLT_SQL, Estatico
  
  If Not XLO_CODIGO.EOF Then
    MsgBox "Este código de Patrimônio já existe!", vbCritical, "ATENÇÃO"
    MskCodNovo.SetFocus
    Conexao.RollbackTrans
    Exit Sub
  Else
    XLO_CODIGO.Close
    Conexao.Execute "UPDATE Patrimonios SET patr_cd_Patrimonio='" & MskCodNovo.Text & "'" & _
                    " WHERE patr_cd_Patrimonio ='" & adodc1.Recordset!patr_cd_Patrimonio & "'" & _
                    " AND empr_cd_empresa = " & PCodEmpresa & ""
  End If
  
  Conexao.CommitTrans
  adodc1.Recordset.Requery adCmdText
  
  Call CmdRetornar_Click
End Sub

Private Sub CmdDepreciacao_Click()

    If Not FunVerifica_Permissao("Depreciacao", 1) Then Exit Sub
    
    Call SubDesabilitaBotoes
    PanDepreciacao.Visible = True
    PanDepreciacao.Left = Int((TDBGrid1.Width - PanDepreciacao.Width) / 2)
    PanDepreciacao.Top = Int((TDBGrid1.Height - PanDepreciacao.Height) / 2)
    dtpMesAno.Value = Format(Now, "MM/yyyy")
    dtpMesAno.SetFocus
    
End Sub

Private Sub CmdDesisteDEP_Click()
    
    Call SubHabilitaBotoes
    PanDepreciacao.Visible = False
End Sub

Private Sub cmdExcluirAnexo_Click()

    If Not FunVerifica_Permissao(Me.Name, 4) Then Exit Sub
    
    Dim XLI_BOOKMARK As Integer
    Dim XLI_HOUVEERRO As Integer
    Dim XLT_SQL As String
    Dim XLO_VERIFICACAO As New ADODB.Recordset

    On Error GoTo TrataErro
     
    If MsgBox("Confirma Remoção do Anexo?", vbCritical + vbYesNo, "CUIDADO") = vbNo Then
      Exit Sub
    End If
    
    Me.MousePointer = vbHourglass
    
    Conexao.BeginTrans
    Conexao.Execute "UPDATE Patrimonios SET patr_im_Anexo = NULL WHERE patr_cd_patrimonio = '" & adodc1.Recordset.Fields("patr_cd_patrimonio") & "'"
    Conexao.CommitTrans

    subrecarregadadosNV adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL

    TDBGrid1.SetFocus
    TelaCadPatrimonio.MousePointer = vbDefault
    Exit Sub

TrataErro:
    MsgBox Err.Number, vbCritical, "ERRO"

End Sub

Private Sub cmdExport_Click()
    Dim sLine As String
    Dim tmpFile As String
    Dim outFile As String
    Dim i As Integer
    
    ' Sets the Dialog Title to Save File
    CommonDialog1.DialogTitle = "Salvar arquivo"

    ' Sets the File List box to Text File and All Files
    CommonDialog1.Filter = "Arquivo CSV (*.csv)|*.csv"

    ' Set the default files type to Text File
    CommonDialog1.FilterIndex = 1

    ' Sets the flags - Hide Read only, prompt to overwrite, and path must exist
    CommonDialog1.Flags = cdlOFNHideReadOnly + cdlOFNOverwritePrompt + cdlOFNPathMustExist

    ' Set dialog box so an error occurs if the dialogbox is cancelled
    CommonDialog1.CancelError = True

    ' Enables error handling to catch cancel error
    On Error Resume Next
    ' display the dialog box
    CommonDialog1.ShowSave
    If Err Then
        ' This code runs if the dialog was cancelled
        Exit Sub
    End If
    
    'Call your export function
    outFile = CommonDialog1.FileName
    tmpFile = outFile & ".tmp"
    
    TDBGrid1.ExportToDelimitedFile tmpFile, , ";"
 
    Close tmpFile
    
    'Now use this to add the Headers (to a new file)
    Open tmpFile For Input As #1
    Open outFile For Output As #2
 
    'Write Headers
    For i = 0 To TDBGrid1.Columns.Count - 1
         If i = 0 And TDBGrid1.Columns(i).Visible Then
             sLine = Chr(34) & TDBGrid1.Columns(i).Caption & Chr(34)
         ElseIf TDBGrid1.Columns(i).Visible Then
             sLine = sLine & ";" & Chr(34) & TDBGrid1.Columns(i).Caption & Chr(34)
         End If
    Next
 
    Print #2, sLine

     'Write contents of original file
    Do Until EOF(1)
         Line Input #1, sLine
         Print #2, sLine
    Loop
 
    Close #1
    Close #2
 
    Kill tmpFile
          
    Screen.MousePointer = vbDefault
    
    MsgBox "Total exportado: " & adodc1.Recordset.RecordCount & " registros", vbInformation, "Informação"
End Sub

Private Sub CmdPreventiva_Click()
  
  If Not FunVerifica_Permissao("TelaMovPrevPatrimonio", 1) Then Exit Sub
  
  XOrigem = "TelaCadPatrimonio"
  xChave = adodc1.Recordset.Fields("patr_cd_patrimonio")
  XGT_CODIGO = adodc1.Recordset.Fields("patr_cd_patrimonio")
  TelaMovPrevPatrimonio.Show
  
End Sub

Private Sub CmdRemoverFiltro_Click()
    
    Dim XLI_FIL As Integer
    
    SubDesabilitaBotoes

    Set Formulario = TelaCadPatrimonio
    subTelaValoresGlobais "P"
    TelaFiltro.Show 1 'Mostra a tela de filtros no modo modal
    subTelaValoresGlobais "G"
    
    If Filtrou = True Then
        XLI_FIL = ContFil
        subContaReg adodc1
        subrecarregadadosNV adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
        ContFil = XLI_FIL
    End If

    SubHabilitaBotoes
    
    If FunTabelaVazia(adodc1) Then
       CmdAlterar.Enabled = False
       CmdExcluir.Enabled = False
       CmdOrdem.Enabled = False
    End If
    
    TDBGrid1.SetFocus

End Sub

Private Sub CmdRemoverFiltro_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Mostra os filtros ativos da tabela"
End Sub

Private Sub CmdAlterar_Click()
    
    If Not FunVerifica_Permissao(Me.Name, 3) Then Exit Sub
    
    On Error GoTo TrataErro
    
    TelaCadPatrimonio.MousePointer = vbHourglass
    XInserir = "A"
    Chave = adodc1.Recordset.Fields("patr_cd_patrimonio")
    SubDesabilitaBotoes
    FrmCadPatrimonio.Show 1
    subrecarregadadosNV adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
    SubHabilitaBotoes
    cboLocalizar.BoundText = Chave
    If Not IsNull(cboLocalizar.SelectedItem) Then adodc1.Recordset.bookmark = cboLocalizar.SelectedItem
    TelaCadPatrimonio.MousePointer = vbDefault
    
Exit Sub
TrataErro:
    
    MsgBox Err.Description, vbCritical, "ERRO"
    
End Sub

Private Sub cmdImprimir_Click()
  Call subImprimeListagemGRID(1, TDBGrid1.PrintInfo, "Listagem de Patrimonios")
End Sub

Private Sub CmdImprimir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Imprime os dados da tabela"
End Sub

Private Sub CmdRetornar_Click()
  
  PanBotoes.Enabled = True
  TDBGrid1.Enabled = True
  PanAlterarCodigo.Visible = False
  
End Sub

Private Sub CmdSair_Click()
    
    MdiPrincipal.MousePointer = vbDefault
    Unload Me
    
End Sub

Private Sub CmdSair_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Retorna à tela principal"
End Sub
Private Sub CmdOrdem_Click()
    
    SubDesabilitaBotoes
    Set Formulario = TelaCadPatrimonio
    subTelaValoresGlobais "P"
    TelaOrdem.Show 1
    subTelaValoresGlobais "G"
    SubHabilitaBotoes
    
    lblLocalizar.Caption = "Localizar " & xLocalDescricao & ": "
    cboLocalizar.ListField = xLocalCampo
    cboLocalizar.Text = ""
    
    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus
    
End Sub

Private Sub CmdOrdem_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Ordena os registros atuais da tabela"
End Sub

Private Sub CmdExcluir_Click()
        
    If Not FunVerifica_Permissao(Me.Name, 4) Then Exit Sub
    
    Dim XLI_BOOKMARK As Integer
    Dim XLI_HOUVEERRO As Integer
    Dim XLT_SQL As String
    Dim XLO_VERIFICACAO As New ADODB.Recordset

    On Error GoTo TrataErro
    
    SubDesabilitaBotoes
    
    XLT_SQL = "SELECT * FROM Lancamentos WHERE " & _
      " lanc_cd_Patrimonio = '" & adodc1.Recordset!patr_cd_Patrimonio & "'" & _
      " AND (lanc_tx_Origem='PD' OR lanc_tx_Origem='PT' OR lanc_tx_Origem='PS')"
      
    SubQOpenRecordset XLO_VERIFICACAO, XLT_SQL, Estatico
    
    If Not XLO_VERIFICACAO.EOF Then
      MsgBox "Existem lançamentos de depreciação, transferência, descarte ou venda na Contabilidade para este patrimônio!", vbCritical, "ATENÇÃO"
      SubHabilitaBotoes
      Exit Sub
    End If
    
    If MsgBox("Todos os dados referentes a este Patrimonio serão perdidos. Confirma Remoção do Registro ?", vbCritical + vbYesNo, "CUIDADO") = vbNo Then
      SubHabilitaBotoes
      Exit Sub
    End If
    
    Me.MousePointer = vbHourglass
    
    Conexao.BeginTrans
    Conexao.Execute "DELETE FROM Patrimonios WHERE patr_cd_patrimonio = '" & adodc1.Recordset.Fields("patr_cd_patrimonio") & "'"
    Conexao.CommitTrans

    XLI_BOOKMARK = TDBGrid1.bookmark
    FRM_QUANTID = funOperacaoQuantid("-")
    subrecarregadadosNV adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
    If Not adodc1.Recordset.EOF Then
      If XLI_BOOKMARK <= adodc1.Recordset.RecordCount Then
        TDBGrid1.bookmark = XLI_BOOKMARK
      Else
        TDBGrid1.bookmark = XLI_BOOKMARK - 1
      End If
    End If
   
    cboLocalizar.Text = ""
    SubHabilitaBotoes

    TDBGrid1.SetFocus
    TelaCadPatrimonio.MousePointer = vbDefault
    Exit Sub

TrataErro:
    MsgBox Err.Number, vbCritical, "ERRO"
    
End Sub

Private Sub CmdExcluir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Remove da tabela o registro selecionado"
End Sub
Private Sub CmdInserir_Click()
    
    If Not FunVerifica_Permissao(Me.Name, 2) Then Exit Sub

    Dim XLI_CONT As Integer
    
    Me.MousePointer = vbHourglass
    XInserir = "I"
    Chave = -1
    SubDesabilitaBotoes
    FrmCadPatrimonio.Show 1
    
    If xChave <> -1 Then
      subrecarregadadosNV adodc1, FRM_ORDEM, "patr_cd_patrimonio", "patr_cd_patrimonio", FRM_FILTROATUAL
      
      For XLI_CONT = 1 To FrmCadPatrimonio.QuantidadeInserida
        FRM_QUANTID = funOperacaoQuantid("+")
      Next
      
      MdiPrincipal.BarraStatus.Panels(3).Text = Str(TDBGrid1.ApproxCount) + "/" + Str(Quantid)
        
      cboLocalizar.BoundText = Chave
      If Not IsNull(cboLocalizar.SelectedItem) Then
        adodc1.Recordset.bookmark = cboLocalizar.SelectedItem
      End If
    End If
    SubHabilitaBotoes
    Me.MousePointer = vbDefault

End Sub

Private Sub CmdInserir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Insere um novo registro na tabela"
End Sub

Private Sub CmdVisualizarExterno_Click()
On Error GoTo TrataErro
    
    Dim XLO_RS As ADODB.Recordset
    Dim XLO_MSSTREAM As ADODB.Stream
    'caminho As String
    'caminho = CurDir
    
    SubQOpenRecordset XLO_RS, "SELECT patr_im_Anexo FROM Patrimonios WHERE patr_cd_patrimonio = '" & Trim(TDBGrid1.Columns("Código").Value) & "' AND empr_cd_empresa = " & PCodEmpresa, Estatico
    
    If Not XLO_RS.EOF And Not IsNull(XLO_RS!patr_im_Anexo) Then
        
        DlgAbrirFigura.Item(0).DialogTitle = "Salvar anexo em PDF"
        DlgAbrirFigura.Item(0).InitDir = Rep_Documents()
        DlgAbrirFigura.Item(0).Filter = "Arquivo PDF(*.pdf)|*.pdf"
        
        DlgAbrirFigura.Item(0).Flags = cdlOFNFileMustExist + cdlOFNHideReadOnly + cdlOFNLongNames + cdlOFNExplorer
        DlgAbrirFigura.Item(0).CancelError = True
        'DlgAbrirFigura.ShowSave
        'DlgAbrirFigura.Item(0).FileName = "C:\Users\vinicius.nobre\Desktop\NotaFiscal.pdf"
        DlgAbrirFigura.Item(0).FileName = App.Path & "\NotaFiscal_" & Trim(Str(Format(DateTime.Now, "ddmmyyyy"))) & ".pdf"
    
    
        If DlgAbrirFigura.Item(0).FileName <> "" Then
        
            Set XLO_MSSTREAM = New ADODB.Stream
            XLO_MSSTREAM.Type = adTypeBinary
            XLO_MSSTREAM.Open
            XLO_MSSTREAM.Write XLO_RS.Fields("patr_im_Anexo").Value
            XLO_MSSTREAM.SaveToFile DlgAbrirFigura.Item(0).FileName, adSaveCreateOverWrite

            'If MsgBox("Arquivo salvo com sucesso em: " & DlgAbrirFigura.FileName & vbCrLf & "Abrir o arquivo?", vbYesNo + vbQuestion, "Pergunta") = vbYes Then
               ' AbreArquivo DlgAbrirFigura.FileName
               
               With FrmVisPDF.AcroPDF1
               
                .ToolTipText = "Nota Fiscal"
                .src = DlgAbrirFigura.Item(0).FileName
        
                End With
                
                FrmVisPDF.Top = True
                FrmVisPDF.Show 1
                Kill DlgAbrirFigura.Item(0).FileName
                FrmVisPDF.AcroPDF1.src = ""
                
           ' End If
        End If
    Else
       MsgBox "Não há arquivo anexado a esse registro.", vbInformation, "Informação"
    End If
    
    DlgAbrirFigura.Item(0).FileName = ""
    
    Exit Sub
TrataErro:
    MsgBox "Erro. Entre em contato com suporte", vbCritical, "Erro"
End Sub

Private Sub Form_Activate()
  
    Set Formulario = TelaCadPatrimonio
    
    subManutencaoJanelasAtivas "I", "TelaCadPatrimonio"
    
    SubHabilitaBotoes
    
    If Not PRIMEIRAVEZ Then
      subTelaValoresGlobais "P"
    Else
      xQuantANT = Quantid
      xNumRegANT = Quantid
    End If
    
    PRIMEIRAVEZ = False
    
End Sub

Private Sub Form_Load()
    
    Set Formulario = TelaCadPatrimonio
    
    Call subAjustaTelaLoc
    
    subManutencaoJanelasAtivas "I", Me.Caption
        
    'XGT_SQL = "SELECT *,(select cere_tx_descricao from centroResultados where cere_cd_pcr = p1.cere_cd_pcr) as cere_tx_descricao, (SELECT focl_tx_Fantasia FROM FornClientes WHERE focl_cd_FornCli = p1.focl_cd_FornCli) as focl_tx_fantasia FROM patrimonios p1 WHERE empr_cd_empresa = " & PCodEmpresa
    XGT_SQL = "SELECT * FROM conspatpatrimonio WHERE empr_cd_empresa = " & PCodEmpresa
    subCarregaDadosNV adodc1, "Patrimonios", "patr_cd_patrimonio", _
                        "patr_cd_patrimonio patr_tx_descricao", _
                        XGT_SQL
                        
    'Indica que não há WHERE no select da função acima
    'se houver então filtra_especial = True
    filtra_especial = True

    SubHabilitaBotoes
    
    subTelaValoresGlobais "G"
    PRIMEIRAVEZ = True
End Sub

Private Sub Form_Unload(Cancel As Integer)
    
    MdiPrincipal.BarraStatus.Panels(3).Text = ""
    MdiPrincipal.BarraStatus.Panels(1).Text = ""
    subManutencaoJanelasAtivas "R", "TelaCadPatrimonio"
    
End Sub

Private Sub TDBGrid1_DblClick()
   
   If adodc1.Recordset.RecordCount <> 0 Then
        CmdAlterar_Click
    End If
    
End Sub

Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
  
  cboLocalizar.Text = ""
  If Button = 2 And CmdInserir.Caption = "&Inserir" Then  'Verifica se o botão da direita foi pressionado
        Set Formulario = TelaCadPatrimonio
        subTelaValoresGlobais "P"
        FunExecutaFiltro adodc1, Formulario, x
        subTelaValoresGlobais "G"
    End If
    
    SubHabilitaBotoes
    
    If FunTabelaVazia(adodc1) = True Then
       CmdAlterar.Enabled = False
       CmdExcluir.Enabled = False
       CmdOrdem.Enabled = False
    End If
    
End Sub

Private Sub subAjustaTelaNV()
  If (Me.Width >= 9180) And (Me.Height >= 5025) Then
    TDBGrid1.Height = Me.ScaleHeight - PanBotoes.Height
  Else
    If Me.Width < 9180 Then
      Me.Width = 9180
    Else
      Me.Height = 5025
    End If
  End If
End Sub

Private Sub TDBGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    
    If Not (TDBGrid1.EOF) Then
        If adodc1.Recordset.Fields("patr_tx_Deprecia") = "S" Then
            CmdDepreciacao.Enabled = True
        Else
            CmdDepreciacao.Enabled = False
        End If
    End If
End Sub

Private Sub TDBGrid1_SelChange(Cancel As Integer)

    Dim XLD_TOTALSELECAO As Variant
    Dim i As Integer

    i = 0
    
    XLD_TOTALSELECAO = 0
       
    If TDBGrid1.SelRange Then
        If TDBGrid1.SelStartCol = TDBGrid1.SelEndCol And (TDBGrid1.SelEndCol = 6 Or TDBGrid1.SelEndCol = 7) Then
        
            For i = 0 To TDBGrid1.SelBookmarks.Count - 1 Step 1
            
                If (TDBGrid1.Columns(TDBGrid1.SelEndCol).CellValue(TDBGrid1.SelBookmarks(i))) <> "" Then
                    XLD_TOTALSELECAO = XLD_TOTALSELECAO + (TDBGrid1.Columns(TDBGrid1.SelEndCol).CellValue(TDBGrid1.SelBookmarks(i)))
                End If
            Next
            
            MsgBox "Total selecionado: R$ " & Format(CStr(XLD_TOTALSELECAO), "0.00"), vbInformation, "Seleção"
        End If
    End If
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



