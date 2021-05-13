VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "tdbg7.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form FrmMovPreventivaPatrimonio 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastro de Preventivas dos Patrimônios"
   ClientHeight    =   5325
   ClientLeft      =   195
   ClientTop       =   1365
   ClientWidth     =   9360
   FillColor       =   &H000000FF&
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5325
   ScaleWidth      =   9360
   Begin MSAdodcLib.Adodc DatPatrimonio 
      Height          =   330
      Left            =   4620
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
   Begin VB.CommandButton CmdInserirPreventiva 
      BackColor       =   &H00000000&
      Caption         =   "Ú"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Symbol"
         Size            =   8.25
         Charset         =   2
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   3660
      TabIndex        =   2
      Top             =   2760
      Width           =   690
   End
   Begin VB.CommandButton CmdRemoverPreventiva 
      BackColor       =   &H00000000&
      Caption         =   "Ù"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Symbol"
         Size            =   8.25
         Charset         =   2
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   4440
      TabIndex        =   3
      Top             =   2760
      Width           =   690
   End
   Begin TrueDBGrid70.TDBGrid GrdPrev2 
      Height          =   1785
      Left            =   0
      TabIndex        =   4
      ToolTipText     =   "Preencha os dados do grid"
      Top             =   3120
      Width           =   9345
      _ExtentX        =   16484
      _ExtentY        =   3149
      _LayoutType     =   4
      _RowHeight      =   17
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Código"
      Columns(0).DataField=   ""
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Manutenção"
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Valor"
      Columns(2).DataField=   ""
      Columns(2).NumberFormat=   "Standard"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Serviço"
      Columns(3).DataField=   ""
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Última Manutenção"
      Columns(4).DataField=   ""
      Columns(4).NumberFormat=   "dd/mm/yy"
      Columns(4).EditMask=   "##/##/##"
      Columns(4).EditMaskUpdate=   -1  'True
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Próxima Manutenção"
      Columns(5).DataField=   ""
      Columns(5).NumberFormat=   "dd/mm/yy"
      Columns(5).EditMask=   "##/##/##"
      Columns(5).EditMaskUpdate=   -1  'True
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Periodicidade"
      Columns(6).DataField=   ""
      Columns(6).NumberFormat=   "General Number"
      Columns(6).EditMask=   "####"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   7
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   4
      Splits(0).RecordSelectorWidth=   503
      Splits(0).AllowColMove=   -1  'True
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=7"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=1826"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1746"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=74000"
      Splits(0)._ColumnProps(6)=   "Column(0).Visible=0"
      Splits(0)._ColumnProps(7)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(9)=   "Column(1).Width=4948"
      Splits(0)._ColumnProps(10)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(11)=   "Column(1)._WidthInPix=4868"
      Splits(0)._ColumnProps(12)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(13)=   "Column(1).AllowSizing=0"
      Splits(0)._ColumnProps(14)=   "Column(1)._ColStyle=74257"
      Splits(0)._ColumnProps(15)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(16)=   "Column(1).FetchStyle=1"
      Splits(0)._ColumnProps(17)=   "Column(1).AllowFocus=0"
      Splits(0)._ColumnProps(18)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(19)=   "Column(1)._MinWidth=80"
      Splits(0)._ColumnProps(20)=   "Column(2).Width=1191"
      Splits(0)._ColumnProps(21)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(22)=   "Column(2)._WidthInPix=1111"
      Splits(0)._ColumnProps(23)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(24)=   "Column(2)._ColStyle=74258"
      Splits(0)._ColumnProps(25)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(26)=   "Column(2).FetchStyle=1"
      Splits(0)._ColumnProps(27)=   "Column(2).AllowFocus=0"
      Splits(0)._ColumnProps(28)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(29)=   "Column(2)._MinWidth=80"
      Splits(0)._ColumnProps(30)=   "Column(3).Width=1270"
      Splits(0)._ColumnProps(31)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(32)=   "Column(3)._WidthInPix=1191"
      Splits(0)._ColumnProps(33)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(34)=   "Column(3)._ColStyle=74000"
      Splits(0)._ColumnProps(35)=   "Column(3).Visible=0"
      Splits(0)._ColumnProps(36)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(37)=   "Column(3).AllowFocus=0"
      Splits(0)._ColumnProps(38)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(39)=   "Column(4).Width=3096"
      Splits(0)._ColumnProps(40)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(41)=   "Column(4)._WidthInPix=3016"
      Splits(0)._ColumnProps(42)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(43)=   "Column(4)._ColStyle=66065"
      Splits(0)._ColumnProps(44)=   "Column(4).WrapText=1"
      Splits(0)._ColumnProps(45)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(46)=   "Column(5).Width=3360"
      Splits(0)._ColumnProps(47)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(48)=   "Column(5)._WidthInPix=3281"
      Splits(0)._ColumnProps(49)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(50)=   "Column(5)._ColStyle=66065"
      Splits(0)._ColumnProps(51)=   "Column(5).WrapText=1"
      Splits(0)._ColumnProps(52)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(53)=   "Column(6).Width=2223"
      Splits(0)._ColumnProps(54)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(55)=   "Column(6)._WidthInPix=2143"
      Splits(0)._ColumnProps(56)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(57)=   "Column(6)._ColStyle=66066"
      Splits(0)._ColumnProps(58)=   "Column(6).WrapText=1"
      Splits(0)._ColumnProps(59)=   "Column(6).Order=7"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   3
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      DataMode        =   4
      DefColWidth     =   0
      HeadLines       =   1
      FootLines       =   1
      MultipleLines   =   0
      CellTipsWidth   =   0
      DeadAreaBackColor=   12632256
      RowDividerColor =   12632256
      RowSubDividerColor=   12632256
      DirectionAfterEnter=   1
      MaxRows         =   250000
      _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
      _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=0,.valignment=0,.bgcolor=&H80000005&"
      _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
      _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
      _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bgcolor=&H8000000E&,.fgcolor=&H0&,.bold=0"
      _StyleDefs(7)   =   ":id=1,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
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
      _StyleDefs(24)  =   "Splits(0).Style:id=21,.parent=1,.valignment=2,.wraptext=-1"
      _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=80,.parent=4"
      _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=22,.parent=2"
      _StyleDefs(27)  =   "Splits(0).FooterStyle:id=23,.parent=3"
      _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=24,.parent=5"
      _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=76,.parent=6,.bgcolor=&H8000000D&"
      _StyleDefs(30)  =   "Splits(0).EditorStyle:id=75,.parent=7"
      _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=77,.parent=8,.bgcolor=&H0&"
      _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=78,.parent=9"
      _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=79,.parent=10"
      _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=81,.parent=11"
      _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=82,.parent=12"
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=16,.parent=21,.locked=-1"
      _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=13,.parent=22"
      _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=14,.parent=23"
      _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=15,.parent=75"
      _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=32,.parent=21,.alignment=2,.locked=-1"
      _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=22,.alignment=2,.bold=-1"
      _StyleDefs(42)  =   ":id=29,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(43)  =   ":id=29,.fontname=MS Sans Serif"
      _StyleDefs(44)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=23"
      _StyleDefs(45)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=75"
      _StyleDefs(46)  =   "Splits(0).Columns(2).Style:id=86,.parent=21,.alignment=1,.valignment=2"
      _StyleDefs(47)  =   ":id=86,.wraptext=-1,.locked=-1"
      _StyleDefs(48)  =   "Splits(0).Columns(2).HeadingStyle:id=83,.parent=22,.alignment=2,.bold=-1"
      _StyleDefs(49)  =   ":id=83,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(50)  =   ":id=83,.fontname=MS Sans Serif"
      _StyleDefs(51)  =   "Splits(0).Columns(2).FooterStyle:id=84,.parent=23"
      _StyleDefs(52)  =   "Splits(0).Columns(2).EditorStyle:id=85,.parent=75"
      _StyleDefs(53)  =   "Splits(0).Columns(3).Style:id=50,.parent=21,.locked=-1"
      _StyleDefs(54)  =   "Splits(0).Columns(3).HeadingStyle:id=47,.parent=22"
      _StyleDefs(55)  =   "Splits(0).Columns(3).FooterStyle:id=48,.parent=23"
      _StyleDefs(56)  =   "Splits(0).Columns(3).EditorStyle:id=49,.parent=75"
      _StyleDefs(57)  =   "Splits(0).Columns(4).Style:id=20,.parent=21,.alignment=2,.locked=0"
      _StyleDefs(58)  =   "Splits(0).Columns(4).HeadingStyle:id=17,.parent=22,.alignment=2,.bold=-1"
      _StyleDefs(59)  =   ":id=17,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(60)  =   ":id=17,.fontname=MS Sans Serif"
      _StyleDefs(61)  =   "Splits(0).Columns(4).FooterStyle:id=18,.parent=23"
      _StyleDefs(62)  =   "Splits(0).Columns(4).EditorStyle:id=19,.parent=75"
      _StyleDefs(63)  =   "Splits(0).Columns(5).Style:id=28,.parent=21,.alignment=2"
      _StyleDefs(64)  =   "Splits(0).Columns(5).HeadingStyle:id=25,.parent=22,.alignment=2,.bold=-1"
      _StyleDefs(65)  =   ":id=25,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(66)  =   ":id=25,.fontname=MS Sans Serif"
      _StyleDefs(67)  =   "Splits(0).Columns(5).FooterStyle:id=26,.parent=23"
      _StyleDefs(68)  =   "Splits(0).Columns(5).EditorStyle:id=27,.parent=75"
      _StyleDefs(69)  =   "Splits(0).Columns(6).Style:id=46,.parent=21,.alignment=1"
      _StyleDefs(70)  =   "Splits(0).Columns(6).HeadingStyle:id=43,.parent=22,.alignment=2,.bold=-1"
      _StyleDefs(71)  =   ":id=43,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(72)  =   ":id=43,.fontname=MS Sans Serif"
      _StyleDefs(73)  =   "Splits(0).Columns(6).FooterStyle:id=44,.parent=23"
      _StyleDefs(74)  =   "Splits(0).Columns(6).EditorStyle:id=45,.parent=75"
      _StyleDefs(75)  =   "Named:id=33:Normal"
      _StyleDefs(76)  =   ":id=33,.parent=0"
      _StyleDefs(77)  =   "Named:id=34:Heading"
      _StyleDefs(78)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(79)  =   ":id=34,.wraptext=-1"
      _StyleDefs(80)  =   "Named:id=35:Footing"
      _StyleDefs(81)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(82)  =   "Named:id=36:Selected"
      _StyleDefs(83)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(84)  =   "Named:id=37:Caption"
      _StyleDefs(85)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(86)  =   "Named:id=38:HighlightRow"
      _StyleDefs(87)  =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
      _StyleDefs(88)  =   "Named:id=39:EvenRow"
      _StyleDefs(89)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(90)  =   "Named:id=40:OddRow"
      _StyleDefs(91)  =   ":id=40,.parent=33"
      _StyleDefs(92)  =   "Named:id=41:RecordSelector"
      _StyleDefs(93)  =   ":id=41,.parent=34"
      _StyleDefs(94)  =   "Named:id=42:FilterBar"
      _StyleDefs(95)  =   ":id=42,.parent=33"
   End
   Begin MSMask.MaskEdBox MskPatrimonio 
      Height          =   315
      Left            =   1080
      TabIndex        =   0
      Top             =   60
      Width           =   1155
      _ExtentX        =   2037
      _ExtentY        =   556
      _Version        =   393216
      MaxLength       =   20
      PromptChar      =   " "
   End
   Begin TrueDBGrid70.TDBGrid GrdPrev1 
      Height          =   1845
      Left            =   0
      TabIndex        =   8
      Top             =   780
      Width           =   9345
      _ExtentX        =   16484
      _ExtentY        =   3254
      _LayoutType     =   4
      _RowHeight      =   16
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Código"
      Columns(0).DataField=   ""
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Manutenção"
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Valor"
      Columns(2).DataField=   ""
      Columns(2).NumberFormat=   "Standard"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Serviço"
      Columns(3).DataField=   ""
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   4
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).Locked=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   503
      Splits(0).AllowColMove=   -1  'True
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=4"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=65808"
      Splits(0)._ColumnProps(6)=   "Column(0).Visible=0"
      Splits(0)._ColumnProps(7)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(9)=   "Column(1).Width=5054"
      Splits(0)._ColumnProps(10)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(11)=   "Column(1)._WidthInPix=4974"
      Splits(0)._ColumnProps(12)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(13)=   "Column(1).AllowSizing=0"
      Splits(0)._ColumnProps(14)=   "Column(1)._ColStyle=66064"
      Splits(0)._ColumnProps(15)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(16)=   "Column(1).FetchStyle=1"
      Splits(0)._ColumnProps(17)=   "Column(1).AllowFocus=0"
      Splits(0)._ColumnProps(18)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(19)=   "Column(1)._MinWidth=80"
      Splits(0)._ColumnProps(20)=   "Column(2).Width=1296"
      Splits(0)._ColumnProps(21)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(22)=   "Column(2)._WidthInPix=1217"
      Splits(0)._ColumnProps(23)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(24)=   "Column(2)._ColStyle=74258"
      Splits(0)._ColumnProps(25)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(26)=   "Column(2).FetchStyle=1"
      Splits(0)._ColumnProps(27)=   "Column(2).AllowFocus=0"
      Splits(0)._ColumnProps(28)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(29)=   "Column(2)._MinWidth=80"
      Splits(0)._ColumnProps(30)=   "Column(3).Width=2725"
      Splits(0)._ColumnProps(31)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(32)=   "Column(3)._WidthInPix=2646"
      Splits(0)._ColumnProps(33)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(34)=   "Column(3)._ColStyle=66064"
      Splits(0)._ColumnProps(35)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(36)=   "Column(3).Order=4"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   3
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      DataMode        =   4
      DefColWidth     =   0
      HeadLines       =   1
      FootLines       =   1
      MultipleLines   =   0
      CellTipsWidth   =   0
      DeadAreaBackColor=   12632256
      RowDividerColor =   12632256
      RowSubDividerColor=   12632256
      DirectionAfterEnter=   1
      MaxRows         =   250000
      _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
      _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=0,.valignment=0,.bgcolor=&H80000005&"
      _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
      _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
      _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bgcolor=&H8000000E&,.fgcolor=&H0&,.bold=0"
      _StyleDefs(7)   =   ":id=1,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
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
      _StyleDefs(24)  =   "Splits(0).Style:id=21,.parent=1,.valignment=2,.wraptext=-1"
      _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=80,.parent=4"
      _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=22,.parent=2"
      _StyleDefs(27)  =   "Splits(0).FooterStyle:id=23,.parent=3"
      _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=24,.parent=5"
      _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=76,.parent=6,.bgcolor=&H8000000D&"
      _StyleDefs(30)  =   "Splits(0).EditorStyle:id=75,.parent=7"
      _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=77,.parent=8,.bgcolor=&H0&"
      _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=78,.parent=9"
      _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=79,.parent=10"
      _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=81,.parent=11"
      _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=82,.parent=12"
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=16,.parent=21"
      _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=13,.parent=22"
      _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=14,.parent=23"
      _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=15,.parent=75"
      _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=32,.parent=21,.alignment=0"
      _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=22,.alignment=2,.bold=-1"
      _StyleDefs(42)  =   ":id=29,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(43)  =   ":id=29,.fontname=MS Sans Serif"
      _StyleDefs(44)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=23"
      _StyleDefs(45)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=75"
      _StyleDefs(46)  =   "Splits(0).Columns(2).Style:id=86,.parent=21,.alignment=1,.valignment=2"
      _StyleDefs(47)  =   ":id=86,.wraptext=-1,.locked=-1"
      _StyleDefs(48)  =   "Splits(0).Columns(2).HeadingStyle:id=83,.parent=22,.alignment=2,.bold=-1"
      _StyleDefs(49)  =   ":id=83,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(50)  =   ":id=83,.fontname=MS Sans Serif"
      _StyleDefs(51)  =   "Splits(0).Columns(2).FooterStyle:id=84,.parent=23"
      _StyleDefs(52)  =   "Splits(0).Columns(2).EditorStyle:id=85,.parent=75"
      _StyleDefs(53)  =   "Splits(0).Columns(3).Style:id=20,.parent=21"
      _StyleDefs(54)  =   "Splits(0).Columns(3).HeadingStyle:id=17,.parent=22,.alignment=2,.bold=-1"
      _StyleDefs(55)  =   ":id=17,.fontsize=825,.italic=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(56)  =   ":id=17,.fontname=MS Sans Serif"
      _StyleDefs(57)  =   "Splits(0).Columns(3).FooterStyle:id=18,.parent=23"
      _StyleDefs(58)  =   "Splits(0).Columns(3).EditorStyle:id=19,.parent=75"
      _StyleDefs(59)  =   "Named:id=33:Normal"
      _StyleDefs(60)  =   ":id=33,.parent=0"
      _StyleDefs(61)  =   "Named:id=34:Heading"
      _StyleDefs(62)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(63)  =   ":id=34,.wraptext=-1"
      _StyleDefs(64)  =   "Named:id=35:Footing"
      _StyleDefs(65)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(66)  =   "Named:id=36:Selected"
      _StyleDefs(67)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(68)  =   "Named:id=37:Caption"
      _StyleDefs(69)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(70)  =   "Named:id=38:HighlightRow"
      _StyleDefs(71)  =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
      _StyleDefs(72)  =   "Named:id=39:EvenRow"
      _StyleDefs(73)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(74)  =   "Named:id=40:OddRow"
      _StyleDefs(75)  =   ":id=40,.parent=33"
      _StyleDefs(76)  =   "Named:id=41:RecordSelector"
      _StyleDefs(77)  =   ":id=41,.parent=34"
      _StyleDefs(78)  =   "Named:id=42:FilterBar"
      _StyleDefs(79)  =   ":id=42,.parent=33"
   End
   Begin Threed.SSCommand CmdGravar 
      Height          =   330
      Left            =   2340
      TabIndex        =   5
      Top             =   4980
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
      Left            =   5160
      TabIndex        =   6
      Top             =   4980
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
   Begin MSDataListLib.DataCombo CboPatrimonios 
      Bindings        =   "FrmPreventivaPatrimonio.frx":0000
      Height          =   315
      Left            =   2340
      TabIndex        =   1
      Top             =   60
      Width           =   7005
      _ExtentX        =   12356
      _ExtentY        =   556
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "patr_tx_Especificacao"
      BoundColumn     =   "patr_cd_Patrimonio"
      Text            =   "CboPatrimonio"
   End
   Begin VB.Label LblPreventivasPatrimonio 
      Caption         =   "Preventivas do Patrimônio"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   240
      Left            =   60
      TabIndex        =   10
      Top             =   2820
      Width           =   2400
   End
   Begin VB.Label LblPreventivas 
      Caption         =   "Preventivas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   240
      Left            =   60
      TabIndex        =   9
      Top             =   480
      Width           =   1140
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
      Left            =   60
      TabIndex        =   7
      Top             =   120
      Width           =   960
   End
End
Attribute VB_Name = "FrmMovPreventivaPatrimonio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim VFV_PREV1 As New XArray
Dim VFV_PREV2 As New XArray
Dim XLB_EDIT As Boolean
Private XLI_QTDINSERIDOS As Integer 'Registra quantos registros foram inseridos

Property Get QuantidadeInserida()

  QuantidadeInserida = XLI_QTDINSERIDOS

End Property

Function FunChecarCampos()

  Dim XLI_CONT As Integer
  Dim XLB_ACHOU As Boolean
  
  FunChecarCampos = True
  XLB_ACHOU = False
  If IsEmpty(VFV_PREV2(0, 0)) Then
     MsgBox "Nenhuma preventiva foi selecionada para este patrimônio!", vbCritical, "ATENÇÃO"
     FunChecarCampos = False
     Exit Function
  End If
  
  For XLI_CONT = 0 To GrdPrev2.ApproxCount - 1
    If VFV_PREV2(XLI_CONT, 5) = "" Then
      XLB_ACHOU = True
    End If
  Next
  If XLB_ACHOU = True Then
    MsgBox "Existe preventiva com a data da próxima manutenção sem preencher!", vbCritical, "ATENÇÃO"
    FunChecarCampos = False
    Exit Function
  End If
  
  For XLI_CONT = 0 To GrdPrev2.ApproxCount - 1
    If IsDate(VFV_PREV2(XLI_CONT, 4)) Then
      If CDate(VFV_PREV2(XLI_CONT, 4)) < datPatrimonio.Recordset!patr_dt_compra Then
        XLB_ACHOU = True
      End If
    End If
  Next
  If XLB_ACHOU = True Then
    MsgBox "Existe preventiva com a data da última manutençao" & vbCrLf & _
      "menor que a data da compra do patrimônio(" & _
      Format(datPatrimonio.Recordset!patr_dt_compra, "dd/mm/yy") & ")!", vbCritical, "ATENÇÃO"
    FunChecarCampos = False
    Exit Function
  End If
    
  For XLI_CONT = 0 To GrdPrev2.ApproxCount - 1
    If IsDate(VFV_PREV2(XLI_CONT, 5)) Then
      If CDate(VFV_PREV2(XLI_CONT, 5)) < datPatrimonio.Recordset!patr_dt_compra Then
        XLB_ACHOU = True
      End If
    End If
  Next
  If XLB_ACHOU = True Then
    MsgBox "Existe preventiva com a data da próxima manutençao" & vbCrLf & _
      "menor que a data da compra do patrimônio(" & _
      Format(datPatrimonio.Recordset!patr_dt_compra, "dd/mm/yy") & ")!", vbCritical, "ATENÇÃO"
    FunChecarCampos = False
    Exit Function
  End If
  
  For XLI_CONT = 0 To GrdPrev2.ApproxCount - 1
    If IsDate(VFV_PREV2(XLI_CONT, 4)) Then
      If CDate(VFV_PREV2(XLI_CONT, 5)) < CDate(VFV_PREV2(XLI_CONT, 4)) Then
        XLB_ACHOU = True
      End If
    End If
  Next
  If XLB_ACHOU = True Then
    MsgBox "Existe preventiva com a data da próxima manutenção menor que a da última!", vbCritical, "ATENÇÃO"
    FunChecarCampos = False
    Exit Function
  End If

End Function

Sub SubRetiraPreventivas()

  Dim XLI_CONT1 As Integer 'Contador para percorrer o vetor1
  Dim XLI_CONT2 As Integer 'Contador para percorrer o vetor2
    
  'Quando carrega as preventivas do patrimonio no grid2, é preciso retirar as
  'preventivas do grid1 que estão contidas no grid2
  
  XLI_CONT2 = 0
  While XLI_CONT2 < GrdPrev2.ApproxCount
    XLI_CONT1 = 0
    While XLI_CONT1 < GrdPrev1.ApproxCount
      'Compara o código da manutenção preventiva entre os dois vetores
      If VFV_PREV1(XLI_CONT1, 0) = VFV_PREV2(XLI_CONT2, 0) Then
        VFV_PREV1.Delete 1, XLI_CONT1
        XLI_CONT1 = GrdPrev1.ApproxCount + 1
      End If
      XLI_CONT1 = XLI_CONT1 + 1
    Wend
    XLI_CONT2 = XLI_CONT2 + 1
  Wend
  GrdPrev1.ReBind
    
End Sub

Private Sub CboPatrimonios_Change()

  Dim XLT_SQL As String
  
  If CboPatrimonios.Text <> "" Then
    datPatrimonio.Recordset.bookmark = CboPatrimonios.SelectedItem
    MskPatrimonio.Text = CboPatrimonios.BoundText
    
    XLT_SQL = " SELECT * FROM ManuPreventiva WHERE NOT EXISTS " & _
              " (SELECT mapr_cd_ManuPreventiva FROM PrevPatrimonio " & _
              " WHERE PrevPatrimonio.mapr_cd_ManuPreventiva = ManuPreventiva.mapr_cd_ManuPreventiva " & _
              " AND patr_cd_Patrimonio='" & CboPatrimonios.BoundText & "')"
    
    subCarregaVetor XLT_SQL, Array("mapr_cd_ManuPreventiva", "mapr_tx_Descricao", "mapr_vl_Valor", "mapr_tx_Servico"), VFV_PREV1, GrdPrev1
    subCarregaVetor "SELECT * FROM ConsPATPreventivasPatrimonios WHERE empr_cd_empresa=" & PCodEmpresa & " AND patr_cd_Patrimonio='" & MskPatrimonio.Text & "'", Array("mapr_cd_ManuPreventiva", "mapr_tx_Descricao", "mapr_vl_Valor", "mapr_tx_Servico", "prpa_dt_UltimaManu", "prpa_dt_ProximaManu", "prpa_nr_Periodicidade"), VFV_PREV2, GrdPrev2
    'Call SubRetiraPreventivas
    
    CmdInserirPreventiva.Enabled = True
    CmdRemoverPreventiva.Enabled = True
  Else
    CmdInserirPreventiva.Enabled = False
    CmdRemoverPreventiva.Enabled = False
        
    VFV_PREV1.ReDim 0, 0, 0, GrdPrev1.Columns.Count - 1
    GrdPrev1.ReBind
    VFV_PREV2.ReDim 0, 0, 0, GrdPrev2.Columns.Count - 1
    GrdPrev2.ReBind
  End If
  
End Sub

Private Sub CmdDesistir_Click()
  
  Unload Me
  
End Sub

Private Sub CmdGravar_Click()
  
  If FunChecarCampos Then
  
    Conexao.Execute "DELETE FROM PrevPatrimonio WHERE empr_cd_Empresa=" & PCodEmpresa & " AND " & _
       "patr_cd_Patrimonio='" & MskPatrimonio.Text & "'"
    
    'Lembrar que a coluna 3(servico) está oculta no grid
    subGravaVetor "PrevPatrimonio", "mapr_cd_ManuPreventiva,prpa_dt_UltimaManu,prpa_dt_ProximaManu,prpa_nr_Periodicidade,empr_cd_Empresa, patr_cd_Patrimonio", Array("N", "D", "D", "N", "N", "T"), 4, Array(0, 4, 5, 6), PCodEmpresa & ",'" & MskPatrimonio.Text & "'", VFV_PREV2, GrdPrev2
    Chave = MskPatrimonio.Text
    
    Unload Me
  End If
  
End Sub

Private Sub CmdInserirPreventiva_Click()

  If Not IsEmpty(VFV_PREV1(0, 0)) Then
    XLI_QTDINSERIDOS = XLI_QTDINSERIDOS + 1
    subInsereRegistroVetor Array(GrdPrev1.Columns("Código"), GrdPrev1.Columns("Manutenção"), GrdPrev1.Columns("Valor"), GrdPrev1.Columns("Serviço"), "", "", "0"), VFV_PREV2, GrdPrev2
    subRemoveRegistroVetor VFV_PREV1, GrdPrev1
  End If

End Sub

Private Sub CmdRemoverPreventiva_Click()
  
  If Not IsEmpty(VFV_PREV2(0, 0)) Then
    XLI_QTDINSERIDOS = XLI_QTDINSERIDOS - 1
    subInsereRegistroVetor Array(GrdPrev2.Columns("Código"), GrdPrev2.Columns("Manutenção"), GrdPrev2.Columns("Valor"), GrdPrev2.Columns("Serviço")), VFV_PREV1, GrdPrev1
    subRemoveRegistroVetor VFV_PREV2, GrdPrev2
  End If
  
End Sub

Private Sub Form_Load()
  
  subConectarControleDadosNV datPatrimonio, "SELECT patr_cd_Patrimonio, empr_cd_Empresa, capa_cd_categoria, focl_cd_FornCli, patr_tx_especificacao, patr_tx_status, patr_dt_compra, patr_nr_garantia, cere_cd_Pcr, patr_vl_compra, patr_dt_Cadastro, patr_nr_MesesDep, patr_nr_QtdMeses, patr_vl_ValDepreciado, patr_tx_Depreciado, patr_tx_deprecia, patr_tx_observacao, patr_pt_TaxaDep, patr_tx_Taxa_Ou_Mensal, patr_pt_PercentDepr, patr_tx_NumSerie, patr_tx_NotaFiscal, patr_dt_VendaDescarte FROM Patrimonios WHERE empr_cd_Empresa=" & PCodEmpresa & " ORDER BY patr_tx_Especificacao", Estatico
  XLI_QTDINSERIDOS = 0
  
  If XInserir = "A" Then
    Me.Caption = "Alteração de Preventivas dos Patrimônios"
    CboPatrimonios.BoundText = Chave
    MskPatrimonio.Enabled = False
    CboPatrimonios.Enabled = False
  End If
  
  If XGT_CODIGO <> "" Then
    CboPatrimonios.BoundText = XGT_CODIGO
    MskPatrimonio.Enabled = False
    CboPatrimonios.Enabled = False
  End If
 
End Sub

Private Sub Form_Unload(Cancel As Integer)
  
  subManutencaoJanelasAtivas "R", "FrmMovPreventivaPatrimonio"
  
End Sub

Private Sub GrdPrev2_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
  
  If ColIndex = 4 Then
    If GrdPrev2.Columns(4).Text <> "" Then
      If FunVerificaData(GrdPrev2.Columns(4).Text) = 0 Then
        GrdPrev2.Columns(4).Text = ""
      End If
    End If
  End If
  
End Sub

Private Sub GrdPrev2_ColEdit(ByVal ColIndex As Integer)
  
  XLB_EDIT = True
  
End Sub

Private Sub GrdPrev2_LostFocus()
  
  If XLB_EDIT = True Then
    GrdPrev2.Update
    XLB_EDIT = False
  End If
  
End Sub

Private Sub GrdPrev2_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
  
  If XLB_EDIT = True Then
    GrdPrev2.Update
    XLB_EDIT = False
  End If
  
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
