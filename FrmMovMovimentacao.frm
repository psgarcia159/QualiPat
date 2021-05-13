VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form FrmMovMovimentacao 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastro de Movimentação"
   ClientHeight    =   5610
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9450
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5610
   ScaleWidth      =   9450
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Caption         =   "Destino"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1320
      Left            =   60
      TabIndex        =   15
      Top             =   2560
      Width           =   9255
      Begin MSMask.MaskEdBox mskCCDestino 
         Height          =   330
         Left            =   2100
         TabIndex        =   16
         Top             =   240
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   582
         _Version        =   393216
         MaxLength       =   20
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         PromptChar      =   " "
      End
      Begin MSDataListLib.DataCombo cboCCDestino 
         Bindings        =   "FrmMovMovimentacao.frx":0000
         Height          =   330
         Left            =   3300
         TabIndex        =   17
         Top             =   240
         Width           =   5775
         _ExtentX        =   10186
         _ExtentY        =   582
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "DESCCOMBO"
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
      Begin MSAdodcLib.Adodc datCCDestino 
         Height          =   330
         Left            =   9240
         Top             =   240
         Visible         =   0   'False
         Width           =   1245
         _ExtentX        =   2196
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
         Caption         =   "datCCDestino"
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
      Begin MSDataListLib.DataCombo CboCategoriaDestino 
         Bindings        =   "FrmMovMovimentacao.frx":001B
         DataSource      =   "DatPcr"
         Height          =   330
         Left            =   3300
         TabIndex        =   22
         Top             =   720
         Width           =   5775
         _ExtentX        =   10186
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
      Begin MSMask.MaskEdBox MskCategoriaDestino 
         Height          =   315
         Left            =   2085
         TabIndex        =   23
         Top             =   750
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   556
         _Version        =   393216
         PromptChar      =   " "
      End
      Begin MSAdodcLib.Adodc datCategoriaDestino 
         Height          =   330
         Left            =   9240
         Top             =   720
         Visible         =   0   'False
         Width           =   1200
         _ExtentX        =   2117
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
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Categoria:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   960
         TabIndex        =   24
         Top             =   795
         Width           =   1020
      End
      Begin VB.Label lblCCDestino 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Centro de Custo:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   600
         TabIndex        =   18
         Top             =   300
         Width           =   1395
      End
   End
   Begin VB.Frame FraCC 
      Caption         =   "Origem"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1285
      Left            =   60
      TabIndex        =   13
      Top             =   1200
      Width           =   9255
      Begin MSAdodcLib.Adodc datCCOrigem 
         Height          =   330
         Left            =   9360
         Top             =   240
         Visible         =   0   'False
         Width           =   1200
         _ExtentX        =   2117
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
         Caption         =   "datCCOrigem"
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
      Begin MSMask.MaskEdBox mskCCOrigem 
         Height          =   330
         Left            =   2100
         TabIndex        =   4
         Top             =   300
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   582
         _Version        =   393216
         Enabled         =   0   'False
         MaxLength       =   20
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         PromptChar      =   " "
      End
      Begin MSDataListLib.DataCombo cboCCOrigem 
         Bindings        =   "FrmMovMovimentacao.frx":003D
         Height          =   330
         Left            =   3300
         TabIndex        =   5
         Top             =   300
         Width           =   5775
         _ExtentX        =   10186
         _ExtentY        =   582
         _Version        =   393216
         Enabled         =   0   'False
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "DESCCOMBO"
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
      Begin MSDataListLib.DataCombo CboCategoria 
         Bindings        =   "FrmMovMovimentacao.frx":0057
         DataSource      =   "DatPcr"
         Height          =   330
         Left            =   3300
         TabIndex        =   19
         Top             =   735
         Width           =   5775
         _ExtentX        =   10186
         _ExtentY        =   582
         _Version        =   393216
         Enabled         =   0   'False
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
         Left            =   2100
         TabIndex        =   20
         Top             =   750
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   556
         _Version        =   393216
         Enabled         =   0   'False
         PromptChar      =   " "
      End
      Begin MSAdodcLib.Adodc datCategoria 
         Height          =   330
         Left            =   9360
         Top             =   720
         Visible         =   0   'False
         Width           =   1200
         _ExtentX        =   2117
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
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Categoria:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   980
         TabIndex        =   21
         Top             =   795
         Width           =   1020
      End
      Begin VB.Label lblCCOrigem 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Centro de Custo:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   610
         TabIndex        =   14
         Top             =   360
         Width           =   1395
      End
   End
   Begin VB.Frame FraPatrimonio 
      Height          =   1095
      Left            =   60
      TabIndex        =   10
      Top             =   0
      Width           =   9255
      Begin VB.TextBox txtPatrimDesc 
         BackColor       =   &H00FFFFFF&
         Enabled         =   0   'False
         Height          =   795
         Left            =   5040
         TabIndex        =   3
         Top             =   180
         Width           =   4095
      End
      Begin MSDataListLib.DataCombo cboPatrimonio 
         Bindings        =   "FrmMovMovimentacao.frx":0072
         Height          =   315
         Left            =   2880
         TabIndex        =   1
         Top             =   240
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         ListField       =   "patr_cd_patrimonio"
         Text            =   ""
      End
      Begin MSComCtl2.DTPicker dtpDtMov 
         Height          =   315
         Left            =   1530
         TabIndex        =   2
         Top             =   660
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CustomFormat    =   "dd/MM/yy"
         Format          =   80871427
         CurrentDate     =   37722
      End
      Begin MSAdodcLib.Adodc datPatrimonio 
         Height          =   330
         Left            =   5580
         Top             =   480
         Visible         =   0   'False
         Width           =   2085
         _ExtentX        =   3678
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
      Begin MSMask.MaskEdBox txtPatrimonio 
         Height          =   330
         Left            =   1560
         TabIndex        =   0
         Top             =   240
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   582
         _Version        =   393216
         MaxLength       =   20
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         PromptChar      =   " "
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Movimentaçao:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   120
         TabIndex        =   12
         Top             =   720
         Width           =   1305
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Patrimônio:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   450
         TabIndex        =   11
         Top             =   300
         Width           =   975
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Descrição"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   60
      TabIndex        =   9
      Top             =   3950
      Width           =   9255
      Begin VB.TextBox txtDescricao 
         Height          =   555
         Left            =   195
         TabIndex        =   6
         Top             =   300
         Width           =   8850
      End
   End
   Begin VB.CommandButton CmdSair 
      Caption         =   "&Sair"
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
      Left            =   8100
      TabIndex        =   8
      Top             =   5100
      Width           =   1215
   End
   Begin VB.CommandButton CmdGravar 
      Caption         =   "&Gravar"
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
      Left            =   6720
      TabIndex        =   7
      Top             =   5100
      Width           =   1215
   End
End
Attribute VB_Name = "FrmMovMovimentacao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim XFD_DATAMINIMA As Date



Private Sub cboCCDestino_Change()

  If cboCCDestino.Text <> "" Then
    datCCDestino.Recordset.bookmark = cboCCDestino.SelectedItem
    If datCCDestino.Recordset.Fields("cere_tx_tipo") <> "A" Then
        MsgBox "O Centro de Custo deve ser analítico", vbCritical, "Centro de Custo inválido"
        cboCCDestino.BoundText = mskCCDestino.Text
        cboCCDestino.SetFocus
        Exit Sub
    End If
    mskCCDestino.PromptInclude = False
    mskCCDestino.Text = cboCCDestino.BoundText
    mskCCDestino.PromptInclude = True
  End If
  
End Sub

Private Sub cboCCDestino_LostFocus()
  
  If cboCCDestino.Text <> "" Then
    datCCDestino.Recordset.bookmark = cboCCDestino.SelectedItem
    If datCCDestino.Recordset.Fields("cere_tx_tipo") <> "A" Then
        MsgBox "O Centro de Custo deve ser analítico", vbCritical, "Centro de Custo inválido"
        cboCCDestino.BoundText = mskCCDestino.Text
        cboCCDestino.SetFocus
        Exit Sub
    End If
    mskCCDestino.PromptInclude = False
    mskCCDestino.Text = cboCCDestino.BoundText
    mskCCDestino.PromptInclude = True
  End If
  
End Sub

Private Sub cboCCOrigem_LostFocus()
  If cboCCOrigem.Text <> "" Then
    datCCOrigem.Recordset.bookmark = cboCCOrigem.SelectedItem
    If datCCOrigem.Recordset.Fields("cere_tx_tipo") <> "A" Then
        MsgBox "O Centro de Custo deve ser analítico", vbCritical, "Centro de Custo inválido"
'        cboPcrDebito.BoundText = mskPcrDebito.Text
        cboCCOrigem.SetFocus
        Exit Sub
    End If
    mskCCOrigem.PromptInclude = False
    mskCCOrigem.Text = cboCCOrigem.BoundText
    mskCCOrigem.PromptInclude = False
  End If
End Sub

Private Sub CboPatrimonio_Change()
  Dim XLO_RSDATA As ADODB.Recordset
  Dim XLT_SQL As String
        
    If cboPatrimonio.Text = "" Or Not IsNumeric(cboPatrimonio.Text) Then
        txtPatrimDesc.Text = ""
        cboCCOrigem.Text = ""
        mskCCOrigem.PromptInclude = False
        mskCCOrigem.Text = ""
        mskCCOrigem.PromptInclude = True
        Exit Sub
        
    End If
    
    DatPatrimonio.Recordset.Find ("patr_cd_Patrimonio = " & cboPatrimonio.Text)

    If Not DatPatrimonio.Recordset.EOF Then
               
        txtPatrimonio.Text = cboPatrimonio.Text
        txtPatrimDesc.Text = DatPatrimonio.Recordset("patr_tx_especificacao").Value
        cboCCOrigem.Text = DatPatrimonio.Recordset("cere_tx_descricao").Value
        mskCCOrigem.PromptInclude = False
        mskCCOrigem.Text = DatPatrimonio.Recordset("cere_cd_estruturado").Value
        mskCCOrigem.PromptInclude = True
        mskCCOrigem_LostFocus
        MskCategoria.PromptInclude = False
        
        If Not IsNull(DatPatrimonio.Recordset("capa_cd_Estruturado").Value) Then
            MskCategoria.Text = DatPatrimonio.Recordset("capa_cd_Estruturado").Value
            MskCategoria_LostFocus
        Else
            CboCategoria.Text = ""
            MskCategoria.PromptInclude = False
            MskCategoria.Text = ""
            MskCategoria.PromptInclude = True
        End If
        
        If XInserir = "I" Then
            Set XLO_RSDATA = Conexao.Execute( _
            "SELECT Max(pamo_dt_movimentacao) AS Data " & _
            "FROM PatrMovimentacao " & _
            "WHERE patr_cd_patrimonio = '" & cboPatrimonio.Text & "' ")
            If IsNull(XLO_RSDATA("Data").Value) Then
                XFD_DATAMINIMA = 0
            Else
                XFD_DATAMINIMA = XLO_RSDATA("Data").Value
                dtpDtMov.Value = XFD_DATAMINIMA
            End If
        End If
    Else
        DatPatrimonio.Recordset.MoveFirst
        txtPatrimDesc.Text = ""
        cboCCOrigem.Text = ""
        mskCCOrigem.PromptInclude = False
        mskCCOrigem.Text = ""
        mskCCOrigem.PromptInclude = True
    End If
    
End Sub

Private Sub CmdGravar_Click()
  Dim XLO_RSFECHAMENTO As New ADODB.Recordset
    
  If cboPatrimonio.BoundText = "" Then
    MsgBox "O patrimônio deve ser informado!", vbCritical, "ATENÇÃO"
    Exit Sub
  End If
  
  If XGB_PQUALICONT = True Then
    If FunObrigatorioCBO(cboCCDestino, " Um Centro de Custo de Destino deve ser definido") Then Exit Sub
  End If
  
  'Verifica se o mês para a data do registro está fechado
  SubQOpenRecordset XLO_RSFECHAMENTO, "SELECT * FROM Fechamento WHERE fech_dt_Mes = " & FunNuloData(dtpDtMov.Value, NomeSgbd) & " AND fech_tx_Status = 'F' AND empr_cd_empresa = " & PCodEmpresa & "", "Estatico"
  
  'Verifica se o mês para a data de transferência está fechado
  If Not XLO_RSFECHAMENTO.EOF And PCliente = "APAE" Then
    MsgBox "Não é possível realizar esse movimento, o mês referente à data de transferência está fechado.", vbInformation, "INFORMAÇÃO"
    XLO_RSFECHAMENTO.Close
    Exit Sub
  End If
  XLO_RSFECHAMENTO.Close
  
  If XInserir = "I" Then
    If funInserirMovimentacao Then
      XGB_RESPOSTA = True
    Else
      XGB_RESPOSTA = False
    End If
  Else
    If funAlterarMovimentacao Then
      XGB_RESPOSTA = True
    Else
      XGB_RESPOSTA = False
    End If
  End If
  Unload Me

End Sub

Private Sub CmdSair_Click()
  
  XGB_RESPOSTA = False
  Unload Me
  
End Sub



Private Sub dtpDtMov_LostFocus()
  If dtpDtMov.Value < XFD_DATAMINIMA Then
    MsgBox "A data da movimentação não pode ser anterior à última movimentação deste patrimônio", _
      vbCritical, "Data Inválida"
    dtpDtMov.SetFocus
  End If
End Sub

Private Sub Form_Load()
  
  Dim XLO_RSMOV As ADODB.Recordset, XLO_RSDATA As ADODB.Recordset
  
  subConectarControleDadosNV DatPatrimonio, "SELECT * FROM ConsPATComboPatrimonio " & _
    "WHERE empr_cd_empresa = " & PCodEmpresa & _
    " ORDER BY patr_cd_Patrimonio", Estatico
  
  subConectarControleDadosNV datCCOrigem, _
    "SELECT * FROM ConsGENCRcomboAtivoInativo WHERE empr_cd_empresa = " & PCodEmpresa & _
    " ORDER BY cere_cd_estruturado", Estatico
  
  subConectarControleDadosNV datCCDestino, _
    "SELECT * FROM ConsGENCRcomboAtivoInativo WHERE empr_cd_empresa = " & PCodEmpresa & _
    " ORDER BY cere_cd_estruturado", Estatico
    
  subConectarControleDadosNV datCategoria, "SELECT * FROM ConsPATComboCategoria WHERE empr_cd_empresa = " & PCodEmpresa & "AND capa_tx_tipo='A' ORDER BY capa_tx_Descricao", Estatico
  subConectarControleDadosNV datCategoriaDestino, "SELECT * FROM ConsPATComboCategoria WHERE empr_cd_empresa = " & PCodEmpresa & "AND capa_tx_tipo='A' ORDER BY capa_tx_Descricao", Estatico
  
  mskCCOrigem.Mask = pPCRmascara
  mskCCDestino.Mask = pPCRmascara
  
  If XInserir = "I" Then
    XFD_DATAMINIMA = 0
    dtpDtMov.Value = Now
  Else
  
    Set XLO_RSMOV = Conexao.Execute( _
      "SELECT * FROM ConsPATMovimentacao WHERE pamo_cd_movimentacao = " & xChave)
    dtpDtMov.Value = XLO_RSMOV("pamo_dt_movimentacao").Value
    txtDescricao.Text = XLO_RSMOV("pamo_tx_descricao").Value
    cboPatrimonio.Text = XLO_RSMOV("patr_cd_patrimonio").Value
    CboPatrimonio_Change
    cboPatrimonio.Enabled = False
    
    'Identificando a data mínima que o usuário pode alterar
    Set XLO_RSDATA = Conexao.Execute( _
      "SELECT Max(pamo_dt_movimentacao) AS Data " & _
      "FROM PatrMovimentacao " & _
      "WHERE patr_cd_patrimonio = '" & cboPatrimonio.Text & "' " & _
      "  AND pamo_cd_movimentacao < " & xChave)
    If IsNull(XLO_RSDATA("Data").Value) Then
      XFD_DATAMINIMA = 0
    Else
      XFD_DATAMINIMA = XLO_RSDATA("Data").Value
'      dtpDtMov.Value = XFD_DATAMINIMA
    End If
    
    mskCCOrigem.PromptInclude = False
    mskCCOrigem.Text = XLO_RSMOV("CodCROrigem").Value
    mskCCOrigem.PromptInclude = True
    mskCCOrigem_LostFocus
    mskCCDestino.PromptInclude = False
    mskCCDestino.Text = XLO_RSMOV("CodCRDestino").Value
    mskCCDestino.PromptInclude = True
    mskCCDestino_LostFocus
    If Not IsNull(XLO_RSMOV("CodCategoriaOrigem").Value) Then
        MskCategoria.PromptInclude = False
        MskCategoria.Text = XLO_RSMOV("CodEstruturadoCatOrigem").Value
        MskCategoria.PromptInclude = True
        MskCategoria_LostFocus
    End If
    If Not IsNull(XLO_RSMOV("CodCategoriaDestino").Value) Then
        MskCategoriaDestino.PromptInclude = False
        MskCategoriaDestino.Text = XLO_RSMOV("CodEstruturadoCatDestino").Value
        MskCategoriaDestino.PromptInclude = True
        MskCategoriaDestino_LostFocus
    End If
    
  End If

End Sub

Private Sub Form_Unload(Cancel As Integer)
    subManutencaoJanelasAtivas "R", "FrmMovMovimentacao"

End Sub

Private Sub mskCCDestino_LostFocus()
  mskCCDestino.PromptInclude = False
  If mskCCDestino.Text = "" Then
    cboCCDestino.Text = ""
  Else
    mskCCDestino.PromptInclude = True
    cboCCDestino.BoundText = mskCCDestino.Text
    If cboCCDestino.Text = "" Then
        MsgBox "Não existe item do Centro de Custo com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
        'FrmMovMovimentacao.mskCCDestino.SetFocus
        Exit Sub
    End If
    datCCDestino.Recordset.bookmark = cboCCDestino.SelectedItem
  End If
  mskCCDestino.PromptInclude = True
End Sub

Private Sub mskCCOrigem_LostFocus()
  mskCCOrigem.PromptInclude = False
  If mskCCOrigem.Text = "" Then
    cboCCOrigem.Text = ""
  Else
    mskCCOrigem.PromptInclude = True
    cboCCOrigem.BoundText = mskCCOrigem.Text
    If cboCCOrigem.Text = "" Then
        MsgBox "Não existe item do Centro de Custo com este código ou o Centro de Custo deste patrimônio está inativo.", vbCritical + vbOKOnly, "ATENÇÃO"
''        If mskCCOrigem.Enabled = False Then
''            cboPatrimonio.SetFocus
''        Else
''            mskCCOrigem.SetFocus
''        End If
        Exit Sub
    End If
    datCCOrigem.Recordset.bookmark = cboCCOrigem.SelectedItem
  End If
  mskCCOrigem.PromptInclude = True
End Sub

Function funInserirMovimentacao() As Boolean
    Dim XLT_SQL As String
    Dim XLO_RSFECHAMENTODATAATUAL As New ADODB.Recordset
    
    'CONTABILIDADE
    Dim XLI_LOTE As Long
    Dim XLI_LANCAMENTO As Long
    Dim XLT_HISTORICO As String
    Dim XLI_DEPRECIACAO As Double
    Dim XLI_SALDOPATRIMONIO As Double
    Dim XLO_CHECAGEM As New ADODB.Recordset
    Dim XLI_VALORCOMPRA As Double
    
    
    If CInt(DatPatrimonio.Recordset.Fields("patr_tx_status").Value) > 3 And CInt(DatPatrimonio.Recordset.Fields("patr_tx_status").Value) < 6 Then
        MsgBox "Não é possível realizar a transferência, esse patrimônio foi vendido ou descartado.", vbInformation, "INFORMAÇÃO"
        Exit Function
    End If
   
    If XGB_EXPMOVPATCONT Then
        
        If Not IsNull(DatPatrimonio.Recordset.Fields("capa_tx_MaterialControlado").Value) And DatPatrimonio.Recordset.Fields("capa_tx_MaterialControlado").Value = "N" Then
            'Verifica se o mês para a data de transferênica está fechado
            SubQOpenRecordset XLO_RSFECHAMENTODATAATUAL, "SELECT * FROM Fechamento WHERE fech_dt_Mes = '" & Format(CDate("01/" & Month(dtpDtMov.Value) & "/" & Year(dtpDtMov.Value)), "MM/DD/YYYY") & "' AND fech_tx_Status = 'F' AND empr_cd_empresa = " & PCodEmpresa & "", "Estatico"
            
            If Not XLO_RSFECHAMENTODATAATUAL.EOF Then
                MsgBox "Não é possível realizar a transferência, o mês contábil referente à data de transferência está fechado.", vbInformation, "INFORMAÇÃO"
                XLO_RSFECHAMENTODATAATUAL.Close
                Exit Function
            End If
        
        End If
        
    End If
    
  Conexao.BeginTrans
  On Error GoTo RotuloErro
  XLT_SQL = _
    "INSERT INTO PatrMovimentacao(" & _
    " pamo_dt_movimentacao," & _
    " pamo_tx_descricao," & _
    " empr_cd_empresa," & _
    " patr_cd_patrimonio," & _
    " cere_cd_origem," & _
    " cere_cd_destino," & _
    " capa_cd_CategoriaOrigem," & _
    " capa_cd_CategoriaDestino" & _
    ") " & _
    "VALUES(" & _
    FunNuloData(dtpDtMov.Value, NomeSgbd) & "," & _
    "'" & txtDescricao.Text & "'," & _
    PCodEmpresa & "," & _
    "'" & cboPatrimonio.Text & "'," & _
    "'" & datCCOrigem.Recordset("cere_cd_pcr").Value & "','" & datCCDestino.Recordset("cere_cd_pcr").Value & "'," & _
    "'" & funNull(datCategoria.Recordset("capa_cd_Categoria").Value) & "'," & _
    IIf(CboCategoriaDestino.Text <> "", "'" & funNull(datCategoriaDestino.Recordset("capa_cd_Categoria").Value) & "'", "Null") & ")"
  Conexao.Execute XLT_SQL
  XLT_SQL = _
    "UPDATE Patrimonios SET " & _
    " cere_cd_pcr = '" & datCCDestino.Recordset("cere_cd_pcr").Value & "'," & _
    " capa_cd_categoria = " & IIf(CboCategoriaDestino.Text <> "", "'" & funNull(datCategoriaDestino.Recordset("capa_cd_Categoria").Value) & "'", "Null") & _
    " WHERE patr_cd_patrimonio = '" & cboPatrimonio.Text & "' " & _
    " AND empr_cd_empresa = " & PCodEmpresa
  Conexao.Execute XLT_SQL
  
  'CONTABILIDADE
  If XGB_EXPMOVPATCONT Then
  
    'Pegar o número do Lote e Lancamento para cadastrar no mesmo lote do dia
    'Origem = PT - Patrimonio Transferência
    If Not IsNull(DatPatrimonio.Recordset.Fields("capa_tx_MaterialControlado").Value) And DatPatrimonio.Recordset.Fields("capa_tx_MaterialControlado").Value = "N" Then
      
          XLI_VALORCOMPRA = 0
          XLI_DEPRECIACAO = 0
          
          XLI_VALORCOMPRA = CDbl(DatPatrimonio.Recordset.Fields("patr_vl_compra").Value)
      
          If Not IsNull(DatPatrimonio.Recordset.Fields("patr_cd_Patrimonio").Value) Then
              XLI_DEPRECIACAO = CDbl(DatPatrimonio.Recordset.Fields("patr_vl_ValDepreciado").Value)
          End If
          
          XLT_SQL = "SELECT * FROM Lancamentos " & _
                    "WHERE lanc_dt_data = " & FunNuloData(dtpDtMov.Value, NomeSgbd) & _
                          " AND lanc_tx_origem = 'PT' AND " & _
                          "empr_cd_empresa = " & PCodEmpresa & _
                   " ORDER BY lanc_nr_lote DESC, lanc_cd_lanc DESC"
          SubQOpenRecordset XLO_CHECAGEM, XLT_SQL, Estatico
          
          If XLO_CHECAGEM.EOF Then
              XLI_LOTE = (FunDefinirUltimoLote(dtpDtMov.Value))
              XLI_LANCAMENTO = 0
          Else
              XLI_LOTE = XLO_CHECAGEM!lanc_nr_lote
              XLI_LANCAMENTO = XLO_CHECAGEM!lanc_cd_lanc
          End If
          XLO_CHECAGEM.Close
          
      
          'Gravação dos registros de transferência de patrimônios na tabela de Lançamentos
          'Depreciação Acumulada
          XLI_LANCAMENTO = XLI_LANCAMENTO + 1
          XLT_HISTORICO = "TRANSF. DE IMOBILIZADO BP Nº " & DatPatrimonio.Recordset.Fields("patr_cd_Patrimonio").Value & ", " & Replace(DatPatrimonio.Recordset.Fields("patr_tx_especificacao").Value, "'", "") & ", " & _
                          "DATA DE COMPRA " & IIf(Not IsNull(DatPatrimonio.Recordset.Fields("patr_dt_compra")), DatPatrimonio.Recordset.Fields("patr_dt_compra"), "") & ", " & _
                          "FORNECEDOR " & IIf(Not IsNull(DatPatrimonio.Recordset.Fields("focl_tx_Fantasia")), DatPatrimonio.Recordset.Fields("focl_tx_Fantasia"), "") & ", " & _
                          "Nº DA NF " & IIf(Not IsNull(DatPatrimonio.Recordset.Fields("patr_tx_NotaFiscal")), DatPatrimonio.Recordset.Fields("patr_tx_NotaFiscal"), "") & "."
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
                          FunNuloData(dtpDtMov.Value, NomeSgbd) & ", " & _
                          CStr(XLI_LOTE) & "," & _
                          CStr(XLI_LANCAMENTO) & "," & _
                          PCodEmpresa & ",'" & _
                          datCategoria.Recordset.Fields("plco_cd_contaAtivo").Value & "', '" & _
                          datCCOrigem.Recordset.Fields("cere_cd_pcr") & "', '" & _
                          datCategoriaDestino.Recordset.Fields("plco_cd_contaAtivo").Value & "', '" & _
                          datCCDestino.Recordset.Fields("cere_cd_pcr") & "', " & _
                          FunTrataFloat(XLI_DEPRECIACAO) & ", '" & _
                          XLT_HISTORICO & "', '" & _
                          "PT" & "','" & _
                           DatPatrimonio.Recordset.Fields("patr_cd_Patrimonio").Value & "'" & _
                          ")"
                          
          Conexao.Execute XLT_SQL
          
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
                          FunNuloData(dtpDtMov.Value, NomeSgbd) & ", " & _
                          CStr(XLI_LOTE) & "," & _
                          CStr(XLI_LANCAMENTO) & "," & _
                          PCodEmpresa & ", '" & _
                          datCategoriaDestino.Recordset.Fields("plco_cd_ContaInvestimento").Value & "', '" & _
                          datCCDestino.Recordset.Fields("cere_cd_pcr") & "', '" & _
                          datCategoria.Recordset.Fields("plco_cd_ContaInvestimento").Value & "', '" & _
                          datCCOrigem.Recordset.Fields("cere_cd_pcr") & "', " & _
                          FunTrataFloat(XLI_VALORCOMPRA) & ", '" & _
                          XLT_HISTORICO & "', '" & _
                          "PT" & "','" & _
                           DatPatrimonio.Recordset.Fields("patr_cd_Patrimonio").Value & "'" & _
                          ")"
                          
          Conexao.Execute XLT_SQL
          
    End If
  
  End If
  '------------------------------------------------------------------------------
  
  Conexao.CommitTrans
  funInserirMovimentacao = True
  Exit Function
  
RotuloErro:
  Conexao.RollbackTrans
  MsgBox "Ocorreu um erro ao tentar inserir a movimentação de patrimônio", vbCritical, "Erro"
  
  funInserirMovimentacao = False
End Function

Function funAlterarMovimentacao() As Boolean
    Dim XLT_SQL As String
    
    'CONTABILIDADE
    Dim XLO_RSFECHAMENTODATAATUAL As New ADODB.Recordset
    Dim XLO_RSFECHAMENTODATAANTERIOR As New ADODB.Recordset
    Dim XLI_LOTE As Long
    Dim XLI_LANCAMENTO As Long
    Dim XLT_HISTORICO As String
    Dim XLI_DEPRECIACAO As Double
    Dim XLO_CHECAGEM As New ADODB.Recordset
    Dim XLI_VALORCOMPRA As Double
  
  If XGB_EXPMOVPATCONT Then
     
     If Not IsNull(DatPatrimonio.Recordset.Fields("capa_tx_MaterialControlado").Value) And DatPatrimonio.Recordset.Fields("capa_tx_MaterialControlado").Value = "N" Then
          'Verifica se o mês para a data de transferênica está fechado
          SubQOpenRecordset XLO_RSFECHAMENTODATAATUAL, "SELECT * FROM Fechamento WHERE fech_dt_Mes = '" & Format(CDate("01/" & Month(dtpDtMov.Value) & "/" & Year(dtpDtMov.Value)), "MM/DD/YYYY") & "' AND fech_tx_Status = 'F' AND empr_cd_empresa = " & PCodEmpresa & "", "Estatico"
          
          If Not XLO_RSFECHAMENTODATAATUAL.EOF Then
              MsgBox "Não é possível realizar a transferência, o mês contábil referente à data de transferência está fechado.", vbInformation, "INFORMAÇÃO"
              XLO_RSFECHAMENTODATAATUAL.Close
              Exit Function
          End If
          
          If CDate(dtpDtMov.Value) <> TelaMovMovimentacao.Adodc1.Recordset.Fields("pamo_dt_Movimentacao") Then
              'Verifica se o mês para a data de transferênica anterior está fechado
              SubQOpenRecordset XLO_RSFECHAMENTODATAANTERIOR, "SELECT * FROM Fechamento WHERE fech_dt_Mes = '" & Format(CDate("01/" & Month(TelaMovMovimentacao.Adodc1.Recordset.Fields("pamo_dt_Movimentacao")) & "/" & Year(TelaMovMovimentacao.Adodc1.Recordset.Fields("pamo_dt_Movimentacao"))), "MM/DD/YYYY") & "' AND fech_tx_Status = 'F' AND empr_cd_empresa = " & PCodEmpresa & "", "Estatico"
              If Not XLO_RSFECHAMENTODATAANTERIOR.EOF Then
                   MsgBox "Não é possível realizar a transferência, o mês contábil referente à data de transferência anterior está fechado.", vbInformation, "INFORMAÇÃO"
                   XLO_RSFECHAMENTODATAATUAL.Close
                   Exit Function
              Else
                  'Exclui os lançamentos referentes a data anterior se existir
                  Conexao.Execute "DELETE FROM Lancamentos WHERE lanc_dt_data = '" & Format(TelaMovMovimentacao.Adodc1.Recordset.Fields("pamo_dt_Movimentacao"), "MM/DD/YYYY") & "' AND lanc_tx_Origem = 'PT' AND empr_cd_empresa = " & PCodEmpresa & " AND lanc_cd_Patrimonio = " & DatPatrimonio.Recordset.Fields("patr_cd_Patrimonio").Value
              End If
              
          End If
      
     End If
     
  End If
  Conexao.BeginTrans
  On Error GoTo RotuloErro
  XLT_SQL = _
    "UPDATE PatrMovimentacao SET " & _
    " pamo_dt_movimentacao = " & FunNuloData(dtpDtMov.Value, NomeSgbd) & "," & _
    " pamo_tx_descricao = '" & txtDescricao.Text & "'," & _
    " cere_cd_destino = '" & datCCDestino.Recordset("cere_cd_pcr").Value & "'," & _
    " capa_cd_CategoriaOrigem = " & IIf(CboCategoria.Text <> "", "'" & funNull(datCategoria.Recordset("capa_cd_Categoria").Value) & "'", "Null") & "," & _
    " capa_cd_CategoriaDestino = " & IIf(CboCategoriaDestino.Text <> "", "'" & funNull(datCategoriaDestino.Recordset("capa_cd_Categoria").Value) & "'", "Null") & _
    " WHERE pamo_cd_movimentacao = " & xChave
  Conexao.Execute XLT_SQL
  XLT_SQL = _
    "UPDATE Patrimonios SET " & _
    " cere_cd_pcr = '" & datCCDestino.Recordset("cere_cd_pcr").Value & "'," & _
    " capa_cd_categoria = " & IIf(CboCategoriaDestino.Text <> "", "'" & funNull(datCategoriaDestino.Recordset("capa_cd_Categoria")) & "'", "capa_cd_categoria") & _
    " WHERE patr_cd_patrimonio = '" & cboPatrimonio.Text & "' " & _
    " AND empr_cd_empresa = " & PCodEmpresa
  Conexao.Execute XLT_SQL
  
  'CONTABILIDADE
  '------------------------------------------------------------------------------
  If XGB_EXPMOVPATCONT Then
    
    'Pegar o número do Lote e Lançamento para cadastrar no mesmo lote do dia
     If Not IsNull(DatPatrimonio.Recordset.Fields("capa_tx_MaterialControlado").Value) And DatPatrimonio.Recordset.Fields("capa_tx_MaterialControlado").Value = "N" Then
          
          XLI_VALORCOMPRA = 0
          XLI_DEPRECIACAO = 0
          
          XLI_VALORCOMPRA = CDbl(DatPatrimonio.Recordset.Fields("patr_vl_compra").Value)
      
          If Not IsNull(DatPatrimonio.Recordset.Fields("patr_cd_Patrimonio").Value) Then
              XLI_DEPRECIACAO = CDbl(DatPatrimonio.Recordset.Fields("patr_vl_ValDepreciado").Value)
          End If
          
          'Apaga o lançamento contábil de transferência se existir
          Conexao.Execute "DELETE FROM Lancamentos WHERE lanc_cd_Patrimonio = '" & DatPatrimonio.Recordset.Fields("patr_cd_patrimonio").Value & "' AND lanc_dt_data = " & FunNuloData(dtpDtMov.Value, NomeSgbd) & " AND lanc_tx_Origem = 'PT'"
          
          XLT_SQL = "SELECT * FROM Lancamentos " & _
                    "WHERE MONTH(lanc_dt_data) = " & Format(dtpDtMov.Value, "MM") & " AND YEAR(lanc_dt_data) = " & Format(dtpDtMov.Value, "YYYY") & _
                          " AND lanc_tx_origem = 'PT' AND " & _
                          "empr_cd_empresa = " & PCodEmpresa & _
                   " ORDER BY lanc_nr_lote DESC, lanc_cd_lanc DESC"
          SubQOpenRecordset XLO_CHECAGEM, XLT_SQL, Estatico
          
          If XLO_CHECAGEM.EOF Then
              XLI_LOTE = (FunDefinirUltimoLote(dtpDtMov.Value))
              XLI_LANCAMENTO = 0
          Else
              XLI_LOTE = XLO_CHECAGEM!lanc_nr_lote
              XLI_LANCAMENTO = XLO_CHECAGEM!lanc_cd_lanc
          End If
          XLO_CHECAGEM.Close
          
          'Gravação dos registros de transferência de patrimônios na tabela de Lançamentos da contabilidade
          'Depreciação Acumulada
          XLI_LANCAMENTO = XLI_LANCAMENTO + 1
          XLT_HISTORICO = "TRANSF. DE IMOBILIZADO BP Nº " & DatPatrimonio.Recordset.Fields("patr_cd_Patrimonio").Value & ", " & DatPatrimonio.Recordset.Fields("patr_tx_especificacao").Value & ", " & _
                          "DATA DE COMPRA " & IIf(Not IsNull(DatPatrimonio.Recordset.Fields("patr_dt_compra")), DatPatrimonio.Recordset.Fields("patr_dt_compra"), "") & ", " & _
                          "FORNECEDOR " & IIf(Not IsNull(DatPatrimonio.Recordset.Fields("focl_tx_Fantasia")), DatPatrimonio.Recordset.Fields("focl_tx_Fantasia"), "") & ", " & _
                          "Nº DA NF " & IIf(Not IsNull(DatPatrimonio.Recordset.Fields("patr_tx_NotaFiscal")), DatPatrimonio.Recordset.Fields("patr_tx_NotaFiscal"), "") & "."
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
                          FunNuloData(dtpDtMov.Value, NomeSgbd) & ", " & _
                          CStr(XLI_LOTE) & "," & _
                          CStr(XLI_LANCAMENTO) & "," & _
                          PCodEmpresa & ",'" & _
                          datCategoria.Recordset.Fields("plco_cd_ContaInvestimento").Value & "', '" & _
                          datCCOrigem.Recordset.Fields("cere_cd_pcr") & "', '" & _
                          datCategoriaDestino.Recordset.Fields("plco_cd_ContaInvestimento").Value & "', '" & _
                          datCCDestino.Recordset.Fields("cere_cd_pcr") & "', " & _
                          FunTrataFloat(XLI_DEPRECIACAO) & ", '" & _
                          XLT_HISTORICO & "', '" & _
                          "PT" & "','" & _
                           DatPatrimonio.Recordset.Fields("patr_cd_Patrimonio").Value & "'" & _
                          ")"
                          
          Conexao.Execute XLT_SQL
          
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
                          FunNuloData(dtpDtMov.Value, NomeSgbd) & ", " & _
                          CStr(XLI_LOTE) & "," & _
                          CStr(XLI_LANCAMENTO) & "," & _
                          PCodEmpresa & ", '" & _
                          datCategoria.Recordset.Fields("plco_cd_ContaAtivo").Value & "', '" & _
                          datCCOrigem.Recordset.Fields("cere_cd_pcr") & "', '" & _
                          datCategoriaDestino.Recordset.Fields("plco_cd_ContaAtivo").Value & "', '" & _
                          datCCDestino.Recordset.Fields("cere_cd_pcr") & "', " & _
                          FunTrataFloat(XLI_VALORCOMPRA) & ", '" & _
                          XLT_HISTORICO & "', '" & _
                          "PT" & "','" & _
                           DatPatrimonio.Recordset.Fields("patr_cd_Patrimonio").Value & "'" & _
                          ")"
                          
          Conexao.Execute XLT_SQL
          
        '------------------------------------------------------------------------------
        
    End If
  
  End If
  Conexao.CommitTrans
  funAlterarMovimentacao = True
  Exit Function

RotuloErro:
  Conexao.RollbackTrans
  MsgBox "Ocorreu um erro ao tentar alterar a movimentação de patrimônio", vbCritical, "Erro"
  funAlterarMovimentacao = False
End Function
Private Sub txtPatrimonio_LostFocus()
  txtPatrimonio.PromptInclude = False
  If txtPatrimonio.Text = "" Then
    cboPatrimonio.Text = ""
  Else
    txtPatrimonio.PromptInclude = True
    cboPatrimonio.BoundText = txtPatrimonio.Text
    If (cboPatrimonio.Text = "") Or (IsNull(cboPatrimonio.SelectedItem)) Then
        MsgBox "Não existe patrimônio com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
        cboPatrimonio.BoundText = ""
        Exit Sub
    End If
    DatPatrimonio.Recordset.bookmark = cboPatrimonio.SelectedItem
  End If
  txtPatrimonio.PromptInclude = True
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

Private Sub MskCategoriaDestino_LostFocus()
 
  MskCategoriaDestino.PromptInclude = False
  If MskCategoriaDestino.Text <> "" Then
      MskCategoriaDestino.PromptInclude = True
      CboCategoriaDestino.BoundText = MskCategoriaDestino.Text
      If CboCategoriaDestino.Text = "" Then
          MsgBox "Não existe item de Categoria com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
          MskCategoriaDestino.SetFocus
      End If
  Else
      CboCategoriaDestino.Text = ""
  End If
  MskCategoriaDestino.PromptInclude = True

End Sub

Private Sub CboCategoria_Change()
  
  If Not CboCategoria.Text = "" Then
    datCategoria.Recordset.bookmark = CboCategoria.SelectedItem
    MskCategoria.PromptInclude = False
    MskCategoria.Text = datCategoria.Recordset.Fields("capa_cd_Estruturado").Value
    MskCategoria.PromptInclude = True
    If datCategoria.Recordset.Fields("capa_tx_tipo") = "S" Then
      MsgBox "Escolha uma categoria Analitica para Movimentar o Patrimonio", vbCritical, "Atenção"
      CboCategoria.SetFocus
      Exit Sub
    End If
  End If
  
End Sub


Private Sub CboCategoriaDestino_Change()
  
  If Not CboCategoriaDestino.Text = "" Then
    datCategoriaDestino.Recordset.bookmark = CboCategoriaDestino.SelectedItem
    MskCategoriaDestino.PromptInclude = False
    MskCategoriaDestino.Text = datCategoriaDestino.Recordset.Fields("capa_cd_Estruturado").Value
    MskCategoriaDestino.PromptInclude = True
    If datCategoriaDestino.Recordset.Fields("capa_tx_tipo") = "S" Then
      MsgBox "Escolha uma categoria Analitica para Movimentar o Patrimonio", vbCritical, "Atenção"
      CboCategoriaDestino.SetFocus
      Exit Sub
    End If
  End If
  
End Sub


