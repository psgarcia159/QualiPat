VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{6FBA474E-43AC-11CE-9A0E-00AA0062BB4C}#1.0#0"; "SYSINFO.OCX"
Begin VB.MDIForm MdiPrincipal 
   BackColor       =   &H00C0C0C0&
   Caption         =   "Patrimônio e Fornecedores"
   ClientHeight    =   5175
   ClientLeft      =   2430
   ClientTop       =   2730
   ClientWidth     =   9375
   Icon            =   "MdiPrincipal.frx":0000
   LinkTopic       =   "MDIForm1"
   LockControls    =   -1  'True
   NegotiateToolbars=   0   'False
   WindowState     =   2  'Maximized
   Begin ComctlLib.Toolbar BarraFerramentas 
      Align           =   1  'Align Top
      Height          =   420
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   28560
      _ExtentX        =   50377
      _ExtentY        =   741
      ButtonWidth     =   635
      ButtonHeight    =   582
      Appearance      =   1
      ImageList       =   "ListaImagens"
      _Version        =   327682
      BeginProperty Buttons {0713E452-850A-101B-AFC0-4210102A8DA7} 
         NumButtons      =   16
         BeginProperty Button1 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button2 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "PessoaFisica"
            Object.ToolTipText     =   "Pessoa Física"
            Object.Tag             =   ""
            ImageIndex      =   1
         EndProperty
         BeginProperty Button3 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "PessoaJuridica"
            Object.ToolTipText     =   "Pessoa Jurídica"
            Object.Tag             =   ""
            ImageIndex      =   2
         EndProperty
         BeginProperty Button4 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Patrimonio"
            Object.ToolTipText     =   "Patrimônio"
            Object.Tag             =   ""
            ImageIndex      =   3
            Object.Width           =   1e-4
         EndProperty
         BeginProperty Button5 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "ManutencaoPreventiva"
            Object.ToolTipText     =   "Manutenção Preventiva"
            Object.Tag             =   ""
            ImageIndex      =   4
         EndProperty
         BeginProperty Button6 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button7 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "ControlePreventiva"
            Object.ToolTipText     =   "Controle de Preventiva"
            Object.Tag             =   ""
            ImageIndex      =   6
         EndProperty
         BeginProperty Button8 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Historico"
            Object.ToolTipText     =   "Histórico"
            Object.Tag             =   ""
            ImageIndex      =   5
         EndProperty
         BeginProperty Button9 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Movimentção"
            Object.ToolTipText     =   "Movimentção"
            Object.Tag             =   ""
            ImageIndex      =   7
         EndProperty
         BeginProperty Button10 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button11 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "EmpresaAtiva"
            Object.ToolTipText     =   "Alterar Empres Ativa"
            Object.Tag             =   ""
            ImageIndex      =   8
         EndProperty
         BeginProperty Button12 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button13 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Impressoras"
            Object.Tag             =   "Impressoras"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button14 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button15 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Sobre"
            Object.ToolTipText     =   "Sobre"
            Object.Tag             =   ""
            ImageIndex      =   10
         EndProperty
         BeginProperty Button16 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Sair"
            Object.ToolTipText     =   "Sair"
            Object.Tag             =   ""
            ImageIndex      =   11
         EndProperty
      EndProperty
      Begin VB.PictureBox Picture1 
         BorderStyle     =   0  'None
         Height          =   375
         HelpContextID   =   10
         Left            =   6820
         Picture         =   "MdiPrincipal.frx":030A
         ScaleHeight     =   375
         ScaleWidth      =   1650
         TabIndex        =   4
         Top             =   0
         Width           =   1645
      End
      Begin Threed.SSPanel Label1 
         Height          =   420
         Left            =   8520
         TabIndex        =   3
         Top             =   0
         Width           =   810
         _Version        =   65536
         _ExtentX        =   1429
         _ExtentY        =   741
         _StockProps     =   15
         Caption         =   "R 1.15"
         BackColor       =   -2147483633
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
      End
   End
   Begin ComctlLib.StatusBar BarraStatus 
      Align           =   2  'Align Bottom
      Height          =   300
      Left            =   0
      TabIndex        =   1
      Top             =   13425
      Width           =   28560
      _ExtentX        =   50377
      _ExtentY        =   529
      SimpleText      =   ""
      _Version        =   327682
      BeginProperty Panels {0713E89E-850A-101B-AFC0-4210102A8DA7} 
         NumPanels       =   7
         BeginProperty Panel1 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Object.Width           =   9401
            MinWidth        =   9401
            TextSave        =   ""
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Mensagens do Sistema"
         EndProperty
         BeginProperty Panel2 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Alignment       =   1
            Object.Width           =   3175
            MinWidth        =   3175
            TextSave        =   ""
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Informações sobre o Banco de Dados"
         EndProperty
         BeginProperty Panel3 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Alignment       =   1
            Object.Width           =   1676
            MinWidth        =   1676
            TextSave        =   ""
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Unidade"
         EndProperty
         BeginProperty Panel4 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Style           =   1
            Alignment       =   1
            Enabled         =   0   'False
            Object.Width           =   970
            MinWidth        =   970
            TextSave        =   "CAPS"
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Caps Lock"
         EndProperty
         BeginProperty Panel5 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Style           =   2
            Alignment       =   1
            Object.Width           =   882
            MinWidth        =   882
            TextSave        =   "NUM"
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Num Lock"
         EndProperty
         BeginProperty Panel6 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Style           =   3
            Alignment       =   1
            Enabled         =   0   'False
            Object.Width           =   882
            MinWidth        =   882
            TextSave        =   "INS"
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Modo Insert"
         EndProperty
         BeginProperty Panel7 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Object.Width           =   3528
            MinWidth        =   3528
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Usuário Atual"
         EndProperty
      EndProperty
   End
   Begin ComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   30
      Left            =   0
      TabIndex        =   0
      Top             =   13725
      Width           =   28560
      _ExtentX        =   50377
      _ExtentY        =   53
      SimpleText      =   ""
      _Version        =   327682
      BeginProperty Panels {0713E89E-850A-101B-AFC0-4210102A8DA7} 
         NumPanels       =   1
         BeginProperty Panel1 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComDlg.CommonDialog CdbImpressora 
      Left            =   1500
      Top             =   705
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin SysInfoLib.SysInfo SysInfo1 
      Left            =   210
      Top             =   630
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
   End
   Begin ComctlLib.ImageList ListaImagens 
      Left            =   885
      Top             =   630
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483648
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   65280
      _Version        =   327682
      BeginProperty Images {0713E8C2-850A-101B-AFC0-4210102A8DA7} 
         NumListImages   =   11
         BeginProperty ListImage1 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":0B61
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":10B3
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":1605
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":1B57
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":1E71
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":23C3
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":2915
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":2E67
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":33B9
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":390B
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":3B9D
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Menu MnuCadastro 
      Caption         =   "&Manutenção"
      Begin VB.Menu MnuFornecedores 
         Caption         =   "&Fornecedores"
         Begin VB.Menu MnuPessoaFisica 
            Caption         =   "Pessoa &Física"
         End
         Begin VB.Menu MnuPessoaJuridica 
            Caption         =   "Pessoa &Jurídica"
         End
      End
      Begin VB.Menu MnuCadPCR 
         Caption         =   "Centro de Custo"
      End
      Begin VB.Menu MnuCadPlanoContas 
         Caption         =   "&Plano Contas"
      End
      Begin VB.Menu mnuCadCategotegorias 
         Caption         =   "&Categorias"
      End
      Begin VB.Menu MnuManPatrimonio 
         Caption         =   "Patri&mônio"
      End
      Begin VB.Menu MnuManPreventiva 
         Caption         =   "Man&utenção Preventiva"
      End
   End
   Begin VB.Menu MnuMovimentacao 
      Caption         =   "M&ovimentação"
      Begin VB.Menu MnuControlePreventiva 
         Caption         =   "C&ontrole de Preventiva"
      End
      Begin VB.Menu MnuHistorico 
         Caption         =   "H&istórico de Manutenção"
      End
      Begin VB.Menu MnuMovPatrim 
         Caption         =   "&Movimentação de Patrimônio"
      End
   End
   Begin VB.Menu MnuRelatorios 
      Caption         =   "Consultas/R&elatórios"
      Begin VB.Menu MnuRelEquipamentos 
         Caption         =   "&Relação de Patrimônios"
      End
      Begin VB.Menu MnuRelHistoricoPreventiva 
         Caption         =   "&Histórico da Preventiva"
         Begin VB.Menu MnuRelHistoricoPorPatrimonio 
            Caption         =   "&Por Patrimônio"
         End
         Begin VB.Menu MnuRelHistoricoPorStatus 
            Caption         =   "&Por Status"
         End
      End
      Begin VB.Menu MnuRelPlanoManutencaoPer 
         Caption         =   "&Plano de Manutenção Preventiva"
      End
      Begin VB.Menu MnuRelHistMov 
         Caption         =   "Histórico de Movimentação"
      End
      Begin VB.Menu MnuRelDepreciacao 
         Caption         =   "&Depreciação"
         Begin VB.Menu MnuDepreciacaoAcumulada 
            Caption         =   "Acumulada"
         End
         Begin VB.Menu MnuRelDepreciacaoCategoria 
            Caption         =   "Mensal Por &Categoria"
         End
         Begin VB.Menu MnuRelDepreciacaoPatrimonio 
            Caption         =   "Por &Patrimônio"
         End
      End
      Begin VB.Menu MnuRazaoGeral 
         Caption         =   "&Razão Geral"
      End
      Begin VB.Menu MnuFichaPatrimonio 
         Caption         =   "&Ficha Patrimônio"
      End
      Begin VB.Menu MnuMapaApuracoes 
         Caption         =   "Mapa de Apurações"
      End
   End
   Begin VB.Menu MnuControle 
      Caption         =   "C&ontrole"
      Begin VB.Menu MnuAtualizar 
         Caption         =   "A&tualizar QualiPat"
      End
      Begin VB.Menu Sepz 
         Caption         =   "-"
      End
      Begin VB.Menu MnuConImpressora 
         Caption         =   "&Impressora"
      End
      Begin VB.Menu MnuConUsuarios 
         Caption         =   "&Usuários"
      End
      Begin VB.Menu MnuConPadraoEmpresa 
         Caption         =   "Padrões da &Empresa"
      End
      Begin VB.Menu MnuConfigurarBanco 
         Caption         =   "Configurar Banco"
      End
   End
   Begin VB.Menu MnuJanelas 
      Caption         =   "&Janelas"
      WindowList      =   -1  'True
   End
   Begin VB.Menu MnuFinalizar 
      Caption         =   "&Finalizar"
   End
End
Attribute VB_Name = "MdiPrincipal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Declare Function Beep Lib "kernel32" (ByVal dwFreq As Long, ByVal dwDuration As Long) As Long

Option Explicit

Private Sub BarraFerramentas_ButtonClick(ByVal Button As ComctlLib.Button)
    
    Dim T As Variant
    BarraFerramentasPressionada = True
    Select Case Button.Key
    
    Case "PessoaFisica"
       If Not FunVerifica_Permissao("TelaFornecedores", "1") Then
         Exit Sub
       End If
       
       TelaFornecedores.Show vbModal
       BarraFerramentasPressionada = False
        
    Case "PessoaJuridica"
       If Not FunVerifica_Permissao("TelaFornecedores", "1") Then
         Exit Sub
       End If
       
       TelaFornecedores.Show vbModal
       BarraFerramentasPressionada = False
        
    Case "Patrimonio"
       If Not FunVerifica_Permissao("TelaCadPatrimonio", "2") Then
         Exit Sub
       End If
       
       FrmCadPatrimonio.Show vbModal
       BarraFerramentasPressionada = False
    
    Case "ManutencaoPreventiva"
       If Not FunVerifica_Permissao("TelaCadPreventiva", "2") Then
         Exit Sub
       End If
       
       TelaCadPreventiva.Show
       BarraFerramentasPressionada = False
    
    Case "ControlePreventiva"
       If Not FunVerifica_Permissao("TelaMovPrevPatrimonio", "2") Then
          Exit Sub
       End If
         
       FrmMovPreventivaPatrimonio.Show vbModal
       BarraFerramentasPressionada = False
    
    Case "Historico"
       If Not FunVerifica_Permissao("TelaMovHistorico", "2") Then
         Exit Sub
       End If
         
       TelaMovHistorico.Show
       BarraFerramentasPressionada = False
    
    Case "Movimentacao"
      If Not FunVerifica_Permissao("TelaMovMovimentacao", "1") Then
         Exit Sub
      End If
       
      TelaMovMovimentacao.Show
      If FunLocalizaJanelasAtivas("TelaMovMovimentacao") <> -1 Then
          TelaMovMovimentacao.SetFocus
      End If
        
    Case "Impressoras"
      Call MnuConImpressora_Click
      BarraFerramentasPressionada = False
        
    Case "Sair"
      If MsgBox("Confirma Saída do Programa?", vbYesNo, "Encerramento") = vbYes Then
          FrmFinalizar.Show 1
          'Encerra a conexao com o banco de dados
          Conexao.Close
          End
      End If
        
    End Select
    
    MdiPrincipal.MousePointer = vbDefault
    
End Sub

Private Sub MDIForm_Activate()
  
  Set Formulario = MdiPrincipal
  ' Carrega formulario para entrada da senha do usuário
  If func_cd_operador = 0 Then
    func_cd_operador = 9999
    FrmSenha.Show 1
  End If
  
End Sub

Private Sub MDIForm_Load()
    Dim Diretorio As String 'Diretório onde os sistemas QualiPro estão instalados. Ex: C:\QualiAdmFin
    
    ReDim VetorJanelas(0) As Variant
    
    Call Main
    
    XGT_NomeAplic = "ADMFIN"
    XGT_IdAplic = "QUALIADMFIN-NIFMDAILAUQ"
    subTestaProtecao XGT_NomeAplic, XGT_IdAplic, XGT_DirPadrao
    XGT_NomeAplic = "QUALIPAT"
    
    MdiPrincipal.Label1.Caption = "R " & Format(App.Major, "#0") & "." & _
    Format(App.Revision, "00")

    Diretorio = Mid(App.Path, 1, (Len(App.Path) - Len("\QualiPat")))
  
    If FunVerificaVersao = False Then
        Dim res As VbMsgBoxResult
        
        res = MsgBox("Máquina desatualizada! Deseja atualizar o QualiPat nesta máquina?", VbMsgBoxStyle.vbYesNo + vbQuestion, "Aviso")
        
        'Encerra a conexão com o banco
        Conexao.Close
        ConexaoRelatorio.Close
        
        If (res = vbYes) Then
            Call Shell(Diretorio & "\Atualizador\Atualizador.exe QualiPat """, vbNormalFocus)
            End
        Else
            MsgBox "A aplicação não será executada até ser atualiazada", VbMsgBoxStyle.vbInformation, "Aviso"
            End
        End If
    End If

    'Verifica se há atualização para o Atualizador Qualipro:
    If (Dir(App.Path & "\Atualizador.ini") = "Atualizador.ini") Then
        If (Dir(Diretorio & "\Atualizador\Atualizador.ini") = "Atualizador.ini") Then
            Kill Diretorio & "\Atualizador\Atualizador.ini"
        End If
        
        'Copia o arquivo Atualizador.ini para a pasta do Atualizador
        Name App.Path & "\Atualizador.ini" As Diretorio & "\Atualizador\Atualizador.ini"
        
        'Exclui a versão antiga do atualizador
        Kill Diretorio & "\Atualizador\Atualizador.exe"
        
        'Muda a extenção do arquivo Atualizador.ini para .exe
        Name Diretorio & "\Atualizador\Atualizador.ini" As Diretorio & "\Atualizador\Atualizador.exe"
    
    ElseIf (Dir(Diretorio & "\Atualizador\Atualizador.ini") = "Atualizador.ini") Then
        Kill Diretorio & "\Atualizador\Atualizador.exe"
        Name Diretorio & "\Atualizador\Atualizador.ini" As Diretorio & "\Atualizador\Atualizador.exe"
    End If

  
  MdiPrincipal.BarraStatus.Panels(2).Text = PFantasia
  MdiPrincipal.BarraStatus.Panels(1).Width = Me.ScaleWidth - 4500
  
End Sub

Private Sub MDIForm_Resize()
  
  Dim XLI_I As Integer
  
  'XLI_I = Me.ScaleWidth - 4500
  If XLI_I > 0 Then
    MdiPrincipal.BarraStatus.Panels(1).Width = Me.ScaleWidth - 4500
  End If
  
End Sub

Private Sub MDIForm_Unload(Cancel As Integer)
    MnuFinalizar_Click
    Cancel = True
End Sub



Private Sub MnuAtualizar_Click()
    Conexao.Close
    ConexaoRelatorio.Close
    
    Call Shell(Mid(App.Path, 1, (Len(App.Path) - Len("\QualiPat"))) & "\Atualizador\Atualizador.exe QualiPat """, vbNormalFocus)
    End
End Sub

Private Sub mnuCadCategotegorias_Click()
    
    If Not FunVerifica_Permissao("TelaCadCategoria", 1) Then Exit Sub
    XInserir = "I"
    TelaCadCategoria.Show
    If FunLocalizaJanelasAtivas("TelaCadCategoria") <> -1 Then
        TelaCadCategoria.SetFocus
    End If

End Sub

Private Sub MnuCadPCR_Click()

   If Not FunVerifica_Permissao("TelaPCR", 1) Then Exit Sub
    TelaPCR.Show
    If FunLocalizaJanelasAtivas("TelaPCR") <> -1 Then
        TelaPCR.SetFocus
    End If

End Sub

Private Sub MnuCadPlanoContas_Click()

   If Not FunVerifica_Permissao("TelaPlanoContas", 1) Then Exit Sub
    TelaPlanoContas.Show
    If FunLocalizaJanelasAtivas("TelaPlanoContas") <> -1 Then
        TelaPlanoContas.SetFocus
    End If
 
End Sub

Private Sub MnuConfigurarBanco_Click()
  
  FrmConfBanco.Show vbModal
  
End Sub

Private Sub MnuConImpressora_Click()
 CdbImpressora.Action = 5
End Sub

Private Sub MnuConPadraoEmpresa_Click()
  '  If Not FunVerifica_Permissao("TelaDefault", 1) Then Exit Sub
    If pTipoCopia = "Mono" Then
        XInserir = "A"
        FrmPadraoEmpresa.Show
    Else
        TelaEmpresas.Show
    End If
    
End Sub

Private Sub MnuControlePreventiva_Click()
    
  If Not FunVerifica_Permissao("TelaMovPrevPatrimonio", 1) Then Exit Sub
    TelaMovPrevPatrimonio.Show
    If FunLocalizaJanelasAtivas("TelaMovPrevPatrimonio") <> -1 Then
        TelaMovPrevPatrimonio.SetFocus
    End If
    
End Sub

Private Sub MnuConUsuarios_Click()
    MdiPrincipal.MousePointer = vbHourglass
    If Not FunVerifica_Permissao("TelaOperador", "1") Then
        MdiPrincipal.MousePointer = vbDefault
        Exit Sub
    End If
    TelaOperador.Show 1
    MdiPrincipal.MousePointer = vbDefault
    
    
  
End Sub

Private Sub MnuDepreciacaoAcumulada_Click()
    FrmRelDepreciacaoAcumulada.Show
End Sub

Private Sub MnuFichaPatrimonio_Click()
    FrmRelFichaPatrimonio.Show
End Sub

Private Sub MnuHistorico_Click()
    
    If Not FunVerifica_Permissao("TelaMovHistorico", 1) Then Exit Sub
    TelaMovHistorico.Show
    If FunLocalizaJanelasAtivas("TelaMovHistorico") <> -1 Then
        TelaMovHistorico.SetFocus
    End If
    
End Sub


Private Sub MnuMapaApuracoes_Click()
    frmRelMapaApuracoes.Show
End Sub

Private Sub MnuMovPatrim_Click()
   
    If Not FunVerifica_Permissao("TelaMovMovimentacao", 1) Then Exit Sub
    TelaMovMovimentacao.Show
    If FunLocalizaJanelasAtivas("TelaMovMovimentacao") <> -1 Then
        TelaMovMovimentacao.SetFocus
    End If
   
End Sub

Private Sub MnuManPatrimonio_Click()
    
    If Not FunVerifica_Permissao("TelaCadPatrimonio", 1) Then Exit Sub
    TelaCadPatrimonio.Show
    If FunLocalizaJanelasAtivas("TelaCadPatrimonio") <> -1 Then
        TelaCadPatrimonio.SetFocus
    End If
    
End Sub

Private Sub MnuManPreventiva_Click()
        
    If Not FunVerifica_Permissao("TelaCadPreventiva", 1) Then Exit Sub
    TelaCadPreventiva.Show
    If FunLocalizaJanelasAtivas("TelaCadPreventiva") <> -1 Then
        TelaCadPreventiva.SetFocus
    End If
    
End Sub

Private Sub MnuPessoaFisica_Click()
    If Not FunVerifica_Permissao("TelaFornecedores", 1) Then Exit Sub
    
    FornClie = "F"
    Pessoa = "F"
    
    TelaFornecedores.Show
    If FunLocalizaJanelasAtivas("TelaFornecedores") <> -1 Then
        TelaFornecedores.SetFocus
    End If
End Sub

Private Sub MnuPessoaJuridica_Click()
   
    If Not FunVerifica_Permissao("TelaFornecedores", 1) Then Exit Sub
    
    FornClie = "F"
    Pessoa = "3"
    
    TelaFornecedores.Show
    If FunLocalizaJanelasAtivas("TelaFornecedores") <> -1 Then
        TelaFornecedores.SetFocus
    End If
End Sub

Private Sub MnuRazaoGeral_Click()
    frmRelRazaoGeral.Show
End Sub

Private Sub MnuRelDepreciacaoCategoria_Click()
  
  If Not FunVerifica_Permissao("FrmRelDepreciacao", 1) Then Exit Sub
  XOrigem = "Categoria"
  FrmRelDepreciacao.Show
  If FunLocalizaJanelasAtivas("FrmRelDepreciacao") <> -1 Then
    FrmRelDepreciacao.SetFocus
  End If
  
End Sub

Private Sub MnuRelDepreciacaoPatrimonio_Click()
  
  If Not FunVerifica_Permissao("FrmRelDepreciacao", 1) Then Exit Sub
  XOrigem = "Patrimonio"
  FrmRelDepreciacao.Show
  If FunLocalizaJanelasAtivas("FrmRelDepreciacao") <> -1 Then
    FrmRelDepreciacao.SetFocus
  End If
  
End Sub

Private Sub MnuRelEquipamentos_Click()
  
  If Not FunVerifica_Permissao("FrmRelRelacaoPatrimonio", 1) Then Exit Sub
  FrmRelRelacaoPatrimonio.Show
  If FunLocalizaJanelasAtivas("FrmRelRelacaoPatrimonio") <> -1 Then
    FrmRelRelacaoPatrimonio.SetFocus
  End If
  
End Sub

Private Sub MnuRelHistMov_Click()
  If Not FunVerifica_Permissao("FrmRelHistMov", 1) Then Exit Sub
  XOrigem = "FrmRelHistMov"
  FrmRelHistMov.Show
End Sub

Private Sub MnuRelHistoricoPorPatrimonio_Click()
    
    If Not FunVerifica_Permissao("FrmRelHistorico", 1) Then Exit Sub
    XOrigem = "RelHistoricoPorPatrimonio"
    FrmRelHistorico.Show
    If FunLocalizaJanelasAtivas("FrmRelHistorico") <> -1 Then
        FrmRelHistorico.SetFocus
    End If
    
End Sub

Private Sub MnuRelHistoricoPorStatus_Click()
    If Not FunVerifica_Permissao("FrmRelHistorico", 2) Then Exit Sub

    XOrigem = "RelHistoricoPorStatus"
    FrmRelHistorico.Show
    MdiPrincipal.MousePointer = vbDefault
    If FunLocalizaJanelasAtivas("FrmRelHistorico") <> -1 Then
         FrmRelHistorico.SetFocus
    End If
  
End Sub

Private Sub MnuRelPlanoManutencaoPer_Click()
    
    If Not FunVerifica_Permissao("FrmRelManutencao", 1) Then Exit Sub
    XOrigem = "RelPlanoManutencaoPer"
    FrmRelManutencao.Show
    If FunLocalizaJanelasAtivas("FrmRelManutencao") <> -1 Then
        FrmRelManutencao.SetFocus
    End If
End Sub

Private Sub MnuFinalizar_Click()
    
    FrmFinalizar.Show 1
End Sub
