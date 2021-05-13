VERSION 5.00
Object = "{05BFD3F1-6319-4F30-B752-C7A22889BCC4}#1.0#0"; "AcroPDF.dll"
Begin VB.Form FrmVisPDF 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "PDF - Visualização"
   ClientHeight    =   8895
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   14130
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8895
   ScaleWidth      =   14130
   StartUpPosition =   3  'Windows Default
   Begin AcroPDFLibCtl.AcroPDF AcroPDF1 
      Height          =   8895
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   14175
      _cx             =   5080
      _cy             =   5080
   End
End
Attribute VB_Name = "FrmVisPDF"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
 
 BorderStyle = FixedSingle
 Me.Height = Screen.Height - 900
 AcroPDF1.Height = Me.Height
 
End Sub
