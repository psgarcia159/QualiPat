VERSION 5.00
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
End
Attribute VB_Name = "FrmVisPDF"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public AcroPDF1 As AcroPDF



Private Sub Form_Load()
 
 BorderStyle = FixedSingle
 Me.Height = Screen.Height - 900
 AcroPDF1.Height = Me.Height
 
End Sub
