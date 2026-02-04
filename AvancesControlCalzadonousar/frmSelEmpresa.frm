VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmSelEmpresa 
   BackColor       =   &H8000000D&
   Caption         =   "Empresa a Seleccionar"
   ClientHeight    =   3090
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   12195
   LinkTopic       =   "Form1"
   ScaleHeight     =   3090
   ScaleWidth      =   12195
   StartUpPosition =   3  'Windows Default
   Begin FPSpreadADO.fpSpread sprEmpresas 
      Height          =   1965
      Left            =   450
      TabIndex        =   0
      Top             =   525
      Width           =   9990
      _Version        =   524288
      _ExtentX        =   17621
      _ExtentY        =   3466
      _StockProps     =   64
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaxCols         =   3
      MaxRows         =   1
      SpreadDesigner  =   "frmSelEmpresa.frx":0000
   End
End
Attribute VB_Name = "frmSelEmpresa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub sprEmpresas_ButtonClicked(ByVal Col As Long, ByVal Row As Long, ByVal ButtonDown As Integer)
sprEmpresas.Col = 1
sprEmpresas.Row = Row
varEmpresaNube = sprEmpresas.Text
Unload Me
End Sub
