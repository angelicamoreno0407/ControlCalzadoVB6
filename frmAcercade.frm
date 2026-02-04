VERSION 5.00
Begin VB.Form frmAcercade 
   Caption         =   "Acerca de"
   ClientHeight    =   4515
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   11880
   LinkTopic       =   "Form1"
   ScaleHeight     =   4515
   ScaleWidth      =   11880
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   4515
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   3315
      Begin VB.Image Image1 
         Height          =   4320
         Left            =   225
         Picture         =   "frmAcercade.frx":0000
         Top             =   675
         Width           =   2880
      End
      Begin VB.Image Image5 
         Height          =   600
         Left            =   75
         Picture         =   "frmAcercade.frx":35D9
         Top             =   75
         Width           =   1920
      End
   End
   Begin VB.Label Label4 
      Caption         =   "Label4"
      Height          =   390
      Left            =   3600
      TabIndex        =   4
      Top             =   3750
      Width           =   4215
   End
   Begin VB.Label Label3 
      Caption         =   "Versión:"
      Height          =   240
      Left            =   3675
      TabIndex        =   3
      Top             =   3375
      Width           =   915
   End
   Begin VB.Label Label2 
      Caption         =   $"frmAcercade.frx":4564
      Height          =   840
      Left            =   3600
      TabIndex        =   2
      Top             =   2025
      Width           =   8115
   End
   Begin VB.Label Label1 
      Caption         =   "© Jose de Jesús Monjaraz Lopez.  Todos los derechos reservados"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1140
      Left            =   3525
      TabIndex        =   1
      Top             =   600
      Width           =   8190
   End
End
Attribute VB_Name = "frmAcercade"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
Label4.Caption = VarVersion
End Sub
