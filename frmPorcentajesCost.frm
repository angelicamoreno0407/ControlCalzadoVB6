VERSION 5.00
Begin VB.Form frmPorcentajesCost 
   BackColor       =   &H00BF6624&
   Caption         =   "% De Comisión y utilidad por producto."
   ClientHeight    =   4905
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5085
   LinkTopic       =   "Form1"
   ScaleHeight     =   4905
   ScaleWidth      =   5085
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      BackColor       =   &H00BF6624&
      Caption         =   "Comisión"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   1515
      Left            =   150
      TabIndex        =   4
      Top             =   2025
      Width           =   4815
      Begin VB.OptionButton OptporComision 
         BackColor       =   &H00BF6624&
         Caption         =   "%"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   2550
         TabIndex        =   10
         Top             =   450
         Value           =   -1  'True
         Width           =   765
      End
      Begin VB.OptionButton OptMonComision 
         BackColor       =   &H00BF6624&
         Caption         =   "$"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   3600
         TabIndex        =   9
         Top             =   450
         Width           =   765
      End
      Begin VB.TextBox txtComision 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1350
         TabIndex        =   5
         Top             =   1050
         Width           =   1815
      End
      Begin VB.Label Label2 
         BackColor       =   &H00BF6624&
         Caption         =   "Monto:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   525
         TabIndex        =   6
         Top             =   1125
         Width           =   840
      End
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2175
      Picture         =   "frmPorcentajesCost.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   3975
      Width           =   735
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   " Utilidad"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   1440
      Left            =   150
      TabIndex        =   1
      Top             =   150
      Width           =   4815
      Begin VB.OptionButton OptMonUtilidad 
         BackColor       =   &H00BF6624&
         Caption         =   "$"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   3600
         TabIndex        =   8
         Top             =   375
         Width           =   765
      End
      Begin VB.OptionButton OptPorutilidad 
         BackColor       =   &H00BF6624&
         Caption         =   "%"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   2550
         TabIndex        =   7
         Top             =   375
         Value           =   -1  'True
         Width           =   765
      End
      Begin VB.TextBox txtUtilidad 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1275
         TabIndex        =   2
         Top             =   900
         Width           =   1815
      End
      Begin VB.Label Label1 
         BackColor       =   &H00BF6624&
         Caption         =   "Monto:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   450
         TabIndex        =   3
         Top             =   975
         Width           =   840
      End
   End
End
Attribute VB_Name = "frmPorcentajesCost"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub btnGuardar_Click()
Dim tipo, tipo2
    If txtComision = "" Then txtComision = "0"
    If txtUtilidad = "" Then txtUtilidad = "0"
    de.cn.Execute "delete  from concostos"
    If OptPorutilidad Then tipo = "porcentaje" Else tipo = "cantidd"
    If OptporComision Then tipo2 = "porcentaje" Else tipo2 = "cantidad"
    de.cn.Execute "insert into concostos values( 1,'Utilidad', " & CDbl(txtUtilidad) & ",'" & tipo & "' )"
    de.cn.Execute "insert into concostos values( 2,'Comisión', " & CDbl(txtComision) & ",'" & tipo2 & "')"
    MsgBox "Registros actualizados con exito", vbInformation
End Sub

Private Sub Form_Load()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    rs.Open "Select * from concostos", de.cn, adOpenStatic, adLockReadOnly
    If rs.RecordCount = 0 Then MsgBox "Faltan registros en el sistema. Actualice Informacion", vbExclamation: Exit Sub
    rs.MoveFirst
    txtUtilidad = rs!monto
    If rs!tipo = "porcentaje" Then OptPorutilidad.Value = True Else OptMonUtilidad.Value = True
    rs.MoveNext
    txtComision = rs!monto
    If rs!tipo = "porcentaje" Then OptporComision.Value = True Else OptMonComision.Value = True
End Sub

Private Sub txtComision_KeyPress(KeyAscii As Integer)
    ValidaSoloNumero KeyAscii
End Sub

Private Sub txtUtilidad_KeyPress(KeyAscii As Integer)
    ValidaSoloNumero KeyAscii
End Sub
