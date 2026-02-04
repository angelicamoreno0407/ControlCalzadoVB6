VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmSesiones 
   Caption         =   "Sesiones Abierts"
   ClientHeight    =   7125
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   12795
   LinkTopic       =   "Form1"
   ScaleHeight     =   7125
   ScaleWidth      =   12795
   StartUpPosition =   3  'Windows Default
   Begin TabDlg.SSTab SSTab1 
      Height          =   4965
      Left            =   450
      TabIndex        =   1
      Top             =   1425
      Width           =   11790
      _ExtentX        =   20796
      _ExtentY        =   8758
      _Version        =   393216
      Tabs            =   2
      TabHeight       =   520
      TabCaption(0)   =   "Sesiones Activas"
      TabPicture(0)   =   "frmSesiones.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "sprActivas"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "cmdReset"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Command1"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Command2"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).ControlCount=   4
      TabCaption(1)   =   "Historial de Sesiones "
      TabPicture(1)   =   "frmSesiones.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "spr"
      Tab(1).ControlCount=   1
      Begin VB.CommandButton Command2 
         Caption         =   "Cerrar"
         Height          =   840
         Left            =   6825
         TabIndex        =   6
         Top             =   3750
         Width           =   2565
      End
      Begin VB.CommandButton Command1 
         Caption         =   "Actualizar Lista de Sesiones"
         Height          =   840
         Left            =   525
         TabIndex        =   5
         Top             =   3750
         Width           =   2415
      End
      Begin VB.CommandButton cmdReset 
         Caption         =   "Cerrar Sesiones Activas"
         Height          =   840
         Left            =   3675
         TabIndex        =   3
         Top             =   3750
         Width           =   2490
      End
      Begin FPSpreadADO.fpSpread spr 
         Height          =   3165
         Left            =   -74700
         TabIndex        =   2
         Top             =   750
         Width           =   11190
         _Version        =   524288
         _ExtentX        =   19738
         _ExtentY        =   5583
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
         MaxCols         =   5
         MaxRows         =   1
         SpreadDesigner  =   "frmSesiones.frx":0038
      End
      Begin FPSpreadADO.fpSpread sprActivas 
         Height          =   3165
         Left            =   225
         TabIndex        =   4
         Top             =   450
         Width           =   9765
         _Version        =   524288
         _ExtentX        =   17224
         _ExtentY        =   5583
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
         MaxCols         =   4
         MaxRows         =   1
         SpreadDesigner  =   "frmSesiones.frx":0566
      End
   End
   Begin VB.Label lblSesiones 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   915
      Left            =   525
      TabIndex        =   0
      Top             =   150
      Width           =   9840
   End
End
Attribute VB_Name = "frmSesiones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdReset_Click()
varProceso = "CERRAR SESIONES"
    varAutorizado = ""
    frmContraseña.Show 1

If varAutorizado <> "AUTORIZADO" Then
    MsgBox "Usuario no autorizado para este proceso.", vbCritical, "Mensaje"
    de.cn.Close
    End
Else
    Dim resp
    resp = MsgBox("C U I D A D O ! ! Esta acción detendrá proceso activos de todos los usuarios y podría generar PERDIDA DE INFORMACIÓN. Continuar?", vbYesNo, "Cuidado!!")
    If resp = vbYes Then
        CerrarSesiones
    Else
        de.cn.Close
        End
    End If

End If
End Sub

Private Sub Command1_Click()
actualizargrid
End Sub

Private Sub Command2_Click()
End
End Sub

Private Sub Form_Load()
actualizargrid
End Sub

Private Sub Form_Terminate()
de.cn.Close
End
End Sub

Private Sub actualizargrid()
Dim rsS As ADODB.Recordset
Set rsS = New ADODB.Recordset
rsS.Open "select * from vwsesiones order by entrada DESC", de.cn, adOpenKeyset, adLockPessimistic


Dim x
spr.MaxRows = 0
spr.MaxRows = rsS.RecordCount
For x = 1 To rsS.RecordCount
    spr.Row = x
    spr.Col = 1
    spr.Text = rsS!Sesion
    spr.Col = 2
    spr.Text = rsS!Usuario
    spr.Col = 3
    spr.Text = rsS!Entrada
    spr.Col = 4
    If IsNull(rsS!Salida) Then spr.Text = "" Else spr.Text = rsS!Salida
    spr.Col = 5
    If IsNull(rsS!cierre) Then spr.Text = "" Else spr.Text = rsS!cierre
    rsS.MoveNext
Next x

rsS.Close
rsS.Open "select * from vwsesiones WHERE SALIDA IS NULL order by entrada DESC", de.cn, adOpenKeyset, adLockPessimistic



sprActivas.MaxRows = 0
sprActivas.MaxRows = rsS.RecordCount
For x = 1 To rsS.RecordCount
    sprActivas.Row = x
    sprActivas.Col = 1
    sprActivas.Text = rsS!Sesion
    sprActivas.Col = 2
    sprActivas.Text = rsS!Usuario
    sprActivas.Col = 3
    sprActivas.Text = rsS!Entrada
    sprActivas.Col = 4
    If IsNull(rsS!Salida) Then sprActivas.Text = "" Else sprActivas.Text = rsS!Salida
    rsS.MoveNext
Next x
rsS.Close

End Sub
