VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmConsMatPend 
   BackColor       =   &H8000000D&
   Caption         =   "Consulta de Materiales Pendientes por Explosión"
   ClientHeight    =   13770
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   20370
   ForeColor       =   &H00000000&
   LinkTopic       =   "Form1"
   ScaleHeight     =   13770
   ScaleWidth      =   20370
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame3 
      BackColor       =   &H8000000D&
      Caption         =   "Diferencia"
      ForeColor       =   &H8000000E&
      Height          =   765
      Left            =   225
      TabIndex        =   14
      Top             =   300
      Width           =   9615
      Begin VB.CommandButton btnMostrar 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Mostrar Explosiones"
         CausesValidation=   0   'False
         DragIcon        =   "frmConsMatPend.frx":0000
         Height          =   510
         Left            =   8025
         MaskColor       =   &H8000000D&
         Picture         =   "frmConsMatPend.frx":08CA
         Style           =   1  'Graphical
         TabIndex        =   21
         ToolTipText     =   "Imprimir"
         Top             =   225
         Width           =   1335
      End
      Begin VB.OptionButton optAbiertas 
         BackColor       =   &H00BF6624&
         Caption         =   "Explosiones Abiertas"
         ForeColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   900
         TabIndex        =   16
         Top             =   150
         Value           =   -1  'True
         Width           =   2850
      End
      Begin VB.OptionButton OptCerradas 
         BackColor       =   &H00BF6624&
         Caption         =   "Explosiones Cerradas"
         ForeColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   900
         TabIndex        =   15
         Top             =   450
         Width           =   2925
      End
      Begin MSComCtl2.DTPicker dtpDel 
         Height          =   315
         Left            =   4350
         TabIndex        =   17
         Top             =   300
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         _Version        =   393216
         Format          =   67174401
         CurrentDate     =   43539
      End
      Begin MSComCtl2.DTPicker dtpAl 
         Height          =   315
         Left            =   6225
         TabIndex        =   18
         Top             =   300
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         _Version        =   393216
         Format          =   67174401
         CurrentDate     =   43539
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "al"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   5925
         TabIndex        =   20
         Top             =   375
         Width           =   240
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "del"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   3975
         TabIndex        =   19
         Top             =   375
         Width           =   315
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H8000000D&
      Caption         =   "Filtro"
      ForeColor       =   &H8000000E&
      Height          =   2565
      Left            =   7800
      TabIndex        =   9
      Top             =   1200
      Width           =   6840
      Begin VB.TextBox txtMaterial 
         Height          =   390
         Left            =   300
         TabIndex        =   13
         Top             =   1500
         Width           =   5340
      End
      Begin VB.TextBox txtProveedor 
         Height          =   390
         Left            =   300
         TabIndex        =   11
         Top             =   600
         Width           =   5340
      End
      Begin VB.Label Label1 
         BackColor       =   &H8000000D&
         Caption         =   "Material: (Descripcion)"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   315
         Index           =   3
         Left            =   300
         TabIndex        =   12
         Top             =   1200
         Width           =   2040
      End
      Begin VB.Label Label1 
         BackColor       =   &H8000000D&
         Caption         =   "Proveedor: (Nombre)"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   315
         Index           =   2
         Left            =   300
         TabIndex        =   10
         Top             =   300
         Width           =   2040
      End
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Buscar Detalles"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   16125
      Picture         =   "frmConsMatPend.frx":1194
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   3000
      Width           =   2385
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H8000000D&
      Caption         =   "Diferencia"
      ForeColor       =   &H8000000E&
      Height          =   1515
      Left            =   14700
      TabIndex        =   4
      Top             =   1200
      Width           =   4590
      Begin VB.OptionButton opAgrupado 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   300
         TabIndex        =   7
         Top             =   1050
         Width           =   3600
      End
      Begin VB.OptionButton optExceso 
         BackColor       =   &H00BF6624&
         Caption         =   "Surtido en exceso"
         ForeColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   300
         TabIndex        =   6
         Top             =   675
         Width           =   3600
      End
      Begin VB.OptionButton optPendientes 
         BackColor       =   &H00BF6624&
         Caption         =   "Pendientes de surtir"
         ForeColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   300
         TabIndex        =   5
         Top             =   300
         Value           =   -1  'True
         Width           =   3600
      End
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   8940
      Left            =   900
      TabIndex        =   1
      Top             =   4350
      Width           =   17715
      _Version        =   524288
      _ExtentX        =   31247
      _ExtentY        =   15769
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
      MaxCols         =   10
      MaxRows         =   1
      SpreadDesigner  =   "frmConsMatPend.frx":15F1
   End
   Begin FPSpreadADO.fpSpread sprEnc 
      Height          =   2565
      Left            =   150
      TabIndex        =   0
      Top             =   1275
      Width           =   7515
      _Version        =   524288
      _ExtentX        =   13256
      _ExtentY        =   4524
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
      SpreadDesigner  =   "frmConsMatPend.frx":1C2F
   End
   Begin VB.Line Line2 
      BorderColor     =   &H8000000E&
      X1              =   825
      X2              =   375
      Y1              =   4875
      Y2              =   4875
   End
   Begin VB.Line Line1 
      BorderColor     =   &H8000000E&
      X1              =   375
      X2              =   375
      Y1              =   3675
      Y2              =   4875
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Caption         =   "Detalles:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   315
      Index           =   1
      Left            =   900
      TabIndex        =   3
      Top             =   3900
      Width           =   2040
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Caption         =   "Explosion:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   315
      Index           =   0
      Left            =   225
      TabIndex        =   2
      Top             =   0
      Width           =   2040
   End
End
Attribute VB_Name = "frmConsMatPend"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub btnMostrar_Click()
If optAbiertas Then
    LLENAENC
Else
    LLENAENCCerradas
End If
End Sub

Private Sub Command1_Click()
LlenaGrid
End Sub



Private Sub Form_Load()
LLENAENC
dtpDel = Date
dtpAl = Date
sprEnc.Col = 5
sprEnc.ColHidden = True
sprEnc.Col = 4
sprEnc.ColHidden = False
dtpDel.Visible = False
dtpAl.Visible = False
Label2.Visible = False
Label3.Visible = False



End Sub
Private Sub LLENAENC()
Dim RSEncExplosionesPend As ADODB.Recordset
Set RSEncExplosionesPend = New ADODB.Recordset
RSEncExplosionesPend.Open "SELECT distinct a.Explosion ,(select count(p.Material) from vwexplosionespendientes p where p.cantapedir>p.cantsurtida and p.explosion=a.explosion) as materiales ,a.FechaEntrega From vwExplosionesPendientes a group by  a.Explosion ,a.FechaEntrega order by a.explosion desc ", de.cn, adOpenKeyset, adLockPessimistic
Dim x
sprEnc.MaxRows = 0
sprEnc.MaxRows = RSEncExplosionesPend.RecordCount
For x = 1 To RSEncExplosionesPend.RecordCount
    sprEnc.Row = x
    sprEnc.Col = 1
    sprEnc.Text = RSEncExplosionesPend!FechaEntrega
    sprEnc.Col = 2
    sprEnc.Text = RSEncExplosionesPend!Explosion
    sprEnc.Col = 3
    sprEnc.Text = RSEncExplosionesPend!materiales
    RSEncExplosionesPend.MoveNext
Next x
If sprEnc.MaxRows > 0 Then LlenaGrid Else sprDet.MaxRows = 0
End Sub
Private Sub LLENAENCCerradas()

Dim RSEncExplosionesPend As ADODB.Recordset
Set RSEncExplosionesPend = New ADODB.Recordset
RSEncExplosionesPend.Open "SELECT distinct a.Explosion ,(select count(p.Material) from vwexplosionescerradas p where p.cantapedir>p.cantsurtida and p.explosion=a.explosion) as materiales ,a.FechaEntrega From vwExplosionescerradas a where a.fechaentrega between '" & FechaFormatoSQL(dtpDel) & "'  and '" & FechaFormatoSQL(dtpAl) & "'   group by  a.Explosion ,a.FechaEntrega order by a.explosion desc ", de.cn, adOpenKeyset, adLockPessimistic
Dim x
sprEnc.MaxRows = 0
sprEnc.MaxRows = RSEncExplosionesPend.RecordCount
For x = 1 To RSEncExplosionesPend.RecordCount
    sprEnc.Row = x
    sprEnc.Col = 1
    sprEnc.Text = RSEncExplosionesPend!FechaEntrega
    sprEnc.Col = 2
    sprEnc.Text = RSEncExplosionesPend!Explosion
    sprEnc.Col = 3
    sprEnc.Text = RSEncExplosionesPend!materiales
    RSEncExplosionesPend.MoveNext
Next x
If sprEnc.MaxRows > 0 Then LlenaGrid Else sprDet.MaxRows = 0
End Sub
Private Sub opAgrupado_Click()
sprDet.MaxRows = 0
LlenaGrid
End Sub

Private Sub optAbiertas_Click()
dtpDel = Date
dtpAl = Date
sprEnc.Col = 5
sprEnc.ColHidden = True
sprEnc.Col = 4
sprEnc.ColHidden = False
dtpDel.Visible = False
dtpAl.Visible = False
Label2.Visible = False
Label3.Visible = False
LLENAENC
End Sub

Private Sub OptCerradas_Click()
dtpDel = Date
dtpAl = Date
sprEnc.Col = 5
sprEnc.ColHidden = False
sprEnc.Col = 4
sprEnc.ColHidden = True
dtpDel.Visible = True
dtpAl.Visible = True
Label2.Visible = True
Label3.Visible = True

LLENAENCCerradas
End Sub

Private Sub optExceso_Click()
sprDet.MaxRows = 0
LlenaGrid
End Sub

Private Sub optPendientes_Click()
sprDet.MaxRows = 0
LlenaGrid
End Sub

Private Sub sprEnc_ButtonClicked(ByVal Col As Long, ByVal Row As Long, ByVal ButtonDown As Integer)
    On Error GoTo errores
    
    varAutorizado = "NO AUTORIZADO"
    varProceso = "AbrirCerrarExplosion"
    frmContraseña.Show 1
    
    If varAutorizado = "NO AUTORIZADO" Then
     MsgBox "Usuario no Autorizado", vbInformation, "CCalzado"
     Exit Sub
    End If
     
     Dim EXPL
    sprEnc.Col = 2
    sprEnc.Row = sprEnc.ActiveRow
    EXPL = sprEnc.Text
    If Col = 4 Then
         If EXPL = "" Then MsgBox "Favor de indicar el Explosion", vbCritical, "Mensaje": Exit Sub
        If MsgBox("Confirme que desea cerrar la explosión   :   " & EXPL & ".  ¿Desea continuar ?", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I O N   !!") = vbNo Then Exit Sub
         de.cn.BeginTrans
        ''estatus de la factura a = activa , d = desactivada
        de.cn.Execute "update  ExplosionDeMP  set EstatusExp = 'D',usuariocierre= " & varUsuario & ",fechacierre='" & FechaYHoraServidor & "' WHERE EXPLOSION = " & EXPL & " "
        de.cn.CommitTrans
        MsgBox "Explosión finalizada con éxito", vbExclamation, "MENSAJE"
    End If
    
    If Col = 5 Then
        
         If EXPL = "" Then MsgBox "Favor de indicar el Explosion", vbCritical, "Mensaje": Exit Sub
        If MsgBox("Confirme que desea abrir la explosión   :   " & EXPL & ".  ¿Desea continuar ?", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I O N   !!") = vbNo Then Exit Sub
            
        ''estatus de la factura a = activa , d = desactivada
        'de.cn.Execute "update  ExplosionDeMP  set EstatusExp = 'A',usuariocierre= " & varUsuario & ",fechacierre='" & FechaYHoraServidor & "' WHERE EXPLOSION = " & EXPL & " "
        de.cn.BeginTrans
        de.cn.Execute "update  ExplosionDeMP  set EstatusExp = 'A',usuarioapertura= " & varUsuario & ",fechaapertura='" & FechaYHoraServidor & "' WHERE EXPLOSION = " & EXPL & ""
        de.cn.CommitTrans
        MsgBox "Explosión Abierta con éxito", vbExclamation, "MENSAJE"
    End If
    If optAbiertas Then
        LLENAENC
    Else
        LLENAENCCerradas
    End If
    Exit Sub
errores:
    MsgBox Err.Description, vbCritical, "Error al cerrar o abrir explosion"
    de.cn.RollbackTrans
End Sub

Private Sub sprEnc_Click(ByVal Col As Long, ByVal Row As Long)
If Col < 4 Then
sprDet.MaxRows = 0
txtProveedor = ""
txtMaterial = ""
LlenaGrid
End If
End Sub

Private Sub LlenaGrid()
Dim Filtro
Dim rsDet As ADODB.Recordset
Set rsDet = New ADODB.Recordset
Filtro = ""
If optPendientes Then
    Filtro = " cantapedir>cantsurtida and "
End If
If optExceso Then
    Filtro = " cantapedir<cantsurtida and "
End If
Dim EXPL
sprEnc.Col = 2
sprEnc.Row = sprEnc.ActiveRow
EXPL = sprEnc.Text
If optAbiertas Then
    rsDet.Open " SELECT * FROM VWEXPLOSIONESPENDIENTES  WHERE " & Filtro & " EXPLOSION= " & EXPL & " and proveedor like '%" & txtProveedor & "%' and material like '%" & txtMaterial & "%' union select * from vwexplosionesextras where " & Filtro & " EXPLOSION= " & EXPL & " and proveedor like '%" & txtProveedor & "%' and material like '%" & txtMaterial & "%' ORDER BY proveedor,material", de.cn, adOpenKeyset, adLockReadOnly
Else
    rsDet.Open " SELECT * FROM VWEXPLOSIONEScerradas  WHERE " & Filtro & " EXPLOSION= " & EXPL & " and proveedor like '%" & txtProveedor & "%' and material like '%" & txtMaterial & "%' union select * from vwexplosionesextras where " & Filtro & " EXPLOSION= " & EXPL & " and proveedor like '%" & txtProveedor & "%' and material like '%" & txtMaterial & "%' ORDER BY proveedor,material", de.cn, adOpenKeyset, adLockReadOnly
End If
sprDet.MaxRows = 0
sprDet.MaxRows = rsDet.RecordCount
For x = 1 To rsDet.RecordCount
    sprDet.Row = x
    sprDet.Col = 1
    sprDet.Text = rsDet!Explosion
    sprDet.Col = 2
    sprDet.Text = rsDet!cveProveedor
    sprDet.Col = 3
    sprDet.Text = rsDet!Proveedor
    sprDet.Col = 4
    sprDet.Text = rsDet!cvematerial
    sprDet.Col = 5
    sprDet.Text = rsDet!Material
     sprDet.Col = 6
    sprDet.Text = Format(rsDet!cantexplosion, "###,##0.00")
    sprDet.Col = 7
    sprDet.Text = Format(rsDet!Existencia, "###,##0.00")
    sprDet.Col = 8
    sprDet.Text = Format(rsDet!cantapedir, "###,##0.00")
    sprDet.Col = 9
    sprDet.Text = Format(rsDet!cantsurtida, "###,##0.00")
    sprDet.Col = 10
    If rsDet!cantsurtida > rsDet!cantapedir Then sprDet.ForeColor = &HC0& Else sprDet.ForeColor = &H0&
    sprDet.Text = Format(rsDet!cantapedir - rsDet!cantsurtida, "###,##0.00")
    

rsDet.MoveNext
Next x



End Sub

Private Sub txtMaterial_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then Command1_Click
End Sub

Private Sub txtProveedor_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then Command1_Click
End Sub
