VERSION 5.00
Begin VB.Form frmImprimirExistenciasMP 
   Caption         =   "Imprimir"
   ClientHeight    =   3090
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8235
   LinkTopic       =   "Form1"
   ScaleHeight     =   3090
   ScaleWidth      =   8235
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame6 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Reporte de Toma de Inventarios"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   915
      Left            =   75
      TabIndex        =   1
      Top             =   150
      Width           =   3840
      Begin VB.TextBox txtTipoMat 
         Alignment       =   2  'Center
         Height          =   360
         Left            =   2550
         TabIndex        =   4
         Top             =   225
         Visible         =   0   'False
         Width           =   1065
      End
      Begin VB.OptionButton optTodosTipos 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Todos"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   150
         TabIndex        =   3
         Top             =   300
         Value           =   -1  'True
         Width           =   765
      End
      Begin VB.OptionButton optUnTipo 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Solo uno"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1350
         TabIndex        =   2
         Top             =   300
         Width           =   990
      End
      Begin VB.Label lblTipoMat 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   5
         Top             =   600
         Width           =   3315
      End
   End
   Begin VB.CommandButton cmdImprime 
      Caption         =   "Imprimir"
      Height          =   540
      Left            =   1425
      TabIndex        =   0
      Top             =   2025
      Width           =   1515
   End
End
Attribute VB_Name = "frmImprimirExistenciasMP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdimprime_click()
arTomaInventario.dc.ConnectionString = de.cn.ConnectionString
If optTodosTipos Then
arTomaInventario.dc.Source = "select a.cveAlmacen, a.Almacen, m.cveMaterial, m.Material, u.Unidad as unidadCpa, i.existencia, m.Descontinuado, tm.TipoMat, m.CostoA, m.CostoB, i.Existencia * m.CostoA as ImporteA from InventarioMP i inner join Almacenes a on i.Almacen = a.cveAlmacen inner join Materiales m on i.Material = m.cveMaterial inner join UnidadesMP u on m.UnidadCpa = u.cveUnidad inner join TipoMateriales tm on m.TipoMat = tm.cveTipoMat Where i.existencia >= 0 order by m.material "
Else
arTomaInventario.dc.Source = "select a.cveAlmacen, a.Almacen, m.cveMaterial, m.Material, u.Unidad as unidadCpa, i.existencia, m.Descontinuado, tm.TipoMat, m.CostoA, m.CostoB, i.Existencia * m.CostoA as ImporteA from InventarioMP i inner join Almacenes a on i.Almacen = a.cveAlmacen inner join Materiales m on i.Material = m.cveMaterial inner join UnidadesMP u on m.UnidadCpa = u.cveUnidad inner join TipoMateriales tm on m.TipoMat = tm.cveTipoMat Where i.existencia >= 0 and m.TipoMat=" & txtTipoMat & " order by m.material "
End If
arTomaInventario.Show
End Sub

Private Sub optTodosTipos_Click()
    txtTipoMat.Visible = False
    lblTipoMat.Visible = False
    
End Sub
Private Sub optUnTipo_Click()
    txtTipoMat.Visible = True
    lblTipoMat.Visible = True
    txtTipoMat = ""
    
    txtTipoMat.SetFocus
End Sub

Private Sub txtTipoMat_Change()
    lblTipoMat = ""
    
End Sub

Private Sub txtTipoMat_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtTipoMat) = "" Then
            varAyudaCatalogo = "TipoMateriales"
            frmAyudaCatalogos.Show 1
            txtTipoMat = varcveAyuda
        End If
        
        txtTipoMat_Validate True
        If Trim(txtTipoMat) <> "" Then cmdImprime.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtTipoMat_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtTipoMat) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from tipomateriales where cvetipomat = " & Val(txtTipoMat), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtTipoMat = rs!cvetipomat
        lblTipoMat = rs!tipomat
    Else
        MsgBox "No existe tipo de material con la clave indicada.", vbCritical, "Mensaje"
        txtTipoMat = ""
        Exit Sub
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

