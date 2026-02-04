VERSION 5.00
Begin VB.Form mnuAlmacenPT 
   BackColor       =   &H00BF6624&
   Caption         =   "Menú de almacen de PT"
   ClientHeight    =   7950
   ClientLeft      =   165
   ClientTop       =   855
   ClientWidth     =   11580
   LinkTopic       =   "Form1"
   ScaleHeight     =   7950
   ScaleWidth      =   11580
   StartUpPosition =   3  'Windows Default
   Begin VB.Menu mnuCatalogos 
      Caption         =   "Catálogos"
      Begin VB.Menu mnuAlmcenes 
         Caption         =   "Almacenes"
      End
   End
   Begin VB.Menu mnuCapturas 
      Caption         =   "Capturas"
      Begin VB.Menu mnuMovimientos 
         Caption         =   "Movimientos de Entrada"
      End
      Begin VB.Menu mnuDevoluciones 
         Caption         =   "Devoluciones"
      End
      Begin VB.Menu mnuTraspasos 
         Caption         =   "Traspasos entre almacenes"
      End
      Begin VB.Menu mnucambioForma 
         Caption         =   "Entradas x Cambio de Forma"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuSalidas 
         Caption         =   "Salidas para Ventas"
         Visible         =   0   'False
      End
   End
   Begin VB.Menu mnuConsultas 
      Caption         =   "Consultas"
      Begin VB.Menu mnuInventario 
         Caption         =   "Inventario"
      End
   End
   Begin VB.Menu mnuReportes 
      Caption         =   "Reportes"
      Begin VB.Menu mnuMovKardex 
         Caption         =   "Movimientos de kardex"
      End
      Begin VB.Menu mnuPapeletaEmbarque 
         Caption         =   "Papeleta de Embarque"
      End
   End
   Begin VB.Menu mnuSalir 
      Caption         =   "Salir"
   End
End
Attribute VB_Name = "mnuAlmacenPT"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub mnuAlmcenes_Click()
    frmAlmacenes.Show
End Sub

Private Sub mnucambioForma_Click()
frmmovimientosCambioFormaPT.Show
End Sub

Private Sub mnuDevoluciones_Click()
    frmDevolucionesPT.Show
End Sub

Private Sub mnuInventario_Click()
    frmConsultaInventarioPT.Show
End Sub

Private Sub mnuMovimientos_Click()
    frmMovimientosPT.Show
End Sub

Private Sub mnuMovKardex_Click()
    frmRepKardexPTGral.Show
End Sub

Private Sub mnuPapeletaEmbarque_Click()
frmguias.Show
End Sub

Private Sub mnuSalidas_Click()
frmSalidasAlmacenPT.Show
End Sub

Private Sub mnuSalir_Click()
    Unload Me
End Sub

Private Sub mnuTraspasos_Click()
frmCambioFormaPT2.Show
End Sub
