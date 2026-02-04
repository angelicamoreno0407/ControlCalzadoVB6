VERSION 5.00
Begin VB.Form mnuCostos 
   BackColor       =   &H00BF6624&
   Caption         =   "Menú de costos de producción"
   ClientHeight    =   3090
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   3090
   ScaleWidth      =   4680
   StartUpPosition =   2  'CenterScreen
   Begin VB.Menu mnuCatalogos 
      Caption         =   "Catálogos"
      Begin VB.Menu mnuHormas 
         Caption         =   "Hormas"
      End
      Begin VB.Menu mnuMarcas 
         Caption         =   "Marcas"
      End
      Begin VB.Menu mnuEstilos 
         Caption         =   "Estilos"
      End
      Begin VB.Menu mnuCorridas 
         Caption         =   "Corridas"
      End
      Begin VB.Menu mnuCombinaciones 
         Caption         =   "Combinaciones"
      End
      Begin VB.Menu mnuProductos 
         Caption         =   "Productos"
      End
      Begin VB.Menu mnuAsignaFotosProductos 
         Caption         =   "Asignación de fotos a productos"
      End
      Begin VB.Menu mnuPiezasConsumo 
         Caption         =   "Piezas para consumos"
      End
      Begin VB.Menu mnuFracciones 
         Caption         =   "Fracciones"
      End
      Begin VB.Menu mnuComplementosProd 
         Caption         =   "Complementos de producto"
      End
      Begin VB.Menu mnuEquivalenciasProd 
         Caption         =   "Equivalencias de productos por cliente"
      End
      Begin VB.Menu mnuSepara1 
         Caption         =   "-"
      End
      Begin VB.Menu perCostos 
         Caption         =   "Porcentajes de costos"
      End
      Begin VB.Menu mnuTipoGastosParaCosteo 
         Caption         =   "Tipo de gastos para costeo de PT"
      End
      Begin VB.Menu mnuGastosCosteoPT 
         Caption         =   "Gastos para costeo de PT"
      End
      Begin VB.Menu mnuAvances 
         Caption         =   "Avances"
         Visible         =   0   'False
         Begin VB.Menu mnuProcesosProd 
            Caption         =   "Procesos de producción"
         End
         Begin VB.Menu mnuMaquiladorasProd 
            Caption         =   "Maquiladoras para producción"
         End
         Begin VB.Menu mnuBandasProd 
            Caption         =   "Bandas de producción"
         End
         Begin VB.Menu mnuAsignacionProcesos 
            Caption         =   "Asignación de Procesos"
         End
      End
   End
   Begin VB.Menu mnuCapturas 
      Caption         =   "Capturas"
      Begin VB.Menu mnuConsumosXProd 
         Caption         =   "Consumos por producto"
      End
      Begin VB.Menu mnuConsumosXComb 
         Caption         =   "Consumos por combinaciones"
      End
      Begin VB.Menu mnuCopiaConsumos 
         Caption         =   "Copiar consumos"
      End
      Begin VB.Menu mnuRevyLib 
         Caption         =   "Revisión y Liberación Masiva de Productos"
      End
      Begin VB.Menu mnuManoObra 
         Caption         =   "Mano de obra"
      End
      Begin VB.Menu mnuMobraMasiva 
         Caption         =   "Mano de obra (Masiva)"
      End
      Begin VB.Menu mnuComplementosPorProd 
         Caption         =   "Complementos por producto"
      End
      Begin VB.Menu mnuActualizacionMasivaMateriales 
         Caption         =   "Actualización masiva de materiales x Producto"
      End
      Begin VB.Menu mnuactmatxpza 
         Caption         =   "Actualizacion masiva de materiales x Pieza"
      End
      Begin VB.Menu mnuActualizacionMasivaMObra 
         Caption         =   "Actualización masiva de mano de obra"
      End
   End
   Begin VB.Menu mnuReportes 
      Caption         =   "Reportes"
      Begin VB.Menu mnuRepManoObra 
         Caption         =   "Mano de obra"
      End
      Begin VB.Menu mnuHojaCostos 
         Caption         =   "Hoja de costos"
      End
   End
   Begin VB.Menu mnuProcesos 
      Caption         =   "Procesos"
      Begin VB.Menu mnuActualizaCostos 
         Caption         =   "Actualiza costos de consumos"
      End
   End
   Begin VB.Menu mnuSalir 
      Caption         =   "Salir"
   End
End
Attribute VB_Name = "mnuCostos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub mnuactmatxpza_Click()
frmActualizaMaterialConsumosxpieza.Show
End Sub

Private Sub mnuActualizacionMasivaMateriales_Click()
    frmActualizaMaterialConsumos.Show
End Sub

Private Sub mnuActualizacionMasivaMObra_Click()
    frmActualizaCostoManoObra.Show
End Sub

Private Sub mnuActualizaCostos_Click()
    frmActualizaCostosdeConsumos.Show
End Sub

Private Sub mnuAsignacionProcesos_Click()
    frmAsignaciondeProcesos.Show
End Sub

Private Sub mnuAsignaFotosProductos_Click()
    frmAsignacionFotosProductos.Show
End Sub

Private Sub mnuBandasProd_Click()
    frmBandasProd.Show
End Sub

Private Sub mnuCombinaciones_Click()
    frmCombinaciones.Show
End Sub

Private Sub mnuComplementosPorProd_Click()
    frmCapComplementosProductos.Show
End Sub

Private Sub mnuComplementosProd_Click()
    frmComplementosProducto.Show
End Sub

Private Sub mnuConsumosXComb_Click()
    frmConsumosPorCombinaciones.Show
End Sub

Private Sub mnuConsumosXProd_Click()
    frmConsumosXProducto.Show
End Sub

Private Sub mnuCopiaConsumos_Click()
    frmCopiadeConsumosPorProducto.Show
End Sub

Private Sub mnuCorridas_Click()
    frmCorridas.Show
End Sub

Private Sub mnuEquivalenciasProd_Click()
    frmEquivalenciaProductos.Show
End Sub

Private Sub mnuEstilos_Click()
    frmEstilos.Show
End Sub

Private Sub mnuFracciones_Click()
    frmCatFracciones.Show
End Sub

Private Sub mnuGastosCosteoPT_Click()
    frmGastosCosteoPT.Show
End Sub

Private Sub mnuHojaCostos_Click()
    frmImprimeHojaDeCostos.Show
End Sub

Private Sub mnuHormas_Click()
    frmHormas.Show
End Sub

Private Sub mnuManoObra_Click()
    frmMObra.Show
End Sub

Private Sub mnuMaquiladorasProd_Click()
    frmMaquiladoras.Show
End Sub

Private Sub mnuMarcas_Click()
    frmMarcas.Show
End Sub

Private Sub mnuMobraMasiva_Click()
    frmCapMObraMasiva.Show
End Sub

Private Sub mnuPiezasConsumo_Click()
    frmPiezasConsumos.Show
End Sub

Private Sub mnuProcesosProd_Click()
    frmProcesosProd.Show
End Sub

Private Sub mnuProductos_Click()
    frmProductos.Show
End Sub

Private Sub mnuRepManoObra_Click()
    frmImprimeReportedeManodeObra.Show
End Sub

Private Sub mnuRevyLib_Click()
frmLiberacionMasiva.Show
End Sub

Private Sub mnuSalir_Click()
    Unload Me
End Sub

Private Sub mnuTipoGastosParaCosteo_Click()
    frmCatTipoGastosCosteo.Show
End Sub

Private Sub perCostos_Click()
    frmPorcentajesCost.Show
End Sub
