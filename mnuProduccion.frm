VERSION 5.00
Begin VB.Form mnuProduccion 
   BackColor       =   &H00BF6624&
   Caption         =   "Menú de producción"
   ClientHeight    =   3945
   ClientLeft      =   165
   ClientTop       =   855
   ClientWidth     =   7350
   LinkTopic       =   "Form1"
   ScaleHeight     =   3945
   ScaleWidth      =   7350
   StartUpPosition =   3  'Windows Default
   Begin VB.Menu mnuCatalogos 
      Caption         =   "Catálogos"
      Begin VB.Menu mnuDeptosProd 
         Caption         =   "Departamentos de producción"
      End
      Begin VB.Menu mnuorddep 
         Caption         =   "Ordenar Departamentos de Prod para Destajos"
      End
      Begin VB.Menu mnulispreMaq 
         Caption         =   "Lista de Precios Maquilas"
      End
   End
   Begin VB.Menu mnuAvan 
      Caption         =   "Avances"
      Visible         =   0   'False
      Begin VB.Menu mnuProc 
         Caption         =   "Procesos de Producción"
      End
      Begin VB.Menu mnuOrdenprocesos 
         Caption         =   "Orden de procesos en Modulo de Avanes"
      End
      Begin VB.Menu mnuMaquiladoras 
         Caption         =   "Maquiladoras"
      End
      Begin VB.Menu MnuBandas 
         Caption         =   "Bandas de Producción"
      End
      Begin VB.Menu mnuPlantilla 
         Caption         =   "Plantillas de Procesos"
      End
      Begin VB.Menu mnuAsigPlanProd 
         Caption         =   "Asignacion de plantillas a Productos"
      End
   End
   Begin VB.Menu mnuCapturas 
      Caption         =   "Capturas"
      Begin VB.Menu mnuProgramacionEditable 
         Caption         =   "Programación Editable"
      End
      Begin VB.Menu mnuvalesdestajo2 
         Caption         =   "Vales de destajo"
      End
   End
   Begin VB.Menu mnuProcesos 
      Caption         =   "Procesos"
      Begin VB.Menu DepLotes 
         Caption         =   "Depuración de lotes"
      End
      Begin VB.Menu mnuCierrePagMaq 
         Caption         =   "Cierre Pago a Maquilas"
      End
      Begin VB.Menu mnucierreValesdest 
         Caption         =   "Cierre captura vales de destajos"
      End
   End
   Begin VB.Menu mnuConsultas 
      Caption         =   "Consultas"
      Begin VB.Menu mnuProgramasGenerados 
         Caption         =   "Programas generados"
      End
      Begin VB.Menu mnuConsLotes 
         Caption         =   "Consulta General de Lotificado"
      End
      Begin VB.Menu mnuAvances 
         Caption         =   "Avances"
         Begin VB.Menu mnuAvancesDeProd 
            Caption         =   "Avances de producción"
         End
         Begin VB.Menu ConsSuela 
            Caption         =   "Consulta de Suela"
            Checked         =   -1  'True
         End
         Begin VB.Menu lotesSinProd 
            Caption         =   "Lotes sin entrada a producción"
         End
         Begin VB.Menu mnuInvProdEnProceso 
            Caption         =   "Inventario de producción en proceso"
         End
         Begin VB.Menu mnuCambiarBanda 
            Caption         =   "Cambiar Banda en avances"
         End
      End
   End
   Begin VB.Menu mnuReportes 
      Caption         =   "Reportes"
      Begin VB.Menu mnuTarjetasProd 
         Caption         =   "Tarjetas de producción"
      End
      Begin VB.Menu mnuConcentradoLotificacion 
         Caption         =   "Concentrado de lotificación"
      End
      Begin VB.Menu mnuExplosionMP 
         Caption         =   "Explosión de MP"
      End
      Begin VB.Menu ExpPlantilla 
         Caption         =   "Exportar datos para tarjeta de plantilla"
      End
      Begin VB.Menu mnuvalesdestajo 
         Caption         =   "Vales de destajo"
      End
      Begin VB.Menu mnuvaldesPag 
         Caption         =   "Vales de destajos pagados"
      End
      Begin VB.Menu EtiqCalidad 
         Caption         =   "Etiquetas Control Calidad"
      End
      Begin VB.Menu mnuEtiquetasPT 
         Caption         =   "Etiquetas de PT"
      End
      Begin VB.Menu mnuEstadi 
         Caption         =   "Estadistica Mano de Obra x Par Semanal"
      End
      Begin VB.Menu mnuSepara1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuTarjetasProcesosAvances 
         Caption         =   "Tarjetas de procesos para avances"
      End
      Begin VB.Menu mnusep2 
         Caption         =   "-"
      End
      Begin VB.Menu mnuPagMaq 
         Caption         =   "Pagos Pendientes a Maquilas"
      End
   End
   Begin VB.Menu mnuSalir 
      Caption         =   "Salir"
   End
End
Attribute VB_Name = "mnuProduccion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub ConsSuela_Click()
    frmConsultaSuela.Show
End Sub

Private Sub DepLotes_Click()
    'If varCancelaLote <> 1 Then MsgBox "Usuario No Autorizado": Exit Sub
    frmDepurar.Show
End Sub

Private Sub EtiqCalidad_Click()
 frmEtiqCalidad.Show
End Sub

Private Sub ExpPlantilla_Click()
    frmExportarPlantilla.Show
End Sub

Private Sub lotesSinProd_Click()
    frmConsultaLotesProduccion.Show
End Sub

Private Sub mnuasigplanprod_Click()
frmAsigProdPlantilla.Show
End Sub

Private Sub mnuAvancesDeProd_Click()
    frmConsultaAvances.Show
End Sub

Private Sub MnuBandas_Click()
frmBandasProd.Show
End Sub

Private Sub mnuCambiarBanda_Click()
frmCambiaBanda.Show
End Sub

Private Sub mnuCierrePagMaq_Click()
If permCierrePagoMaq = 0 Then
    MsgBox "Usuario sin permiso para este proceso", vbInformation, "CCalzado"
    Exit Sub
End If

frmCierrePagoMaquilas.Show
End Sub

Private Sub mnucierreValesdest_Click()
frmCierreCapturaValesDestajos.Show
End Sub

Private Sub mnuConcentradoLotificacion_Click()
    frmReporteConcentradodeLotificacion.Show
End Sub

Private Sub mnuConsLotes_Click()
frmConsultaLotesGeneral.Show
End Sub

Private Sub mnuDeptosProd_Click()
    frmDeptosProd.Show
End Sub

Private Sub mnuEstadi_Click()
frmEstadiMO.Show
End Sub

Private Sub mnuEtiquetasPT_Click()
    frmImpEtiquetaPT.Show
End Sub

Private Sub mnuExplosionMP_Click()
    frmRepExplosionMP.Show
End Sub

Private Sub mnuInvProdEnProceso_Click()
    frmConsultaAvancesInventario.Show
End Sub

Private Sub mnulispreMaq_Click()
If PermListaPreciosMaq = 0 Then
    MsgBox "Usuario sin permisos para este modulo", vbInformation, "CCalzado"
    Exit Sub
End If

frmListaPreciosMaq.Show
End Sub

Private Sub mnuMaquiladoras_Click()
frmMaquiladoras.Show
End Sub

Private Sub mnuorddep_Click()
frmOrdenDeptos.Show
End Sub

Private Sub mnuOrdenprocesos_Click()
frmOrdenProcesos.Show
End Sub

Private Sub mnuPagMaq_Click()
frmImpPagoMaquila.Show
End Sub

Private Sub mnuPlantilla_Click()
frmAsignaciondeProcesos.Show
End Sub

Private Sub mnuproc_Click()
frmProcesosProd.Show
End Sub

Private Sub mnuProgramacionEditable_Click()
    frmProgramacionEditable.Show
End Sub

Private Sub mnuProgramasGenerados_Click()
    frmConsultaProgramasGenerados.Show
End Sub

Private Sub mnuSalir_Click()
    Unload Me
End Sub

Private Sub mnuTarjetasProcesosAvances_Click()
    frmImpCodProc.Show
End Sub

Private Sub mnuTarjetasProd_Click()
    frmImpTarjetasProd.Show
End Sub

Private Sub mnuvaldesPag_Click()
frmRepValesDestajosPagados.Show
End Sub

Private Sub mnuValesDestajo_Click()
    frmImpValesDestajosProd.Show
End Sub

Private Sub mnuvalesdestajo2_Click()
frmCapturaValesDestajos.Show
End Sub
