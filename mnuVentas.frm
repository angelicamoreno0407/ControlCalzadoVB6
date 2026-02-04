VERSION 5.00
Begin VB.Form mnuVentas 
   BackColor       =   &H00BF6624&
   Caption         =   "Menú de ventas"
   ClientHeight    =   3645
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   8730
   LinkTopic       =   "Form1"
   ScaleHeight     =   3645
   ScaleWidth      =   8730
   StartUpPosition =   2  'CenterScreen
   Begin VB.Menu mnuCatalogos 
      Caption         =   "Catálogos"
      Begin VB.Menu mnuPaises 
         Caption         =   "Paises"
      End
      Begin VB.Menu mnuEstados 
         Caption         =   "Estados"
      End
      Begin VB.Menu mnuCiudades 
         Caption         =   "Ciudades"
      End
      Begin VB.Menu mnuEmpresa 
         Caption         =   "Empresa"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuSeriesFolios 
         Caption         =   "Series y folios"
      End
      Begin VB.Menu mnuVendedores 
         Caption         =   "Vendedores"
      End
      Begin VB.Menu mnuClientes 
         Caption         =   "Clientes"
      End
      Begin VB.Menu mnuRazonesSociales 
         Caption         =   "Razones sociales"
      End
      Begin VB.Menu mnuEquivalenciaEstilos 
         Caption         =   "Equivalencia de estilos (Cliente)"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuEquivalenciaComb 
         Caption         =   "Equivalencia de combinaciones (Cliente)"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuListaPreciosXCte 
         Caption         =   "Lista de precios por cliente"
      End
      Begin VB.Menu mnuSepara1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuCodigosPakar 
         Caption         =   "Códigos Pakar"
      End
   End
   Begin VB.Menu mnuCapturas 
      Caption         =   "Capturas"
      Begin VB.Menu mnuPedidos 
         Caption         =   "Pedidos"
      End
      Begin VB.Menu mnuEspeciales 
         Caption         =   "Pedidos especiales"
         Begin VB.Menu mnuPakar 
            Caption         =   "Pakar"
         End
      End
      Begin VB.Menu mnuFacturas 
         Caption         =   "Facturas"
      End
   End
   Begin VB.Menu mnuReportes 
      Caption         =   "Reportes"
      Begin VB.Menu mnuVentasdeldia 
         Caption         =   "Ventas del día"
      End
      Begin VB.Menu mnuCtarCteYProd 
         Caption         =   "Vtas. por cliente y producto"
      End
      Begin VB.Menu mnuVentasXEstilo 
         Caption         =   "Ventas por estilo"
      End
      Begin VB.Menu mnuVtasPorLote 
         Caption         =   "Ventas por lote"
      End
      Begin VB.Menu estPProducto 
         Caption         =   "Estadisticas por producto"
      End
      Begin VB.Menu mnuEstadoPedidos 
         Caption         =   "Estado de pedidos"
      End
      Begin VB.Menu mnuAuxClientes 
         Caption         =   "Auxiliar de Movimiento de Clientes"
      End
      Begin VB.Menu mnuAntg 
         Caption         =   "Antigüedad de saldos de Clientes"
      End
   End
   Begin VB.Menu mnuConsultas 
      Caption         =   "Consultas"
      Begin VB.Menu mnunProductos 
         Caption         =   "Productos"
      End
   End
   Begin VB.Menu mnuSalir 
      Caption         =   "Salir"
   End
End
Attribute VB_Name = "mnuVentas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub estPProducto_Click()
    frmEstadistica.Show
End Sub

Private Sub mnuAntg_Click()
 frmRepAntiguedadSaldosCob.Show
End Sub

Private Sub mnuAuxClientes_Click()
 frmAuxDeMovimientosCob.Show
End Sub

Private Sub mnuCiudades_Click()
    frmCiudades.Show
End Sub

Private Sub mnuClientes_Click()
    frmClientes.Show
End Sub

Private Sub mnuCodigosPakar_Click()
    frmCodigosPakar.Show
End Sub

Private Sub mnuCtarCteYProd_Click()
    frmRepVtasPorCteYProd.Show
End Sub

Private Sub mnuEmpresa_Click()
    frmEmpresa.Show
End Sub

Private Sub mnuEstadoPedidos_Click()
    frmRepDetalladoEdoPedido.Show
End Sub

Private Sub mnuEstados_Click()
    frmEstados.Show
End Sub

Private Sub mnuFacturas_Click()
    frmFacturas.Show
End Sub

Private Sub mnuListaPreciosXCte_Click()
    frmListaPreciosPT.Show
End Sub

Private Sub mnunProductos_Click()
    frmAyudaProductos.Show 1
End Sub

Private Sub mnuPaises_Click()
    frmPaises.Show
End Sub

Private Sub mnuPakar_Click()
    FrmImportarPedidoPakar.Show
End Sub

Private Sub mnuPedidos_Click()
    frmPedidos.Show
End Sub

Private Sub mnuRazonesSociales_Click()
    frmRazonesSociales.Show
End Sub

Private Sub mnuSalir_Click()
    Unload Me
End Sub

Private Sub mnuSeriesFolios_Click()
    frmSeriesFolio.Show
End Sub

Private Sub mnuVendedores_Click()
    frmVendedores.Show
End Sub

Private Sub mnuVentasdeldia_Click()
    frmRepVtasDelDia.Show
End Sub

Private Sub mnuVentasXEstilo_Click()
    frmReportedeVentasXEstilo.Show
End Sub

Private Sub mnuVtasPorLote_Click()
    frmConsultaVtasPorLote.Show
End Sub
