VERSION 5.00
Begin VB.Form mnuPagos 
   BackColor       =   &H00BF6624&
   Caption         =   "Menú de pagos"
   ClientHeight    =   3390
   ClientLeft      =   165
   ClientTop       =   855
   ClientWidth     =   6165
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   3390
   ScaleWidth      =   6165
   StartUpPosition =   3  'Windows Default
   Begin VB.Menu mnuCatalogos 
      Caption         =   "Catálogos"
      Begin VB.Menu mnuProveedores 
         Caption         =   "Proveedores"
      End
   End
   Begin VB.Menu mnuCapturas 
      Caption         =   "Capturas"
      Begin VB.Menu mnuMovimientos 
         Caption         =   "Movimietos"
      End
      Begin VB.Menu mnuContraRecibos 
         Caption         =   "ContraRecibos"
      End
   End
   Begin VB.Menu mnuConsultas 
      Caption         =   "Consultas"
      Begin VB.Menu mnuRelacionCargosOC 
         Caption         =   "Relación de cargos por OC"
      End
      Begin VB.Menu mnuSaldosVencidos 
         Caption         =   "Saldos vencidos"
      End
      Begin VB.Menu mnuConsPagos 
         Caption         =   "Consulta Pagos"
      End
   End
   Begin VB.Menu mnuReportes 
      Caption         =   "Reportes"
      Begin VB.Menu mnuAuxMov 
         Caption         =   "Auxiliar de movimientos"
      End
      Begin VB.Menu mnuAntiguedadSaldos 
         Caption         =   "Antigüedad de saldos"
      End
      Begin VB.Menu mnuMovimientosPorConcepto 
         Caption         =   "Movimientos por concepto"
      End
      Begin VB.Menu mnuAbonosxDoc 
         Caption         =   "Abonos por documento"
      End
      Begin VB.Menu mnuDocAfectadosXAbono 
         Caption         =   "Documentos afectados por abono"
      End
      Begin VB.Menu mnuEdoCtaAlCorte 
         Caption         =   "Estado de cuenta al corte"
      End
      Begin VB.Menu mnuSepara2 
         Caption         =   "-"
      End
      Begin VB.Menu mnuConsultaCargosConOC 
         Caption         =   "Consulta cargos con OC"
      End
   End
   Begin VB.Menu mnuSalir 
      Caption         =   "Salir"
   End
End
Attribute VB_Name = "mnuPagos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub mnuAbonosxDoc_Click()
    frmRepAbonosPorDocumentoPag.Show
End Sub

Private Sub mnuAntiguedadSaldos_Click()
    frmRepAntiguedadSaldosPag.Show
End Sub

Private Sub mnuAuxMov_Click()
    frmAuxDeMovimientosPag.Show
End Sub

Private Sub mnuConsPagos_Click()
frmConsultaPagos.Show
End Sub

Private Sub mnuConsultaCargosConOC_Click()
    frmConsultaCargosConOC.Show
End Sub

Private Sub mnuContraRecibos_Click()
frmContraREcibos.Show
End Sub

Private Sub mnuDocAfectadosXAbono_Click()
    frmRepDocumentosAfectxAbonoPag.Show
End Sub

Private Sub mnuEdoCtaAlCorte_Click()
    frmEdoCtasProvAlCorte.Show
End Sub

Private Sub mnuMovimientos_Click()
    frmPagos.Show
End Sub

Private Sub mnuMovimientosPorConcepto_Click()
    frmMovXConceptoPag.Show
End Sub

Private Sub mnuRelacionCargosOC_Click()
    frmConsultaCargosConOC.Show
End Sub

Private Sub mnuSaldosVencidos_Click()
    frmSaldosVencidosProv.Show
End Sub

Private Sub mnuSalir_Click()
    Unload Me
End Sub

Private Sub MovXConcepto_Click()
    frmMovXConceptoPag.Show
End Sub
