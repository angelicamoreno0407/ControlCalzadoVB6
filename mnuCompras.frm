VERSION 5.00
Begin VB.Form mnuCompras 
   BackColor       =   &H00BF6624&
   Caption         =   "Menú de compras"
   ClientHeight    =   3900
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   6210
   LinkTopic       =   "Form1"
   ScaleHeight     =   3900
   ScaleWidth      =   6210
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnActualizaExistenciasMP 
      Caption         =   "Actualiza existencias MP en base a Kardex"
      Height          =   315
      Left            =   900
      TabIndex        =   0
      Top             =   225
      Visible         =   0   'False
      Width           =   4215
   End
   Begin VB.Menu mnuCatalogos 
      Caption         =   "Catálogos"
      Begin VB.Menu mnuAlmacen 
         Caption         =   "Almacenes"
      End
      Begin VB.Menu mnuUnidades 
         Caption         =   "Unidades"
      End
      Begin VB.Menu mnuProveedores 
         Caption         =   "Proveedores"
      End
      Begin VB.Menu mnuRazonesSociales 
         Caption         =   "Razones sociales"
      End
      Begin VB.Menu mnuClasesMP 
         Caption         =   "Clases MP"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuTipoMaterial 
         Caption         =   "Tipo de materiales"
      End
      Begin VB.Menu mnuMateriales 
         Caption         =   "Materiales"
      End
   End
   Begin VB.Menu mnuCapturas 
      Caption         =   "Capturas"
      Begin VB.Menu mnuGeneraExplosionParaODC 
         Caption         =   "Generar explosión para O de C"
      End
      Begin VB.Menu mnuOrdenesdeCompra 
         Caption         =   "Ordenes de compra"
      End
      Begin VB.Menu mnuConsyCierre 
         Caption         =   "Consulta y Cierre de Explosiones Pendientes"
      End
      Begin VB.Menu mnuEntradas 
         Caption         =   "Entradas "
      End
      Begin VB.Menu mnuEntradasPorODC 
         Caption         =   "Entradad por O de C"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuEntradasGen 
         Caption         =   "Compras Especiales"
      End
      Begin VB.Menu mnuSalidas 
         Caption         =   "Salidas"
      End
      Begin VB.Menu mnuDevoluciones 
         Caption         =   "Devoluciones"
      End
      Begin VB.Menu mnuSepara1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuAbrirCerrarODC 
         Caption         =   "Abrir/Concluir O de C"
      End
      Begin VB.Menu mnuGeneraPaqueteDocumentosCpas 
         Caption         =   "Generar paquete de documentos de compras"
      End
      Begin VB.Menu RecPaq 
         Caption         =   "Recibir Paquetes"
      End
      Begin VB.Menu Actualizacion 
         Caption         =   "Actualizacion Masiva de Precios"
      End
      Begin VB.Menu frmAuditarDocumentacionCpas 
         Caption         =   "Auditar documentación de compras"
      End
      Begin VB.Menu div 
         Caption         =   "-"
      End
      Begin VB.Menu mnuContra 
         Caption         =   "Generar Contrarecibos"
      End
   End
   Begin VB.Menu mnuConsultas 
      Caption         =   "Consultas"
      Begin VB.Menu mnuInventario 
         Caption         =   "Inventario de MP"
      End
      Begin VB.Menu mnuKardexGeneral 
         Caption         =   "Kardex general"
      End
      Begin VB.Menu mnuExistenciasAlCorte 
         Caption         =   "Existencias de MP al corte"
      End
      Begin VB.Menu MatProcExt 
         Caption         =   "Material en proceso externo"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuConsultaKardexPorMaterial 
         Caption         =   "Kardex por material"
      End
      Begin VB.Menu mnuMovimientosMP 
         Caption         =   "Movimientos de MP"
      End
      Begin VB.Menu mnuConsultaEdoDeODC 
         Caption         =   "Estado de ODC"
      End
   End
   Begin VB.Menu mnuReportes 
      Caption         =   "Reportes"
      Begin VB.Menu frmReporteMateriales 
         Caption         =   "Materiales"
      End
      Begin VB.Menu mnuExplosionMP 
         Caption         =   "Explosión de MP"
      End
      Begin VB.Menu mnuProv 
         Caption         =   "Antigüedad de saldos Proveedor"
      End
      Begin VB.Menu mnuaux 
         Caption         =   "Auxiliar de Movimientos Proveedores"
      End
   End
   Begin VB.Menu mnuSalir 
      Caption         =   "Salir"
   End
End
Attribute VB_Name = "mnuCompras"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Actualizacion_Click()
    frmActualizacionMateriales.Show
End Sub

Private Sub btnActualizaExistenciasMP_Click()
    On Error GoTo error
    '  2020/08/26 Isra. Correr este proceso para ajustar las existencias de la tabla de inventario en base al kardex de mp
    ' NOTA. se supone que este proceso no se debe necesitar corres a menos que exista un error en el sistema y afecte mal a las existencias de los materiales
    
    Dim rs As ADODB.Recordset
    Dim rsI As ADODB.Recordset
    
    Set rs = New ADODB.Recordset
    Set rsI = New ADODB.Recordset
    
    de.cn.BeginTrans
    
    de.cn.Execute "delete inventariomp"
    
    rs.Open "select e.Almacen, e.Material, isnull(e.Entradas, 0) as Entradas, isnull(s.Salidas, 0) as Salidas " & _
        "from ( " & _
            "select e.Almacen, d.material, isnull(sum(Cantidad), 0)  as Entradas " & _
            "from EncKardexMP e " & _
            "inner join DetKardexMP d on e.FolioKardexmp = d.FolioKardexMP " & _
            "inner join ConceptosMovMP c on e.Concepto = c.cveConcepto " & _
            "where c.Efecto = 'E' " & _
            "group by e.Almacen, d.Material) e " & _
        "left join ( " & _
            "select e.Almacen, d.material, isnull(sum(Cantidad), 0) as Salidas " & _
            "from EncKardexMP e " & _
            "inner join DetKardexMP d on e.FolioKardexmp = d.FolioKardexMP " & _
            "inner join ConceptosMovMP c on e.Concepto = c.cveConcepto " & _
            "where c.Efecto = 'S' " & _
            "group by e.Almacen, d.material) s on e.Material = s.Material and e.almacen = s.almacen", de.cn, adOpenKeyset, adLockReadOnly
        
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        
        Do While Not rs.EOF
            
            If rsI.State = 1 Then rsI.Close
            rsI.Open "select * from inventariomp where almacen = " & rs!almacen & " and material = " & rs!Material, de.cn, adOpenKeyset, adLockReadOnly
            If rsI.RecordCount > 0 Then
                de.cn.Execute "update inventariomp set existencia = " & rs!Entradas - rs!Salidas & " where almacen = " & rs!almacen & " and material = " & rs!Material
            Else
                de.cn.Execute "insert inventariomp values(" & rs!almacen & ", " & rs!Material & ", " & rs!Entradas - rs!Salidas & ")"
            End If
            
            rs.MoveNext
        Loop
    End If
    
    de.cn.CommitTrans
    MsgBox "Proceso terminado con éxito"
    
    Exit Sub
    
error:
    de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
    
End Sub

Private Sub frmAuditarDocumentacionCpas_Click()
    On Error GoTo error
    varAutorizado = "NO AUTORIZADO"
    varProceso = "RECIBIR PAQUETE DOCUMENTOS CPAS"
    frmContraseña.Show 1
    
    If varAutorizado = "NO AUTORIZADO" Then: Exit Sub
    
    FrmAuditarDocumentosCpas.Show
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub frmReporteMateriales_Click()
    frmReportedeMateriales.Show
End Sub

Private Sub MatProcExt_Click()
    frmMaterialEnProc.Command2.Visible = False
    frmMaterialEnProc.Show
End Sub

Private Sub mnuAbrirCerrarODC_Click()
    frmAplicarODC.Show
End Sub

Private Sub mnuAlmacen_Click()
    frmAlmacenes.Show
End Sub

Private Sub mnuaux_Click()
 frmAuxDeMovimientosPag.Show
End Sub

Private Sub mnuClasesMP_Click()
    frmClasesMP.Show
End Sub


Private Sub mnuConsultaEdoDeODC_Click()
    frmConsultaEstadoDeODC.Show
End Sub

Private Sub mnuConsultaKardexPorMaterial_Click()
    frmConsultaKardexMp.Show
End Sub

Private Sub mnuConsyCierre_Click()
frmConsMatPend.Show

End Sub

Private Sub mnuContra_Click()
frmContraREcibos.Show
End Sub

Private Sub mnuDevoluciones_Click()
    frmDevolucionesDeMp.Show
End Sub

Private Sub mnuEntradas_Click()
    frmEntradasDeMP.Show
End Sub

Private Sub mnuEntradasGen_Click()
frmEntradasGenericas.Show
End Sub

Private Sub mnuEntradasPorODC_Click()
    frmEntradasPorOdeC.Show
End Sub

Private Sub mnuExistenciasAlCorte_Click()
    FrmExistenciasMPALCorte.Show
End Sub

Private Sub mnuExplosionMP_Click()
    frmRepExplosionMP.Show
End Sub

Private Sub mnuGeneraExplosionParaODC_Click()
    frmExplosiónParaODC.Show
End Sub

Private Sub mnuGeneraPaqueteDocumentosCpas_Click()
    frmPaquetesDocumentosCpas.Show
End Sub

Private Sub mnuInventario_Click()
    frmConsultaInvMP.Show
End Sub

Private Sub mnuKardexGeneral_Click()
    frmRepKardexMPGral.Show
End Sub

Private Sub mnuMateriales_Click()
    frmMateriales.Show
End Sub

Private Sub mnuMovimientosMP_Click()
    frmConsultaMovMP.Show
End Sub

Private Sub mnuOrdenesdeCompra_Click()
    frmOrdenesDECompras.Show
End Sub

Private Sub mnuProv_Click()
 frmRepAntiguedadSaldosPag.Show
End Sub

Private Sub mnuProveedores_Click()
    frmProveedores.Show
End Sub

Private Sub mnuRazonesSociales_Click()
    frmRazonesSocialesProv.Show
End Sub

Private Sub mnuSalidas_Click()
    frmSalidasMP.Show
End Sub

Private Sub mnuSalir_Click()
    Unload Me
End Sub

Private Sub mnuTipoMaterial_Click()
    frmCatTipoMateriales.Show
End Sub

Private Sub mnuUnidades_Click()
    frmUnidadesMP.Show
End Sub

Private Sub RecPaq_Click()
    varProceso = "RECIBIR PAQUETE DOCUMENTOS CPAS"
    frmContraseña.Show 1
    If varAutorizado <> "AUTORIZADO" Then MsgBox "El usuario no está autorizado para recibir paquetes de documentos", vbExclamation: Exit Sub
    FrmRecibirPaquete.Show
End Sub
