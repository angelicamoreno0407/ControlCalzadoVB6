VERSION 5.00
Begin VB.Form mnuCobranza 
   BackColor       =   &H00BF6624&
   Caption         =   "Menú de cobranza"
   ClientHeight    =   3495
   ClientLeft      =   165
   ClientTop       =   855
   ClientWidth     =   5250
   LinkTopic       =   "Form1"
   ScaleHeight     =   3495
   ScaleWidth      =   5250
   StartUpPosition =   3  'Windows Default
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
      Begin VB.Menu mnuClientes 
         Caption         =   "Clientes"
      End
      Begin VB.Menu mnuRazonesSociales 
         Caption         =   "Razones sociales"
      End
   End
   Begin VB.Menu mnuCapturas 
      Caption         =   "Capturas"
      Begin VB.Menu mnuMovimientos 
         Caption         =   "Movimientos"
      End
      Begin VB.Menu mnuComxVen 
         Caption         =   "Comisiones x Vendedor"
      End
   End
   Begin VB.Menu mnuReportes 
      Caption         =   "Reportes"
      Begin VB.Menu mnuAuxiliarMov 
         Caption         =   "Auxiliar de movimientos"
      End
      Begin VB.Menu mnuAntiguedadSaldos 
         Caption         =   "Antigüedad de saldos"
      End
      Begin VB.Menu mnuMovXConcepto 
         Caption         =   "Movimientos por concepto"
      End
      Begin VB.Menu mnuAbonosPorDoc 
         Caption         =   "Abonos por documento"
      End
      Begin VB.Menu mnuDocAfectadosXAbono 
         Caption         =   "Documentos afectados por abono"
      End
      Begin VB.Menu mnuEdoCtaCtesAlCorte 
         Caption         =   "Estado de cuenta al corte"
      End
   End
   Begin VB.Menu mnuSalir 
      Caption         =   "Salir"
   End
End
Attribute VB_Name = "mnuCobranza"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub mnuAbonosPorDoc_Click()
    frmRepAbonosPorDocumentoCob.Show
End Sub

Private Sub mnuAntiguedadSaldos_Click()
    frmRepAntiguedadSaldosCob.Show
End Sub

Private Sub mnuAuxiliarMov_Click()
    frmAuxDeMovimientosCob.Show
End Sub

Private Sub mnuCiudades_Click()
    frmCiudades.Show
End Sub
    
Private Sub mnuClientes_Click()
    frmClientes.Show
End Sub

Private Sub mnuComxVen_Click()
Dim rsbusc As ADODB.Recordset
Set rsbusc = New ADODB.Recordset
rsbusc.Open "select * from usuarios where cveusuario = '" & varUsuario & "' ", de.cn, adOpenKeyset, adLockReadOnly

If rsbusc!comisionesven = 1 Then
    frmComisionesxVendedor.Show
Else
    MsgBox "Usuario no autorizado para este proceco. MODIFICACION CANCELADA", vbCritical, "Mensaje"
End If
rsbusc.Close
End Sub

Private Sub mnuDocAfectadosXAbono_Click()
    frmRepDocumentosAfectxAbonoCob.Show
End Sub

Private Sub mnuEdoCtaCtesAlCorte_Click()
    frmEdoCtasCtesAlCorte.Show
End Sub

Private Sub mnuEstados_Click()
    frmEstados.Show
End Sub

Private Sub mnuMovimientos_Click()
    frmCobranza.Show
End Sub

Private Sub mnuMovXConcepto_Click()
    frmMovXConceptoCob.Show
End Sub

Private Sub mnuPaises_Click()
    frmPaises.Show
End Sub

Private Sub mnuRazonesSociales_Click()
    frmRazonesSociales.Show
End Sub

Private Sub mnuSalir_Click()
    Unload Me
End Sub
