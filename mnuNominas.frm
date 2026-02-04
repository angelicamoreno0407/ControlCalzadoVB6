VERSION 5.00
Begin VB.Form mnuNominas 
   BackColor       =   &H00BF6624&
   Caption         =   "Nominas"
   ClientHeight    =   3285
   ClientLeft      =   165
   ClientTop       =   855
   ClientWidth     =   5475
   LinkTopic       =   "Form1"
   ScaleHeight     =   3285
   ScaleWidth      =   5475
   StartUpPosition =   3  'Windows Default
   Begin VB.Menu mnuCatalogos 
      Caption         =   "Catálogos"
      Begin VB.Menu mnuDeptos 
         Caption         =   "Departamentos"
      End
      Begin VB.Menu Conceptos 
         Caption         =   "Conceptos"
      End
      Begin VB.Menu mnuPuestos 
         Caption         =   "Puestos"
      End
      Begin VB.Menu mnuEmpleados 
         Caption         =   "Empleados"
      End
      Begin VB.Menu mnuUsuarios 
         Caption         =   "Usuarios"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuConfigura 
         Caption         =   "Configuración General de Sistema"
         Visible         =   0   'False
      End
   End
   Begin VB.Menu mnuCapturas 
      Caption         =   "Capturas"
      Begin VB.Menu ValPres 
         Caption         =   "Vales de préstamo"
         Visible         =   0   'False
      End
      Begin VB.Menu capNom 
         Caption         =   "Captura de nómina"
      End
      Begin VB.Menu CapPres 
         Caption         =   "Prestaciones"
      End
      Begin VB.Menu mnuValesDestajos 
         Caption         =   "Vales de destajos"
      End
      Begin VB.Menu mnuREtiro 
         Caption         =   "Retiro de Ahorro"
      End
      Begin VB.Menu mnuCapdias 
         Caption         =   "Captura de Dias trabajados"
      End
      Begin VB.Menu mnuComisiones 
         Caption         =   "Captura de Comisiones x Vendedor"
         Visible         =   0   'False
      End
   End
   Begin VB.Menu mnuReportes 
      Caption         =   "Reportes"
      Begin VB.Menu LisNom 
         Caption         =   "Listado de nómina"
      End
      Begin VB.Menu sobrNom 
         Caption         =   "Sobres de nómina"
      End
      Begin VB.Menu ListAnt 
         Caption         =   "Listado de nóminas anteriores"
      End
      Begin VB.Menu mnuValesDestajoPagados 
         Caption         =   "Vales de destajo pagados"
      End
      Begin VB.Menu mnuLisPrestaciones 
         Caption         =   "Listado de Prestaciones"
      End
      Begin VB.Menu mnuPresSaldo 
         Caption         =   "Listado de Prestaciones con Saldo"
      End
      Begin VB.Menu mnuLisAsistencia 
         Caption         =   "Listado para toma de Asistencia"
      End
      Begin VB.Menu mnuTotalesNom 
         Caption         =   "Totales de Nomina"
      End
      Begin VB.Menu mnucum 
         Caption         =   "Cumpleaños del mes"
      End
      Begin VB.Menu mnuAhorro 
         Caption         =   "Listado de Ahorro"
      End
      Begin VB.Menu mnuvac 
         Caption         =   "Listado de cálculo de vacaciones"
      End
   End
   Begin VB.Menu mnuCons 
      Caption         =   "Consulta"
      Begin VB.Menu mnuConsacumxcon 
         Caption         =   "Acumulados x concepto"
      End
   End
   Begin VB.Menu mnuProcesos 
      Caption         =   "Procesos"
      Begin VB.Menu CierreNom 
         Caption         =   "Cierre de nómina"
      End
      Begin VB.Menu MNUNOMESPECIAL 
         Caption         =   "Cierre de nómina ESPECIAL"
      End
      Begin VB.Menu mnucierreCapValesDestajos 
         Caption         =   "Cierre de captura de vales de destajos"
      End
   End
   Begin VB.Menu mnuSalir 
      Caption         =   "Salir"
   End
End
Attribute VB_Name = "mnuNominas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub capNom_Click()
    frmNomDinamica.Show
End Sub

Private Sub CapPres_Click()
    frmPrestaciones.Show
End Sub

Private Sub CierreNom_Click()
    frmNominp01.Show
End Sub

Private Sub Conceptos_Click()
    frmNomina04.Show
End Sub

Private Sub LisNom_Click()
    FrmNominr05.Show
End Sub

Private Sub ListAnt_Click()
    frmListadoAnt.Show
End Sub

Private Sub mnuAhorro_Click()
frmLisAhorro.Show
End Sub

Private Sub mnuCapdias_Click()
FrmCapturaAsistencia.Show
End Sub

Private Sub mnucierreCapValesDestajos_Click()
    frmCierreCapturaValesDestajos.Show
End Sub

Private Sub mnuComisiones_Click()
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

Private Sub mnuConfigura_Click()
frmConfiguraciones.Show 1
End Sub

Private Sub mnuConsacumxcon_Click()
frmNomina08.Show
End Sub

Private Sub mnucum_Click()
frmImpCumpleaños.Show
End Sub

Private Sub mnuDeptos_Click()
    frmDeptosNom.Show
End Sub

Private Sub mnuEmpleados_Click()
    frmEmpleados.Show
End Sub

Private Sub mnuLisAsistencia_Click()
frmnominr07.Show
End Sub

Private Sub mnuLisPrestaciones_Click()
frmRepValesPtmos.Show
End Sub

Private Sub MNUNOMESPECIAL_Click()
frmNominp01Especial.Show
End Sub

Private Sub mnuPresSaldo_Click()
frmRepValesPtmos2.Show
End Sub

Private Sub mnuPuestos_Click()
    frmPuestosNom.Show
End Sub

Private Sub mnuREtiro_Click()
frmRetiroAhorro.Show
End Sub

Private Sub mnuSalir_Click()
    Unload Me
End Sub

Private Sub mnuTotalesNom_Click()
frmTotalesNomina.Show
End Sub

Private Sub mnuUsuarios_Click()
Dim rsbusc As ADODB.Recordset
Set rsbusc = New ADODB.Recordset
rsbusc.Open "select * from usuarios where cveusuario = '" & varUsuario & "' ", de.cn, adOpenKeyset, adLockReadOnly

If rsbusc!ModificUSUARIO = 1 Then
    varAutorizado = "AUTORIZADO"
Else
    varProceso = "MODIFICA USUARIOS"
    varAutorizado = ""
    frmContraseña.Show 1
End If
If varAutorizado <> "AUTORIZADO" Then
    MsgBox "Usuario no autorizado para este proceco. MODIFICACION CANCELADA", vbCritical, "Mensaje"
    
    Exit Sub
Else
    frmUsuarios.Show
End If
End Sub

Private Sub mnuvac_Click()
frmVacaciones.Show
End Sub

Private Sub mnuValesDestajoPagados_Click()
    frmRepValesDestajosPagados.Show
End Sub

Private Sub mnuValesDestajos_Click()
    frmCapturaValesDestajos.Show
End Sub

Private Sub sobrNom_Click()
    frmNominr02.Show
End Sub

Private Sub ValPres_Click()
    frmNomina07.Show
End Sub
