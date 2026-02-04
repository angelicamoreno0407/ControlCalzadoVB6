VERSION 5.00
Begin VB.Form mnuConfiguraciones 
   BackColor       =   &H8000000D&
   Caption         =   "Configuraciones"
   ClientHeight    =   3090
   ClientLeft      =   165
   ClientTop       =   855
   ClientWidth     =   5880
   LinkTopic       =   "Form1"
   ScaleHeight     =   3090
   ScaleWidth      =   5880
   StartUpPosition =   3  'Windows Default
   Begin VB.Menu mnuCat 
      Caption         =   "Catalogos"
      Begin VB.Menu mnuEmp 
         Caption         =   "Empresa"
      End
      Begin VB.Menu mnuUs 
         Caption         =   "Usuarios"
      End
      Begin VB.Menu mnuConf 
         Caption         =   "Configuracion General del Sistema"
      End
      Begin VB.Menu mnuCalSemanal 
         Caption         =   "Calendario Semanal "
      End
   End
   Begin VB.Menu mnuAvances 
      Caption         =   "Avances"
      Begin VB.Menu mnuprocprod 
         Caption         =   "Procesos de Producción"
      End
      Begin VB.Menu mnuordproc 
         Caption         =   "Orden de procesos para avances"
      End
      Begin VB.Menu mnumaqui 
         Caption         =   "Maquiladoras"
      End
      Begin VB.Menu mnuBandasProd 
         Caption         =   "Bandas de Produccion"
      End
      Begin VB.Menu mnuplanproc 
         Caption         =   "Plantillas de procesos"
      End
      Begin VB.Menu mnuasigplanprod 
         Caption         =   "Asignacion de Plantillas a Productos"
      End
   End
   Begin VB.Menu mnuSalir 
      Caption         =   "Salir"
   End
End
Attribute VB_Name = "mnuConfiguraciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub mnuasigplanprod_Click()
frmAsigProdPlantilla.Show
End Sub

Private Sub mnuBandasProd_Click()
frmBandasProd.Show
End Sub

Private Sub mnuCalSemanal_Click()
frmCalendario.Show
End Sub

Private Sub mnuConf_Click()
frmConfiguraciones.Show 1
End Sub

Private Sub mnuEmp_Click()
frmEmpresa.Show
End Sub

Private Sub mnumaqui_Click()
frmMaquiladoras.Show
End Sub

Private Sub mnuordproc_Click()
frmOrdenProcesos.Show
End Sub

Private Sub mnuplanproc_Click()
frmAsignaciondeProcesos.Show
End Sub

Private Sub mnuprocprod_Click()
frmProcesosProd.Show

End Sub

Private Sub mnuSalir_Click()
Unload Me
End Sub

Private Sub mnuUs_Click()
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
    frmUsuarios2.Show
End If
End Sub
