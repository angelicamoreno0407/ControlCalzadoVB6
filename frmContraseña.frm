VERSION 5.00
Begin VB.Form frmContraseña 
   BackColor       =   &H00BF6624&
   Caption         =   "Acceso"
   ClientHeight    =   2550
   ClientLeft      =   60
   ClientTop       =   420
   ClientWidth     =   3660
   LinkTopic       =   "Form1"
   ScaleHeight     =   2550
   ScaleWidth      =   3660
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnAcceso 
      Caption         =   "Acceso"
      Height          =   495
      Left            =   1080
      TabIndex        =   3
      Top             =   1680
      Width           =   1695
   End
   Begin VB.TextBox txtContraseña 
      Height          =   350
      IMEMode         =   3  'DISABLE
      Left            =   1920
      PasswordChar    =   "*"
      TabIndex        =   2
      Top             =   840
      Width           =   1095
   End
   Begin VB.TextBox txtUsuario 
      Height          =   350
      Left            =   1680
      TabIndex        =   0
      Top             =   240
      Width           =   1335
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Contraseña:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   345
      Left            =   360
      TabIndex        =   4
      Top             =   840
      Width           =   1335
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Usuario:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   345
      Left            =   480
      TabIndex        =   1
      Top             =   240
      Width           =   975
   End
End
Attribute VB_Name = "frmContraseña"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub btnAcceso_Click()
    On Error GoTo error
    
    Dim rsBus As ADODB.Recordset
    Set rsBus = New ADODB.Recordset
    
    rsBus.Open "select * from usuarios where usuario = '" & Trim(txtUsuario) & "' and contraseña = '" & txtContraseña & "'", de.cn, adOpenKeyset, adLockReadOnly
    If rsBus.RecordCount <= 0 Then MsgBox "No existe usuario con este nombre", vbCritical, "Mensaje": varAutorizado = "NO AUTORIZADO": Exit Sub
    
    Select Case varProceso
    
        Case "PRESTACION NEGATIVA"
            If rsBus!PrestacionNegativa = 1 Then
                varAutorizado = "AUTORIZADO"
                Else
                'MsgBox "Usuario sin permisos para recibir paquete de documentos"
                varAutorizado = "NO AUTORIZADO"
            End If
        Case "MODIFICA EMPLEADOS"
            If rsBus!EMPLEADOS = 1 Then
                varAutorizado = "AUTORIZADO"
                Else
                'MsgBox "Usuario sin permisos para recibir paquete de documentos"
                varAutorizado = "NO AUTORIZADO"
            End If
        
        Case "CERRAR SESIONES"
            If rsBus!SESIONES = 1 Then
                    varAutorizado = "AUTORIZADO"
                    Else
                    'MsgBox "Usuario sin permisos para recibir paquete de documentos"
                    varAutorizado = "NO AUTORIZADO"
                End If
        Case "OrdenHojaCostos"
                If rsBus!ordenHojaCostos = 1 Then
                    varAutorizado = "AUTORIZADO"
                    Else
                    'MsgBox "Usuario sin permisos para recibir paquete de documentos"
                    varAutorizado = "NO AUTORIZADO"
                End If
        Case "ReimprimeDestajos"
                If rsBus!ReimprimeDestajos = 1 Then
                    varAutorizado = "AUTORIZADO"
                    Else
                    'MsgBox "Usuario sin permisos para recibir paquete de documentos"
                    varAutorizado = "NO AUTORIZADO"
                End If
        
        Case "MODIFICA PROVEEDOR"
                If rsBus!modificaprov = 1 Then
                    varAutorizado = "AUTORIZADO"
                    Else
                    'MsgBox "Usuario sin permisos para recibir paquete de documentos"
                    varAutorizado = "NO AUTORIZADO"
                End If
         Case "MODIFICA USUARIOS"
                If rsBus!ModificUSUARIO = 1 Then
                    varAutorizado = "AUTORIZADO"
                    Else
                    'MsgBox "Usuario sin permisos para recibir paquete de documentos"
                    varAutorizado = "NO AUTORIZADO"
                End If
         
        Case "RECIBIR PAQUETE DOCUMENTOS CPAS"
                If rsBus!recibepaquete = 1 Then
                    varAutorizado = "AUTORIZADO"
                    Else
                    'MsgBox "Usuario sin permisos para recibir paquete de documentos"
                    varAutorizado = "NO AUTORIZADO"
                End If

        Case "ExplosionesOC"
                If rsBus!explosionesoc = 1 Then
                    varAutorizado = "AUTORIZADO"
                Else
                    MsgBox "Usuario sin permisos para ¡GENERAR EXPLOSIONES Y ORDENES DE COMPRA!", vbCritical, "Mensaje"
                    varAutorizado = "NO AUTORIZADO"
                    Exit Sub
                End If
                
                    
                    
        Case "AbrirCerrarExplosion"
                If rsBus!abrecierraExp = 1 Then
                    varAutorizado = "AUTORIZADO"
                Else
                    MsgBox "Usuario sin permisos para ¡CERRAR O ABRIR EXPLOSIONES!", vbCritical, "Mensaje"
                    varAutorizado = "NO AUTORIZADO"
                    Exit Sub
                End If
                
        Case "PaquetesOC"
                If rsBus!paquetesoc = 1 Then
                    varAutorizado = "AUTORIZADO"
                Else
                    MsgBox "Usuario sin permisos para ¡GENERAR PAQUETE DE DOCUMENTOS!", vbCritical, "Mensaje"
                    varAutorizado = "NO AUTORIZADO"
                    Exit Sub
                End If
                
        Case "Actualiza Costo de Consumos"     '   CIERRE DE LOS VALES DE DESTAJOS PARA QUE YA NO SE PERMITA LEER MAS VALES
            If rsBus!ActualizaCostosconsumos = 1 Then
                varAutorizado = "AUTORIZADO"
                varUsuarioAutorizado = rsBus!cveusuario
            Else
                varAutorizado = "NO ATORIZADO"
            End If
        
        Case "Cierre de captura vales destajos"     '   CIERRE DE LOS VALES DE DESTAJOS PARA QUE YA NO SE PERMITA LEER MAS VALES
            If rsBus!cierrevalesdestajos = 1 Then
                varAutorizado = "AUTORIZADO"
                varUsuarioAutorizado = rsBus!cveusuario
            Else
                varAutorizado = "NO ATORIZADO"
            End If
        
        Case "Cancela Entrada MP"     '   CANCELA ENTRADAS DE MP
            If rsBus!cancelarentradamp = 1 Then
                varAutorizado = "AUTORIZADO"
                varUsuarioCancela = rsBus!cveusuario
            Else
                varAutorizado = "NO ATORIZADO"
            End If
        Case "Cancela Lote"     '
            If rsBus!cancelalote = 1 Then
                varAutorizado = "AUTORIZADO"
                varUsuarioCancela = rsBus!cveusuario
            Else
                varAutorizado = "NO ATORIZADO"
            End If
            
        Case "Cancela Venta"     '   CANCELA VENTAS
            If rsBus!cancelavta = 1 Then
                varAutorizado = "AUTORIZADO"
                varUsuarioCancela = rsBus!cveusuario
            Else
                varAutorizado = "NO ATORIZADO"
            End If

        Case "Modifica Empresa"     '  MODIFICA DATOS DE LA EMPRESA
            If rsBus!ModificaDatosEmpresa = 1 Then
                varAutorizado = "AUTORIZADO"
                varUsuarioCancela = rsBus!cveusuario
            Else
                varAutorizado = "NO ATORIZADO"
            End If
        Case "SinAvances"     '  MODIFICA DATOS DE LA EMPRESA
            If rsBus!sinavances = 1 Then
                varAutorizado = "AUTORIZADO"
                varUsuarioCancela = rsBus!cveusuario
            Else
                varAutorizado = "NO ATORIZADO"
            End If
    End Select
    Unload Me
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtContraseña_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then btnAcceso.SetFocus
End Sub

Private Sub txtUsuario_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtContraseña.SetFocus
End Sub

