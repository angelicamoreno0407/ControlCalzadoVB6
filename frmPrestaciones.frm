VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmPrestaciones 
   BackColor       =   &H8000000D&
   Caption         =   "Prestaciones"
   ClientHeight    =   6435
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   12510
   LinkTopic       =   "Form1"
   ScaleHeight     =   6435
   ScaleWidth      =   12510
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtConcepto 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   1275
      TabIndex        =   23
      Top             =   675
      Width           =   840
   End
   Begin VB.TextBox txtDesConcepto 
      Alignment       =   2  'Center
      Enabled         =   0   'False
      Height          =   315
      Left            =   2250
      TabIndex        =   22
      Top             =   675
      Width           =   3690
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H8000000D&
      Caption         =   "Historial de  prestaciones"
      ForeColor       =   &H8000000E&
      Height          =   5040
      Left            =   6450
      TabIndex        =   5
      Top             =   1275
      Width           =   5940
      Begin FPSpreadADO.fpSpread sprHist 
         Height          =   3390
         Left            =   150
         TabIndex        =   6
         Top             =   375
         Width           =   5640
         _Version        =   524288
         _ExtentX        =   9948
         _ExtentY        =   5980
         _StockProps     =   64
         DisplayRowHeaders=   0   'False
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MaxCols         =   5
         MaxRows         =   1
         ScrollBars      =   2
         SpreadDesigner  =   "frmPrestaciones.frx":0000
      End
      Begin VB.Label lblPendiente 
         Alignment       =   1  'Right Justify
         BackColor       =   &H8000000D&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   2550
         TabIndex        =   29
         Top             =   4650
         Width           =   990
      End
      Begin VB.Label Label10 
         BackColor       =   &H8000000D&
         Caption         =   "Pendiente por pagar:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   315
         Left            =   675
         TabIndex        =   28
         Top             =   4650
         Width           =   1890
      End
      Begin VB.Label Label8 
         BackColor       =   &H8000000D&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   315
         Left            =   975
         TabIndex        =   27
         Top             =   4650
         Width           =   1365
      End
      Begin VB.Label lblTotalAbo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H8000000D&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   2550
         TabIndex        =   26
         Top             =   4275
         Width           =   990
      End
      Begin VB.Label Label3 
         BackColor       =   &H8000000D&
         Caption         =   "Abono total:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   315
         Left            =   675
         TabIndex        =   25
         Top             =   4275
         Width           =   1365
      End
      Begin VB.Label lblTotalDeuda 
         Alignment       =   1  'Right Justify
         BackColor       =   &H8000000D&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   315
         Left            =   2550
         TabIndex        =   8
         Top             =   3900
         Width           =   990
      End
      Begin VB.Label Label2 
         BackColor       =   &H8000000D&
         Caption         =   "Prestamos totales:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   315
         Left            =   675
         TabIndex        =   7
         Top             =   3900
         Width           =   1665
      End
   End
   Begin VB.TextBox txtDesEmp 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   2250
      TabIndex        =   3
      Top             =   150
      Width           =   3690
   End
   Begin VB.TextBox txtEmpleado 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   1275
      TabIndex        =   2
      Top             =   150
      Width           =   840
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H8000000D&
      Caption         =   "Condiciones de pago"
      ForeColor       =   &H8000000E&
      Height          =   1965
      Left            =   150
      TabIndex        =   1
      Top             =   4350
      Width           =   6015
      Begin VB.CheckBox chkint 
         BackColor       =   &H8000000D&
         Caption         =   "Descontar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   315
         Left            =   4050
         TabIndex        =   30
         Top             =   675
         Value           =   1  'Checked
         Width           =   1515
      End
      Begin VB.CommandButton btnCondiciones 
         BackColor       =   &H0080C0FF&
         Caption         =   "Actualizar condiciones"
         Height          =   465
         Left            =   4500
         Style           =   1  'Graphical
         TabIndex        =   19
         Top             =   1275
         Width           =   1290
      End
      Begin VB.CheckBox chkInteres 
         BackColor       =   &H8000000D&
         Caption         =   "Descontar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   315
         Left            =   4050
         TabIndex        =   18
         Top             =   225
         Value           =   1  'Checked
         Width           =   1515
      End
      Begin VB.TextBox txtInteres 
         Height          =   315
         Left            =   2025
         TabIndex        =   17
         Top             =   675
         Width           =   1590
      End
      Begin VB.TextBox txtPago 
         Height          =   315
         Left            =   2025
         TabIndex        =   16
         Top             =   225
         Width           =   1590
      End
      Begin VB.Label Label11 
         BackColor       =   &H8000000D&
         Caption         =   "Descuento semanal"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   315
         Left            =   300
         TabIndex        =   15
         Top             =   300
         Width           =   1890
      End
      Begin VB.Label Label9 
         BackColor       =   &H8000000D&
         Caption         =   "% Interés"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   315
         Left            =   300
         TabIndex        =   14
         Top             =   675
         Width           =   840
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H8000000D&
      Caption         =   "Registro de prestaciones"
      ForeColor       =   &H8000000E&
      Height          =   2640
      Left            =   150
      TabIndex        =   0
      Top             =   1275
      Width           =   6015
      Begin VB.TextBox txtFolio 
         Alignment       =   2  'Center
         Enabled         =   0   'False
         Height          =   315
         Left            =   1425
         TabIndex        =   20
         Top             =   450
         Width           =   1065
      End
      Begin VB.CommandButton btnRegistrar 
         BackColor       =   &H0080C0FF&
         Caption         =   "Registrar Prestación"
         Height          =   465
         Left            =   4500
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   2100
         Width           =   1290
      End
      Begin VB.TextBox txtObservaciones 
         Height          =   615
         Left            =   1425
         TabIndex        =   12
         Top             =   1350
         Width           =   4365
      End
      Begin VB.TextBox txtCantidad 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1425
         TabIndex        =   10
         Top             =   900
         Width           =   1065
      End
      Begin VB.Label Label5 
         BackColor       =   &H8000000D&
         Caption         =   "Folio"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   315
         Left            =   150
         TabIndex        =   21
         Top             =   525
         Width           =   840
      End
      Begin VB.Label Label7 
         BackColor       =   &H8000000D&
         Caption         =   "Observaciones"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   315
         Left            =   150
         TabIndex        =   11
         Top             =   1425
         Width           =   1290
      End
      Begin VB.Label Label6 
         BackColor       =   &H8000000D&
         Caption         =   "Importe"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   315
         Left            =   150
         TabIndex        =   9
         Top             =   975
         Width           =   840
      End
   End
   Begin VB.Label Label4 
      BackColor       =   &H8000000D&
      Caption         =   "Concepto"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   315
      Left            =   300
      TabIndex        =   24
      Top             =   675
      Width           =   840
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Caption         =   "Empleado"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   315
      Left            =   300
      TabIndex        =   4
      Top             =   225
      Width           =   840
   End
End
Attribute VB_Name = "frmPrestaciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub LimpiaDatos()
    txtEmpleado = ""
    txtConcepto = ""
    txtCantidad = ""
    txtInteres = ""
    txtPago = ""
    txtObservaciones = ""
    sprHist.MaxRows = 0
    lbltotal = ""
    chkInteres = 0
    chkint = 0
End Sub

Private Sub btnCondiciones_Click()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    If Trim(txtEmpleado) = "" Then MsgBox "Ingrese la clave del empleado", vbCritical: Exit Sub
    If Trim(txtConcepto) = "" Then MsgBox "Ingrese la clave del concepto", vbCritical: Exit Sub
    If Trim(txtPago) = "" Or CInt(txtPago) = 0 Then MsgBox "El pago semanal no puede quedar vacío o ser igual a cero", vbCritical: Exit Sub
    
    If lblPendiente <> "" Then
        If CDbl(Trim(txtPago)) > CDbl(lblPendiente) Then MsgBox "El pago semanal no puede SER MAYOR AL SALDO DE LA PRESTACION", vbCritical: Exit Sub
    End If
    If Trim(txtInteres) = "" Or CDbl(txtInteres) = 0 Then
        Dim respuesta As String
        respuesta = MsgBox("No se descontará interes al empleado, ¿Desea continuar?", vbYesNo + vbQuestion, "Prestaciones")
        If respuesta <> vbYes Then
           Exit Sub
        End If
    End If
    If chkInteres = 0 Then
        respuesta = MsgBox("Eligió no descontar al empleado el importe semanal que paga por los prestamos ¿Desea continuar?", vbYesNo + vbQuestion, "Proveedores")
        If respuesta <> vbYes Then MsgBox "Proceso Cancelado", vbInformation: Exit Sub: Exit Sub
     End If
     
     
     If txtInteres = 0 Or Trim(txtInteres) = "" Then
        respuesta = MsgBox("La prestacion no tiene interes. ¿Desea continuar?", vbYesNo + vbQuestion, "Proveedores")
        If respuesta <> vbYes Then
            MsgBox "Proceso Cancelado", vbInformation
            Exit Sub
        Else
            chkint.Value = 0
        End If
     End If
     
      de.cn.Execute "update prestaciones set descuento = " & txtPago & ", interes = " & txtInteres & ", deducir = " & chkInteres & ",deducirInteres = " & chkint & " where empleado = " & txtEmpleado & " and concepto = " & txtConcepto
       'aqui debo grabar en la tabla de nomina las nuevas condiciones
        Dim rsPrestacion As ADODB.Recordset
        Set rsPrestacion = New ADODB.Recordset
        rsPrestacion.Open "Select p.*, c.ConInt from Prestaciones p left join conceptos c on p.concepto = c.Num_Con where p.concepto=" & txtConcepto & " and empleado = " & txtEmpleado, de.cn, adOpenStatic, adLockReadOnly
            If rsPrestacion.RecordCount > 0 Then
                rsPrestacion.MoveFirst
                de.cn.Execute "delete from nomina where con_nom = " & rsPrestacion!Concepto & " and emp_nom = " & txtEmpleado
                de.cn.Execute "delete from nomina where con_nom = " & rsPrestacion!ConInt & " and emp_nom = " & txtEmpleado
                  
                If rsPrestacion!deducir = 1 Then
                    
                        If rsPrestacion!saldo > 0 Then
                            If rsPrestacion!descuento > rsPrestacion!saldo Then
                                descuento = rsPrestacion!saldo
                            Else
                                descuento = rsPrestacion!descuento
                            End If
                            de.cn.Execute "insert into nomina values(" & txtEmpleado & ", " & rsPrestacion!Concepto & ", 0, 0, " & descuento & ")"
'                            If rsPrestacion!ConInt <> 0 Then
'                                porcentaje = (rsPrestacion!interes / 100)
'                                interes = rsPrestacion!saldo * porcentaje
'                                de.cn.Execute "insert into nomina values(" & txtEmpleado & ", " & rsPrestacion!ConInt & ", 0, 0, " & interes & ")"
'                            End If
                        End If
                        
                 End If
                 'aqui puse lo de la prestacion siempre que tenga interes entonces se calculara
                 'siempre y cuando el saldo de la prestacion sea mayor a 0 aunque no esta marcado
                 'para deducir. Ya cambio ahora se deduce solamente que este marcado para deducir y
                 'que el saldo sea mayor que 0
                 If rsPrestacion!deducirinteres = 1 Then
                     If rsPrestacion!saldo > 0 Then
                        If rsPrestacion!ConInt <> 0 Then
                           porcentaje = (rsPrestacion!interes / 100)
                           interes = rsPrestacion!saldo * porcentaje
                           de.cn.Execute "insert into nomina values(" & txtEmpleado & ", " & rsPrestacion!ConInt & ", 0, 0, " & interes & ")"
                        End If
                    End If
                End If
            End If
            rsPrestacion.Close
    'FIN DE ACTUALIZACION DE PRESTACIONES
        
    MsgBox "Registro insertado con exito", vbInformation
End Sub

Private Sub btnRegistrar_Click()
    If Trim(txtEmpleado) = "" Then MsgBox "Ingrese la clave del empleado para continuar", vbCritical: txtEmpleado.SetFocus: Exit Sub
    If Trim(txtConcepto) = "" Then MsgBox "Ingrese la clave del concepto para continuar", vbCritical: txtConcepto.SetFocus: Exit Sub
    If Trim(txtCantidad) = "" Then MsgBox "Ingrese la cantidad para continuar", vbCritical: txtCantidad.SetFocus: Exit Sub
    If CDbl(txtCantidad) < 0 Then
    
        'si la prestacion es negativa que pida el permiso
        varProceso = "PRESTACION NEGATIVA"
        varAutorizado = ""
        frmContraseña.Show 1
        If varAutorizado <> "AUTORIZADO" Then
            MsgBox "Usuario no autorizado para PRESTACIONES MENORES A 0", vbCritical, "Mensaje"
            Exit Sub
        End If
        
        Dim rsSaldo As ADODB.Recordset
        Set rsSaldo = New ADODB.Recordset
        rsSaldo.Open "select * from prestaciones where empleado=" & txtEmpleado & " and concepto= " & txtConcepto & "", de.cn, adOpenKeyset, adLockReadOnly
        If rsSaldo.RecordCount = 0 Then
            MsgBox "No puede capturar una prestacion Negativa cuando el Empleado no tiene Saldo Pendiente", vbCritical, "Error"
            Exit Sub
        Else
            If rsSaldo!saldo < CDbl(txtCantidad) * -1 Then
                MsgBox "La cantidad Negativa sobrepasa el saldo del  Empleado", vbCritical, "Error"
                Exit Sub
            End If
        End If
    
    End If
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    rs.Open "Select * from prestaciones where empleado = " & txtEmpleado & " and concepto = " & txtConcepto, de.cn, adOpenStatic, adLockReadOnly
    If rs.RecordCount = 0 Then
        If Trim(txtPago) = "" Or Trim(txtInteres) = "" Then
            MsgBox "El empleado no tiene prestaciones anteriores. El pago semanal y el interes se registraran en 0", vbInformation, "CCalzado"
            txtPago = "0"
        End If
        de.cn.Execute "Insert into prestaciones values (" & txtEmpleado & ", " & txtConcepto & ", " & txtCantidad & ", " & txtPago & ", " & txtInteres & ", " & chkInteres & ", 0, " & txtCantidad & "," & chkInteres & ")"
    Else
        de.cn.Execute "update prestaciones set montototal = montototal + " & txtCantidad & ", saldo = saldo + " & txtCantidad & " where empleado = " & txtEmpleado & " and concepto = " & txtConcepto
    End If
    de.cn.Execute "insert into registroPrestaciones values(" & txtConcepto & ", " & txtFolio & ", " & txtEmpleado & ", " & txtCantidad & ", '" & txtObservaciones & "', 'A', Getdate())"
    'aqui debo grabar en la tabla de nomina las nuevas condiciones
        Dim rsPrestacion As ADODB.Recordset
        Set rsPrestacion = New ADODB.Recordset
        rsPrestacion.Open "Select p.*, c.ConInt from Prestaciones p left join conceptos c on p.concepto = c.Num_Con where p.concepto=" & txtConcepto & " and empleado = " & txtEmpleado, de.cn, adOpenStatic, adLockReadOnly
            If rsPrestacion.RecordCount > 0 Then
                rsPrestacion.MoveFirst
                de.cn.Execute "delete from nomina where con_nom = " & rsPrestacion!Concepto & " and emp_nom = " & txtEmpleado
                de.cn.Execute "delete from nomina where con_nom = " & rsPrestacion!ConInt & " and emp_nom = " & txtEmpleado
                  
                If rsPrestacion!deducir = 1 Then
                    
                        If rsPrestacion!saldo > 0 Then
                            If rsPrestacion!descuento > rsPrestacion!saldo Then
                                descuento = rsPrestacion!saldo
                            Else
                                descuento = rsPrestacion!descuento
                            End If
                            de.cn.Execute "insert into nomina values(" & txtEmpleado & ", " & rsPrestacion!Concepto & ", 0, 0, " & descuento & ")"
'                            If rsPrestacion!ConInt <> 0 Then
'                                porcentaje = (rsPrestacion!interes / 100)
'                                interes = rsPrestacion!saldo * porcentaje
'                                de.cn.Execute "insert into nomina values(" & txtEmpleado & ", " & rsPrestacion!ConInt & ", 0, 0, " & interes & ")"
'                            End If
                        End If
                        
                 End If
                 
                 If rsPrestacion!saldo > 0 Then
                    If rsPrestacion!ConInt <> 0 Then
                        porcentaje = (rsPrestacion!interes / 100)
                        interes = rsPrestacion!saldo * porcentaje
                        de.cn.Execute "insert into nomina values(" & txtEmpleado & ", " & rsPrestacion!ConInt & ", 0, 0, " & interes & ")"
                    End If
                 
                 End If
                
               
            End If
            rsPrestacion.Close
    'FIN DE ACTUALIZACION DE PRESTACIONES
    MsgBox "Registro insertado con exito", vbInformation
    arValesPrestaciones.DataControl1.ConnectionString = de.cn.ConnectionString
    arValesPrestaciones.DataControl1.Source = "select * from vwvalesprestaciones where num_con=" & txtConcepto & " and cveempleado= " & txtEmpleado & " and folio= " & txtFolio & ""
    arValesPrestaciones.Show
    LimpiaDatos
End Sub

Private Sub Form_Load()
    sprHist.MaxRows = 0
End Sub

Private Sub sprHist_ButtonClicked(ByVal Col As Long, ByVal Row As Long, ByVal ButtonDown As Integer)
sprHist.Col = 1
sprHist.Row = Row
Dim folio
folio = sprHist.Text
arValesPrestaciones.DataControl1.ConnectionString = de.cn.ConnectionString
arValesPrestaciones.DataControl1.Source = "select * from vwvalesprestaciones where num_con=" & txtConcepto & " and cveempleado= " & txtEmpleado & " and folio= " & folio & ""
arValesPrestaciones.Show

End Sub

Private Sub txtCantidad_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Trim(txtCantidad) <> "" Then
        txtObservaciones.SetFocus
    End If
    ValidaSoloNumero KeyAscii
End Sub

Private Sub txtConcepto_Change()
    txtDesConcepto = ""
    txtFolio = ""
    sprHist.MaxRows = 0
End Sub

Private Sub txtConcepto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Trim(txtConcepto) = "" Then
        varAyudaCatalogo = "Prestaciones"
        frmAyudaCatalogos.Show 1
        txtConcepto = varcveAyuda
        txtDesConcepto = varDescAyuda
        Exit Sub
    End If
    If KeyAscii = 13 And Trim(txtConcepto) <> "" Then
        txtConcepto_Validate True
        Exit Sub
    End If
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtConcepto_Validate(Cancel As Boolean)
    If Trim(txtConcepto) = "" Then Exit Sub
    If txtEmpleado = "" Then MsgBox "Ingrese la clave del empleado", vbExclamation: Exit Sub
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim rsFolio As ADODB.Recordset
    Set rsFolio = New ADODB.Recordset
    Dim rsHist As ADODB.Recordset
    Set rsHist = New ADODB.Recordset
    Dim rsCond As ADODB.Recordset
    Set rsCond = New ADODB.Recordset
    rs.Open "Select * from conceptos where reservado = 1 and esint=0 and num_con = " & txtConcepto, de.cn, adOpenStatic, adLockReadOnly
    If rs.RecordCount = 0 Then MsgBox "El concepto con la clave ingresada no existe", vbExclamation: txtConcepto = "": Exit Sub
    txtDesConcepto = rs!Des_Con
    rsFolio.Open "Select isnull(max(folio), 0) + 1 as folio from registroprestaciones where concepto = " & txtConcepto, de.cn, adOpenStatic, adLockReadOnly
    txtFolio = rsFolio!folio
    If rs!interes = 0 Then
        txtInteres = 0
        txtInteres.Enabled = False
    Else
        txtInteres = ""
        txtInteres.Enabled = True
    End If
    txtPago = ""
    rsHist.Open "Select * from (Select folio,empleado, importe, 0 as deuda, fecha, concepto from RegistroPrestaciones " & _
                ") as historial where empleado = " & txtEmpleado & " and concepto = " & txtConcepto & " order by fecha", de.cn, adOpenStatic, adLockReadOnly
    If rsHist.RecordCount > 0 Then
        rsHist.MoveFirst
        sprHist.MaxRows = 0
        Do While Not rsHist.EOF
            sprHist.MaxRows = sprHist.MaxRows + 1
            sprHist.Row = sprHist.MaxRows
            sprHist.Col = 1
            sprHist.Text = rsHist!folio
            sprHist.Col = 2
            sprHist.Text = rsHist!Fecha
            sprHist.Col = 3
            sprHist.Text = rsHist!Concepto
            sprHist.Col = 4
            sprHist.Text = Format(CStr(rsHist!Importe), "###0.00")
            rsHist.MoveNext
        Loop
    End If
    rsHist.Close
    rsHist.Open "Select (Select SUM(MontoTotal) from prestaciones where empleado = " & txtEmpleado & " and concepto = " & txtConcepto & ")  as montoTotal, (Select SUM(abonado) from prestaciones where empleado = " & txtEmpleado & " and concepto = " & txtConcepto & ") as abonado, (Select SUM(saldo) from prestaciones where empleado = " & txtEmpleado & " and concepto = " & txtConcepto & ") as saldo"
    lblTotalDeuda = Format(rsHist!montoTotal, "####0.00")
    lblTotalAbo = Format(rsHist!Abonado, "####0.00")
    lblPendiente = Format((rsHist!saldo), "####0.00")
    rsCond.Open "Select * from prestaciones where empleado = " & txtEmpleado & " and concepto = " & txtConcepto, de.cn, adOpenStatic, adLockReadOnly
    If rsCond.RecordCount > 0 Then
        txtPago = rsCond!descuento
        txtInteres = rsCond!interes
        chkInteres = rsCond!deducir
        chkint = rsCond!deducirinteres
        txtCantidad.SetFocus
    End If
End Sub

Private Sub txtEmpleado_Change()
    txtDesEmp = ""
    sprHist.MaxRows = 0
End Sub

Private Sub txtEmpleado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Trim(txtEmpleado) = "" Then
        varAyudaCatalogo = "Empleados"
        frmAyudaCatalogos.Show 1
        txtEmpleado = varcveAyuda
        txtDesEmp = varDescAyuda
        Exit Sub
    End If
    If KeyAscii = 13 And Trim(txtEmpleado) <> "" Then
        txtempleado_Validate True
        Exit Sub
    End If
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtempleado_Validate(Cancel As Boolean)
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    rs.Open "Select empleado from empleados where cveEmpleado = " & txtEmpleado, de.cn, adOpenStatic, adLockReadOnly
    If rs.RecordCount = 0 Then MsgBox "El empleado con la clave ingresada no existe", vbExclamation: txtEmpleado = "": Exit Sub
    txtDesEmp = rs!empleado
    txtConcepto.SetFocus
End Sub





Private Sub txtObservaciones_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtPago.SetFocus
End Sub

Private Sub txtPago_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Trim(txtPago) <> "" Then btnCondiciones.SetFocus
    ValidaSoloEntero KeyAscii
End Sub
