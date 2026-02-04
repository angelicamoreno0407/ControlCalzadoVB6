VERSION 5.00
Begin VB.Form frmNominp01 
   BackColor       =   &H8000000D&
   Caption         =   "Cierre de Nómina Normal"
   ClientHeight    =   3045
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5445
   LinkTopic       =   "Form1"
   ScaleHeight     =   3045
   ScaleWidth      =   5445
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtAnio 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1050
      MaxLength       =   4
      TabIndex        =   6
      Top             =   1350
      Width           =   870
   End
   Begin VB.TextBox txtsem_hist 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   4350
      MaxLength       =   2
      TabIndex        =   0
      Top             =   1350
      Width           =   495
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00C0E0FF&
      Caption         =   "&Salir"
      CausesValidation=   0   'False
      Height          =   615
      Left            =   3480
      Picture         =   "frmNominp01.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   2040
      Width           =   1095
   End
   Begin VB.CommandButton cmdContinuar 
      BackColor       =   &H00C0E0FF&
      Caption         =   "&Continuar"
      Height          =   615
      Left            =   1050
      Picture         =   "frmNominp01.frx":014A
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   2100
      Width           =   975
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Año:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   300
      TabIndex        =   7
      Top             =   1500
      Width           =   600
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Semana a Cerrar:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   2100
      TabIndex        =   5
      Top             =   1440
      Width           =   2175
   End
   Begin VB.Label Label1 
      BackColor       =   &H00C0E0FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Este Proceso mueve la nómina a un archivo historico y elimina los conceptos de nomina que no son fijos."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   0
      TabIndex        =   4
      Top             =   360
      Width           =   5415
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "¡ PRECAUCION !"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1680
      TabIndex        =   3
      Top             =   0
      Width           =   2415
   End
End
Attribute VB_Name = "frmNominp01"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim rsNomina As ADODB.Recordset
Dim rsHistorico As ADODB.Recordset
Dim rsPrestamos As ADODB.Recordset
Dim rsVales As ADODB.Recordset
Dim rsValesHistorico As ADODB.Recordset

Dim Campos, m
Dim wlote As Double
Dim Fecha As Date
Dim Mensaje

Private Sub cmdContinuar_Click()
    On Error GoTo error
    
    Dim sem, Emp, Con, per, ded As Double

    rsVales.Requery
    de.cn.BeginTrans
    If rsVales.RecordCount > 0 Then
        '  lblEspere.Visible = True
        If rsVales.RecordCount = 0 Then
            MsgBox "No existen Registros", vbCritical, "Vales"
            Exit Sub
        End If
  
        rsValesHistorico.Filter = adFilterNone
        rsValesHistorico.Requery
        rsValesHistorico.MoveFirst

        rsVales.MoveFirst
      
        Do While Not rsVales.EOF
            rsValesHistorico.Filter = "lot_vale = " & rsVales!lot_vale & " and fra_vale = " & rsVales!fra_vale & ""
            If rsValesHistorico.RecordCount > 0 Then
                MsgBox "EL LOTE " & rsVales!lot_vale & " FRACCION " & rsVales!fra_vale & " COBRADA POR EL EMPLEADO NUM." & rsVales!emp_vale & " YA LA COBRÓ EL NUM." & rsValesHistorico!emp_vale & " EN LA SEMANA:" & rsValesHistorico!SEM_VALE, vbCritical, "No se Puede hacer el Cierre!!"
                Exit Sub
            End If
            rsVales.MoveNext
        Loop
    
        ' Pasa Vales
    
      
       ' Valida vales

        
        
        rsVales.Requery
        rsVales.MoveFirst
        Do While Not rsVales.EOF
            Campos = "" & rsVales!emp_vale & "," & rsVales!SEM_VALE & "," & rsVales!lot_vale & "," & rsVales!fra_vale & "," & rsVales!pre_vale & "," & rsVales!par_vale & "," & rsVales!imp_vale & ""
            de.cn.Execute "Insert into valeshistorico Values (" & Campos & ")"
            rsVales.MoveNext
        Loop
        de.cn.Execute "delete VALES"
        rsVales.Requery
    End If

    rsNomina.Requery
    rsHistorico.Requery
    
    If rsHistorico.RecordCount > 0 Then rsHistorico.MoveFirst
    If rsNomina.RecordCount > 0 Then
        rsHistorico.Filter = "sem_hist = " & txtsem_hist.Text & " and anio_hist = " & txtAnio.Text & ""
        If rsHistorico.EOF = False Then
            MsgBox "ESTA SEMANA YA FUE CERRADA", vbCritical, "CIERRE"
            rsHistorico.MoveFirst
            txtsem_hist.SetFocus
            de.cn.RollbackTrans
            Exit Sub
        End If
     
        With rsNomina
            .MoveFirst
            sem = txtsem_hist
            Dim fecCierre
            fecCierre = FechaYHoraServidor
            Do While Not .EOF
                Campos = txtAnio & ", " & sem & "," & !emp_nom & "," & !con_nom & "," & !per_nom & "," & !ded_nom & ", '" & fecCierre & "', " & !orden & ", " & varUsuario & ""
                de.cn.Execute "Insert into historico Values (" & Campos & ")"
                .MoveNext
            Loop
        End With
        
        de.cn.Execute "delete nomina where fij_nom = '0'"
        rsPrestamos.Requery
        rsPrestamos.Filter = adFilterNone
        If rsPrestamos.RecordCount > 0 Then
            rsNomina.MoveFirst
            Do While Not rsNomina.EOF
                rsPrestamos.MoveFirst
                rsPrestamos.Filter = "empleado = " & rsNomina!emp_nom & " and concepto = " & rsNomina!con_nom
                If rsPrestamos.RecordCount > 0 Then
                    Dim descuento
                    If rsPrestamos!descuento > rsPrestamos!saldo Then
                        descuento = rsPrestamos!saldo
                    Else
                        descuento = rsPrestamos!descuento
                    End If
                    
                    rsPrestamos!Abonado = rsPrestamos!Abonado + descuento
                    rsPrestamos!saldo = rsPrestamos!saldo - descuento
                    rsPrestamos.Update
                End If
                rsPrestamos.Requery
                rsPrestamos.Filter = adFilterNone
                rsNomina.MoveNext
            Loop
        End If
    End If
  
    ' 2016/10/08  Isra.  Borro los registros de la tabla de prestaos que estén en cero
    
    de.cn.Execute "delete prestamos where sal_pres = 0"
    ActualizaPrestamo
    'aqui voy a hacer el cierre de los dias trabajados o asistencia
    de.cn.Execute "insert into DiastrabajadosHistorico select " & txtAnio & " , " & txtsem_hist & ",cveEmpleado,dias from diastrabajados"
    de.cn.Execute "delete from diastrabajados"
    de.cn.CommitTrans
    MsgBox "CIERRE TERMINADO", vbInformation, "Mensaje"
    Unload frmNominp01
    
    Exit Sub
    
error:
    de.cn.RollbackTrans
    MsgBox "No se Realizó el cierre, Inténtelo nuevamente:  " & Err.Description & "  infórmelo a su área de sistemas", vbCritical, "Mensaje"

  
  
 ' If chkMover.Value = 1 Then
 '    Fecha = "01/01/01"
 '    With rsPrograma
 '       .MoveFirst
 '       Do While Not .EOF
 '          wlote = !lot_prog
 '          If rsAvances.RecordCount > 0 Then
 '             rsAvances.MoveFirst
 '          End If
 '          rsAvances.Find " lot_prog = " & wlote & ""
 '          If rsAvances.EOF Then
 '             campos = "" & !lot_prog & "," & !par_prog & "," & !est_prog & "," & !cor_prog & "," & !com_prog & "," & !cpi_prog & "," & !csi_prog & "," & !bpe_prog & "," & !bmo_prog & "," & !ped_prog & ",'" & !cli_prog & "','" & !mat_prog & "','" & !cma_prog & "','" & !cdu_prog & "','" & !cap_prog & "','" & !hor_prog & "','" & !mar_prog & "','" & !eti_prog & "','" & !cer_prog & "','" & !sue_prog & "','" & !csu_Prog & "','" & !Fec_Prog.Value & "','" & Fecha & "','" & Fecha & "','" & Fecha & "','" & Fecha & "','" & Fecha & "','" & Fecha & "','" & Fecha & "','" & Fecha & "'"
 '             campos = "" & campos & "," & !p01_Prog & "," & !p02_Prog & "," & !p03_Prog & "," & !p04_Prog & "," & !p05_Prog & "," & !p06_Prog & "," & !p07_Prog & "," & !p08_Prog & "," & !p09_Prog & "," & !p10_Prog & "," & !p11_Prog & "," & !p12_Prog & "," & !p13_Prog & "," & !p14_Prog & "," & !p15_Prog & "," & !p16_Prog & "," & !p17_Prog & "," & !p18_Prog & "," & !p19_Prog & "," & !p20_Prog & "," & !p21_Prog & "," & !p22_Prog & "," & !p23_Prog & "," & !p24_Prog & "," & !p25_Prog & "," & !p26_Prog & "," & !p27_Prog & "," & !p28_Prog & "," & !p29_Prog & "," & !p30_Prog & "," & !p31_Prog & "," & !p32_Prog & "," & !p33_Prog & "," & !p34_Prog & "," & !p35_Prog & "," & !p36_Prog & "," & !p37_Prog & "," & !p38_Prog & "," & !p39_Prog & "," & !p40_Prog & ""
 '             De.cn.Execute "Insert into Avances Values (" & campos & ")"
 '          Else
 '             mensaje = "El Lote No. " + Str(wlote) + " no pasó a Avances porque ya lo habia pasado Anteriormente"
 '             MsgBox mensaje, vbCritical
 '          End If
 '          .MoveNext
 '       Loop
 '    End With
 ' End If
'' De.cn.Execute "delete PROGRAMA"
 'MsgBox "PROGRAMACION ELIMINADA", vbOKOnly, "PROGRAMACION ELIMINADA"
End Sub

Private Sub cmdSalir_Click()
Unload frmNominp01
End Sub

Private Sub Form_Load()
    Set rsNomina = New ADODB.Recordset
    rsNomina.Open "select n.*, c.orden from nomina n inner join conceptos c on n.con_nom = c.num_con order by emp_nom", de.cn, adOpenKeyset, adLockReadOnly
    Set rsHistorico = New ADODB.Recordset
    rsHistorico.Open "select * from historico order by sem_hist,emp_hist,con_hist", de.cn, adOpenKeyset, adLockPessimistic
    Set rsPrestamos = New ADODB.Recordset
    rsPrestamos.Open "select * from prestaciones order by empleado", de.cn, adOpenKeyset, adLockPessimistic
    Set rsVales = New ADODB.Recordset
    rsVales.Open "select * from vales order by Emp_vale, sem_vale", de.cn, adOpenKeyset, adLockPessimistic
    'Set rsValesHistorico = New ADODB.Recordset
    'rsValesHistorico.Open "select * from valeshistorico order by Emp_vale, sem_vale", de.cn, adOpenKeyset, adLockPessimistic
    txtAnio = FuncionesGlobales.AñoServidor
    txtAnio.Enabled = False
End Sub

Private Sub txtSem_Hist_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
       KeyAscii = 0
       cmdContinuar.SetFocus
    Else
        If KeyAscii = vbKeyEscape Then
           KeyAscii = 0
           Unload frmNominp01
        Else
           If KeyAscii = 8 Then
              Exit Sub
           Else
              If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
                 MsgBox "El valor debe ser numerico", vbCritical, "CIERRE"
                 KeyAscii = 0
              End If
           End If
        End If
    End If
End Sub

'actualizar condiciones de los prestamos una vez hecho el cierre

Private Sub ActualizaPrestamo()
            Dim rsPrestacion As ADODB.Recordset
            Set rsPrestacion = New ADODB.Recordset
 'Guardar datos de las prestaciones en la tabla de nomina
            rsPrestacion.Open "Select p.*, c.ConInt from Prestaciones p left join conceptos c on p.concepto = c.Num_Con order by p.empleado", de.cn, adOpenStatic, adLockReadOnly
            If rsPrestacion.RecordCount > 0 Then
                rsPrestacion.MoveFirst
                Do While Not rsPrestacion.EOF
                de.cn.Execute "delete from nomina where con_nom = " & rsPrestacion!Concepto & " and emp_nom = " & rsPrestacion!empleado
                de.cn.Execute "delete from nomina where con_nom = " & rsPrestacion!ConInt & " and emp_nom = " & rsPrestacion!empleado
                    
                If rsPrestacion!deducir = 1 Then
'                    de.cn.Execute "delete from nomina where con_nom = " & rsPrestacion!Concepto & " and emp_nom = " & empleado
'                    de.cn.Execute "delete from nomina where con_nom = " & rsPrestacion!ConInt & " and emp_nom = " & empleado
                    
                        If rsPrestacion!saldo > 0 Then
                            Dim descuento
                            If rsPrestacion!descuento > rsPrestacion!saldo Then
                                descuento = rsPrestacion!saldo
                            Else
                                descuento = rsPrestacion!descuento
                            End If
                            de.cn.Execute "insert into nomina values(" & rsPrestacion!empleado & ", " & rsPrestacion!Concepto & ", 0, 0, " & descuento & ")"
'                            If rsPrestacion!ConInt <> 0 Then
'                                porcentaje = (rsPrestacion!interes / 100)
'                                interes = rsPrestacion!saldo * porcentaje
'                                de.cn.Execute "insert into nomina values(" & empleado & ", " & rsPrestacion!ConInt & ", 0, 0, " & interes & ")"
'                            End If
                        End If
                        
                
                
                 End If
                 If rsPrestacion!deducirinteres = 1 Then
                    If rsPrestacion!saldo > 0 Then
                    
                       If rsPrestacion!ConInt <> 0 Then
                           porcentaje = (rsPrestacion!interes / 100)
                           interes = rsPrestacion!saldo * porcentaje
                           de.cn.Execute "insert into nomina values(" & rsPrestacion!empleado & ", " & rsPrestacion!ConInt & ", 0, 0, " & interes & ")"
                       End If
                    
                    End If
                 End If
                 rsPrestacion.MoveNext
                Loop
               
            End If
            rsPrestacion.Close

End Sub
