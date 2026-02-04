VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmCopiadeConsumosPorProducto 
   BackColor       =   &H00BF6624&
   Caption         =   "Copia de consumo por producto"
   ClientHeight    =   9660
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   19530
   LinkTopic       =   "Form1"
   ScaleHeight     =   9660
   ScaleWidth      =   19530
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkSobreescribir 
      BackColor       =   &H00BF6624&
      Caption         =   "Sobreescribir consumos"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   17400
      TabIndex        =   12
      Top             =   825
      Width           =   2115
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   750
      Picture         =   "frmCopiadeConsumosPorProducto.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   0
      Width           =   750
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   1500
      Picture         =   "frmCopiadeConsumosPorProducto.frx":05EB
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   0
      Width           =   750
   End
   Begin VB.CommandButton btnMostrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Mostrar"
      CausesValidation=   0   'False
      DragIcon        =   "frmCopiadeConsumosPorProducto.frx":0B06
      Height          =   750
      Left            =   0
      MaskColor       =   &H8000000D&
      Picture         =   "frmCopiadeConsumosPorProducto.frx":13D0
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   750
   End
   Begin VB.CommandButton btnTranferir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Transferir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   17400
      Picture         =   "frmCopiadeConsumosPorProducto.frx":1C9A
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1200
      Width           =   795
   End
   Begin VB.TextBox txtProductoDestino 
      Alignment       =   2  'Center
      Height          =   360
      Left            =   2025
      TabIndex        =   2
      Top             =   1425
      Width           =   1665
   End
   Begin VB.TextBox txtProductoOrigen 
      Alignment       =   2  'Center
      Height          =   360
      Left            =   1725
      TabIndex        =   0
      Top             =   975
      Width           =   1665
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   3315
      Left            =   210
      TabIndex        =   5
      Top             =   2025
      Width           =   18825
      _Version        =   524288
      _ExtentX        =   33205
      _ExtentY        =   5847
      _StockProps     =   64
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaxCols         =   19
      MaxRows         =   1
      SpreadDesigner  =   "frmCopiadeConsumosPorProducto.frx":2564
   End
   Begin FPSpreadADO.fpSpread sprDet2 
      Height          =   3765
      Left            =   195
      TabIndex        =   6
      Top             =   5505
      Width           =   18870
      _Version        =   524288
      _ExtentX        =   33285
      _ExtentY        =   6641
      _StockProps     =   64
      EditEnterAction =   2
      EditModeReplace =   -1  'True
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaxCols         =   20
      MaxRows         =   1
      SpreadDesigner  =   "frmCopiadeConsumosPorProducto.frx":2DD8
   End
   Begin VB.Label Label14 
      BackColor       =   &H0033D0F5&
      Caption         =   "Revisado"
      Height          =   240
      Left            =   15375
      TabIndex        =   15
      Top             =   1050
      Width           =   1965
   End
   Begin VB.Label Label15 
      BackColor       =   &H0039A657&
      Caption         =   "Liberado"
      Height          =   240
      Left            =   15375
      TabIndex        =   14
      Top             =   1350
      Width           =   1965
   End
   Begin VB.Label Label16 
      BackColor       =   &H00FFFFFF&
      Caption         =   "No Revisado y No liberado"
      Height          =   240
      Left            =   15375
      TabIndex        =   13
      Top             =   1650
      Width           =   1965
   End
   Begin VB.Label lblProdDestino 
      BackColor       =   &H00BF6624&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   3825
      TabIndex        =   11
      Top             =   1500
      Width           =   11370
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Producto destino:"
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
      Height          =   285
      Left            =   300
      TabIndex        =   10
      Top             =   1500
      Width           =   1620
   End
   Begin VB.Label lblProdOrigen 
      BackStyle       =   0  'Transparent
      Caption         =   "-"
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
      Height          =   255
      Left            =   3525
      TabIndex        =   9
      Top             =   1050
      Width           =   11670
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Producto origen:"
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
      Height          =   285
      Left            =   270
      TabIndex        =   1
      Top             =   1005
      Width           =   1470
   End
End
Attribute VB_Name = "frmCopiadeConsumosPorProducto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub TransferirGrid()
    On Error GoTo error
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Double
    
    rs.Open "select cp.producto as cveProducto, e.cveEstilo, e.Estilo, c.cveCorrida, c.Corrida, cb.cveCombinacion, cb.Combinacion, " & _
        "mc.cveMarca, mc.marca, dp.cveDepartamento, dp.departamento, pz.cvePieza, pz.Pieza, m.cveMaterial, m.Material, cp.Consumo, " & _
        "ump.cveUnidad , ump.Unidad, cp.precio, cp.imprimir " & _
        "from ConsumosXPieza  cp " & _
        "join productos p on cp.producto = p.cveproducto " & _
        "inner join Estilos e on p.Estilo = e.cveEstilo " & _
        "inner join Corridas c on p.Corrida = c.cveCorrida " & _
        "inner join Combinaciones cb on p.Combinacion = cb.cveCombinacion " & _
        "inner join marcas mc on p.Marca = mc.cveMarca " & _
        "inner join PiezasConsumos pz on cp.pieza = pz.cvePieza " & _
        "inner join Materiales m on cp.Material = m.cveMaterial " & _
        "inner join DeptosProd dp on cp.Departamento = dp.cveDepartamento " & _
        "inner join unidadesMP ump on m.unidadcosteo = ump.cveunidad " & _
        "Where producto = " & Val(txtProductoOrigen) & _
        " order by cp.producto, dp.departamento, pz.pieza ", de.cn, adOpenKeyset, adLockReadOnly
    
    
    sprDet2.MaxRows = 0
    
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        r = 1
        
        With sprDet2
            .MaxRows = rs.RecordCount
            
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = Val(txtProductoDestino)
                .Col = 2: .Text = rs!cveestilo
                .Col = 3: .Text = rs!Estilo
                .Col = 4: .Text = rs!cvecorrida
                .Col = 5: .Text = rs!Corrida
                .Col = 6: .Text = rs!cvecombinacion
                .Col = 7: .Text = rs!Combinacion
                .Col = 8: .Text = rs!cvemarca
                .Col = 9: .Text = rs!marca
                .Col = 10: .Text = rs!cvedepartamento
                .Col = 11: .Text = rs!Departamento
                
                .Col = 12: .Text = rs!cvepieza
                .Col = 13: .Text = rs!pieza
                .Col = 14: .Text = rs!cvematerial
                .Col = 15: .Text = rs!Material
                .Col = 16: .Text = Format(rs!consumo, "#0.0000")
                .Col = 17: .Text = rs!unidad
                .Col = 18: .Text = Format(rs!Precio, "#0.00")
                .Col = 19: .Value = rs!imprimir
                r = r + 1
                rs.MoveNext
            Loop
        End With
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub LlenaGrid2()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Double
    
    rs.Open "select cp.producto as cveProducto, p.cveEstilo, p.Estilo, p.cveCorrida, p.Corrida, p.cveCombinacion, p.Combinacion, " & _
        "p.cveMarca, p.marca, dp.cveDepartamento, dp.departamento, pz.cvePieza, pz.Pieza, m.cveMaterial, m.Material, cp.Consumo, " & _
        "ump.cveUnidad , ump.Unidad, cp.precio, cp.imprimir " & _
        "from ConsumosXPieza  cp " & _
        "inner join vwProductos p on cp.producto = p.cveproducto " & _
        "inner join PiezasConsumos pz on cp.pieza = pz.cvePieza " & _
        "inner join Materiales m on cp.Material = m.cveMaterial " & _
        "inner join DeptosProd dp on cp.Departamento = dp.cveDepartamento " & _
        "inner join unidadesMP ump on m.unidadcosteo = ump.cveunidad " & _
        "Where producto = " & Val(txtProductoDestino) & _
         " order by cp.producto, dp.departamento, pz.pieza ", de.cn, adOpenKeyset, adLockReadOnly
    
    
    sprDet2.MaxRows = 0
    
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        r = 1
        
        With sprDet2
            .MaxRows = rs.RecordCount
            
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!Cveproducto
                .Col = 2: .Text = rs!cveestilo
                .Col = 3: .Text = rs!Estilo
                .Col = 4: .Text = rs!cvecorrida
                .Col = 5: .Text = rs!Corrida
                .Col = 6: .Text = rs!cvecombinacion
                .Col = 7: .Text = rs!Combinacion
                .Col = 8: .Text = rs!cvemarca
                .Col = 9: .Text = rs!marca
                .Col = 10: .Text = rs!cvedepartamento
                .Col = 11: .Text = rs!Departamento
                
                .Col = 12: .Text = rs!cvepieza
                .Col = 13: .Text = rs!pieza
                .Col = 14: .Text = rs!cvematerial
                .Col = 15: .Text = rs!Material
                .Col = 16: .Text = Format(rs!consumo, "#0.0000")
                .Col = 17: .Text = rs!unidad
                .Col = 18: .Text = Format(rs!Precio, "#0.00")
                .Col = 19: .Value = rs!imprimir
                r = r + 1
                rs.MoveNext
            Loop
        End With
    End If
    
    Exit Sub
End Sub


Private Sub LlenaGrid()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    Dim r As Double
    
    rs.Open "select cp.producto as cveProducto, p.cveEstilo, p.Estilo, p.cveCorrida, p.Corrida, p.cveCombinacion, p.Combinacion, " & _
        "p.cveMarca, p.marca, dp.cveDepartamento, dp.departamento, pz.cvePieza, pz.Pieza, m.cveMaterial, m.Material, cp.Consumo, " & _
        "ump.cveUnidad , ump.Unidad, cp.precio, cp.imprimir " & _
        "from ConsumosXPieza  cp " & _
        "inner join vwProductos p on cp.producto = p.cveproducto " & _
        "inner join PiezasConsumos pz on cp.pieza = pz.cvePieza " & _
        "inner join Materiales m on cp.Material = m.cveMaterial " & _
        "inner join DeptosProd dp on cp.Departamento = dp.cveDepartamento " & _
        "inner join unidadesMP ump on m.unidadcosteo = ump.cveunidad " & _
        "Where cp.producto = " & Val(txtProductoOrigen) & _
         " order by cp.producto, dp.departamento, pz.pieza ", de.cn, adOpenKeyset, adLockReadOnly
        
    sprDet.MaxRows = 0
    
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        r = 1
        
        With sprDet
            .MaxRows = rs.RecordCount
            
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!Cveproducto
                .Col = 2: .Text = rs!cveestilo
                .Col = 3: .Text = rs!Estilo
                .Col = 4: .Text = rs!cvecorrida
                .Col = 5: .Text = rs!Corrida
                .Col = 6: .Text = rs!cvecombinacion
                .Col = 7: .Text = rs!Combinacion
                .Col = 8: .Text = rs!cvemarca
                .Col = 9: .Text = rs!marca
                .Col = 10: .Text = rs!cvedepartamento
                .Col = 11: .Text = rs!Departamento
                
                .Col = 12: .Text = rs!cvepieza
                .Col = 13: .Text = rs!pieza
                .Col = 14: .Text = rs!cvematerial
                .Col = 15: .Text = rs!Material
                .Col = 16: .Text = Format(rs!consumo, "#0.0000")
                .Col = 17: .Text = rs!unidad
                .Col = 18: .Text = Format(rs!Precio, "#0.00")
                .Col = 19: .Value = rs!imprimir
                
                r = r + 1
                rs.MoveNext
            Loop
        End With
    Else
        MsgBox "No hay consumos para el producto indicado" & error, vbExclamation, "Mensaje"
    End If
End Sub

'Private Sub btnCopiar_Click()
'    On Error GoTo error
'
'    Dim varTrans As Boolean
'    varTrans = False
'
'    Dim varEnUso As Boolean
'    Dim r As Double
'    Dim rs As ADODB.Recordset
'    Set rs = New ADODB.Recordset
'
'
'    If Trim(txtProductoDestino.Text) = "" Then MsgBox "Debe capturar el producto origen", vbExclamation, "Mensaje": txtProductoDestino.SetFocus: Exit Sub
'    If Trim(txtProductoOrigen.Text) = "" Then MsgBox "Debe capturar el producto destino", vbExclamation, "Mensaje": txtProductoOrigen.SetFocus: Exit Sub
'
'    de.cn.BeginTrans
'    varTrans = True
'
'    If rs.State = 1 Then rs.Close
'    rs.Open "select * from consumosxpieza where producto  = " & txtProductoDestino, de.cn, adOpenKeyset, adLockReadOnly
'
'    If rs.RecordCount > 0 Then
'        MsgBox "El producto destino ya tiene consumos, PROCESO CANCELADO", vbExclamation, "Mensaje"
'        de.cn.RollbackTrans
'        varTrans = False
'        Exit Sub
'    Else
'        If rs.State = 1 Then rs.Close
'        rs.Open "select * from productos where cveproducto = " & (txtProductoDestino), de.cn, adOpenKeyset, adLockReadOnly
'
'        If rs.RecordCount > 0 Then
'           de.cn.Execute "insert into consumosxpieza (producto, departamento, pieza, material, consumo, precio, UsuarioAlta, FechaAlta, UsuarioMod, FechaMod) " & _
'           "select " & Val(txtProductoDestino) & ", departamento, pieza, Material, consumo, precio, " & varUsuario & ", '" & FechaYHoraServidor & "', 0, '20010101' from consumosxpieza Where producto = " & txtProductoOrigen
'
'           de.cn.CommitTrans
'           varTrans = False
'
'           MsgBox "Registro COPIADO con éxito", vbInformation, "Mensaje"
'        Else
'           MsgBox "No existe el producto destino indicado , PROCESO CANCELADO", vbExclamation, "Mensaje"
'           de.cn.RollbackTrans
'           varTrans = False
'           txtProductoDestino = ""
'           Exit Sub
'        End If
'    End If
'
'    LlenaGrid2
'    Exit Sub
'
'error:
'    If varTrans Then
'        de.cn.RollbackTrans
'    End If
'    MsgBox "Proceso cancelado. Error: " & error, vbCritical, "Mensaje"
'
'End Sub

Private Sub btnGuardar_Click()
    On Error GoTo error
     Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim permLiberacion, permRevision
    
    rs.Open "select * from usuarios where cveusuario = '" & varUsuario & "'", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        'If rs!consumosrevisados <> 1 Then
        '    MsgBox "Usuario sin permisos para autorizar la revisión de los consumos. Proceso cancelado", vbCritical, "Mensaje"
        '    Exit Sub
        'End If
        permLiberacion = rs!consumosLiberados
        permRevision = rs!consumosRevisados
    Else
        MsgBox "Error al validar los permisos del usuario. Prceso cancelado", vbCritical, "Mensaje"
        Exit Sub
    End If
    rs.Close
    Dim varDepartamento As Double
    Dim varPieza As Double
    Dim varMaterial  As Double
    Dim varConsumo As Double
    Dim varUnidad As Double
    Dim varPrecio As Double
    Dim varImprimir As Double
    
    Dim r As Double
    Dim varTrans As Boolean
    
    
    varTrans = False
        
    If Trim(txtProductoDestino.Text) = "" Then MsgBox "Debe indicar el producto destino", vbExclamation, "Mensaje": txtProductoOrigen.SetFocus: Exit Sub
    
    rs.Open "select * from consumosxpieza where producto = " & Val(txtProductoDestino), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        If chkSobreescribir.Value = 0 Then
            MsgBox "El producto destino ya tiene consumos. Proceso cancelado", vbCritical, "Mensaje"
            Exit Sub
        Else
            If MsgBox("Confirme que desea sobreescribir los consumos", vbQuestion + vbYesNo + vbDefaultButton2, "¡  C O N F I R M A C I O N  !") = vbNo Then Exit Sub
        End If
    End If
    If permLiberacion <> 1 Then
        MsgBox "Usted NO tiene permiso de LIBERACION de productos por lo que si el producto destino esta LIBERADO NO SE ACTUALIZARA", vbInformation, "CCalzado"
        
    End If
    If permRevision <> 1 Then
        MsgBox "Usted NO tiene permiso de REVISION de productos por lo que si el producto destino esta REVISADO NO SE ACTUALIZARA", vbInformation, "CCalzado"
        
    End If
    de.cn.BeginTrans
    varTrans = True
    
    ' borro los consumos del prosucto destino si es que tuviera
    If lblProdDestino.BackColor = &HFFFFFF Then ' si es blanco no liberado, no revisado
            de.cn.Execute "delete consumosxpieza where producto = " & Val(txtProductoDestino)
        
            With sprDet2
                For r = 1 To .MaxRows
                    .Row = r
                    .Col = 10: varDepartamento = Val(.Text)
                    .Col = 12: varPieza = Val(.Text)
                    .Col = 14: varMaterial = Val(.Text)
                    .Col = 16: varConsumo = Val(.Text)
                    .Col = 17: varUnidad = Val(.Text)
                    .Col = 18: varPrecio = Trim(.Text)
                    .Col = 19: varImprimir = .Value
                    de.cn.Execute "insert consumosxpieza values ( " & Val(txtProductoDestino) & ", " & Val(varDepartamento) & " ," & Val(varPieza) & ", " & Val(varMaterial) & ", " & Val(Format(varConsumo, "#0.0000")) & ", " & Val(Format(varPrecio, "#0.00")) & ", " & varImprimir & ", " & varUsuario & ", '" & FechaYHoraServidor & "', 0 , '20010101')"
                Next
            End With
        
            ' COPIO LOS COMPLEMENTOS DEL PRODUCTO
            de.cn.Execute "delete ConsumoComplementosProd where producto = " & Val(txtProductoDestino)
            de.cn.Execute "insert ConsumoComplementosProd select " & Val(txtProductoDestino) & ", complemento, pieza, cantidad, costo, " & varUsuario & ", '" & FechaYHoraServidor & "', 0, '20010101' from ConsumoComplementosProd where producto = " & Val(txtProductoOrigen)
     Else
            If lblProdDestino.BackColor = &H39A657 Then ' si es verde liberado
                If permLiberacion = 1 And permRevision = 1 Then
                    de.cn.Execute "delete consumosxpieza where producto = " & Val(txtProductoDestino)
        
                    With sprDet2
                        For r = 1 To .MaxRows
                            .Row = r
                            .Col = 10: varDepartamento = Val(.Text)
                            .Col = 12: varPieza = Val(.Text)
                            .Col = 14: varMaterial = Val(.Text)
                            .Col = 16: varConsumo = Val(.Text)
                            .Col = 17: varUnidad = Val(.Text)
                            .Col = 18: varPrecio = Trim(.Text)
                            .Col = 19: varImprimir = .Value
                            de.cn.Execute "insert consumosxpieza values ( " & Val(txtProductoDestino) & ", " & Val(varDepartamento) & " ," & Val(varPieza) & ", " & Val(varMaterial) & ", " & Val(Format(varConsumo, "#0.0000")) & ", " & Val(Format(varPrecio, "#0.00")) & ", " & varImprimir & ", " & varUsuario & ", '" & FechaYHoraServidor & "', 0 , '20010101')"
                        Next
                    End With
                    ' COPIO LOS COMPLEMENTOS DEL PRODUCTO
                    de.cn.Execute "delete ConsumoComplementosProd where producto = " & Val(txtProductoDestino)
                    de.cn.Execute "insert ConsumoComplementosProd select " & Val(txtProductoDestino) & ", complemento, pieza, cantidad, costo, " & varUsuario & ", '" & FechaYHoraServidor & "', 0, '20010101' from ConsumoComplementosProd where producto = " & Val(txtProductoOrigen)
                    de.cn.Execute "update productos set usuarioconsrevisa= " & varUsuario & ", fecconsrevisado= '" & FechaYHoraServidor & "' where cveproducto = " & Val(txtProductoDestino) & ""
                    de.cn.Execute "update productos set usuarioconslibera= " & varUsuario & ", fecconsliberado= '" & FechaYHoraServidor & "' where cveproducto = " & Val(txtProductoDestino) & ""

                    
                End If
            
            Else
               If lblProdDestino.BackColor = &H33D0F5 Then    ' si es amarillo revisado
                    If permRevision = 1 Then
                        de.cn.Execute "delete consumosxpieza where producto = " & Val(txtProductoDestino)
        
                        With sprDet2
                            For r = 1 To .MaxRows
                                .Row = r
                                .Col = 10: varDepartamento = Val(.Text)
                                .Col = 12: varPieza = Val(.Text)
                                .Col = 14: varMaterial = Val(.Text)
                                .Col = 16: varConsumo = Val(.Text)
                                .Col = 17: varUnidad = Val(.Text)
                                .Col = 18: varPrecio = Trim(.Text)
                                .Col = 19: varImprimir = .Value
                                de.cn.Execute "insert consumosxpieza values ( " & Val(txtProductoDestino) & ", " & Val(varDepartamento) & " ," & Val(varPieza) & ", " & Val(varMaterial) & ", " & Val(Format(varConsumo, "#0.0000")) & ", " & Val(Format(varPrecio, "#0.00")) & ", " & varImprimir & ", " & varUsuario & ", '" & FechaYHoraServidor & "', 0 , '20010101')"
                            Next
                        End With
                        ' COPIO LOS COMPLEMENTOS DEL PRODUCTO
                        de.cn.Execute "delete ConsumoComplementosProd where producto = " & Val(txtProductoDestino)
                        de.cn.Execute "insert ConsumoComplementosProd select " & Val(txtProductoDestino) & ", complemento, pieza, cantidad, costo, " & varUsuario & ", '" & FechaYHoraServidor & "', 0, '20010101' from ConsumoComplementosProd where producto = " & Val(txtProductoOrigen)
                        de.cn.Execute "update productos set usuarioconsrevisa= " & varUsuario & ", fecconsrevisado= '" & FechaYHoraServidor & "' where cveproducto = " & Val(txtProductoDestino) & ""
                    
                    
                    End If
               
               End If
            
            End If
    End If
        de.cn.CommitTrans
        varTrans = False
            
        MsgBox "Registro ALMACENADO con éxito", vbInformation, "Mensaje"

    
    LlenaGrid2
    Exit Sub

error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox "Proceso cancelado. Error: " & error, vbCritical, "Mensaje"
End Sub

Private Sub btnMostrar_Click()
    On Error GoTo error
    LlenaGrid
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub btnTranferir_Click()
    On Error GoTo error
        
    TransferirGrid
    lblProdDestino.Visible = True
    txtProductoDestino.Visible = True
    btnGuardar.Visible = True
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    
    'sprDet.Height = Me.Height - 6000
    sprDet.Width = Me.Width - 900
    
    'sprDet2.Height = Me.Height - 13000
    sprDet2.Width = Me.Width - 900
End Sub

Private Sub Label3_Click()

End Sub

Private Sub sprDet2_Click(ByVal Col As Long, ByVal Row As Long)
    On Error GoTo error
    
    With sprDet2
        If Col = .MaxCols Then
            Dim varProducto As Double
            Dim varEstilo As String
            Dim varCorrida As String
            Dim varComb As String
            Dim varMarca As String
            Dim varDescDepto As String
            Dim varDepartamento As Double
            Dim varDescPieza As String
            Dim varPieza As Double
            Dim varDescMaterial As String
            Dim varMaterial As Double

            Dim rs As ADODB.Recordset
            Set rs = New ADODB.Recordset
            
            .Row = Row
            .Col = 1: varProducto = Val(.Text)
            .Col = 3: varEstilo = Trim(.Text)
            .Col = 5: varCorrida = Trim(.Text)
            .Col = 7: varComb = Trim(.Text)
            .Col = 9: varMarca = Trim(.Text)
            .Col = 10: varDepartamento = Val(.Text)
            .Col = 11: varDescDepto = Trim(.Text)
            .Col = 12: varPieza = Trim(.Text)
            .Col = 13: varDescPieza = Trim(.Text)
            .Col = 14: varMaterial = Val(.Text)
            .Col = 15: varDescMaterial = Trim(.Text)

            '' Checar en destajos
            ''If rs.RecordCount > 0 Then MsgBox "Pieza utilizada actualmente en los destajos. No se permite eliminarla de los consumos. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
            
            If MsgBox("Desea eliminar el consumo del producto :  " & varProducto & vbCr & vbCr & "Estilo  :  " & varEstilo & vbCr & "Combinación  :  " & varComb & vbCr & "Marca : " & varMarca & vbCr & "Departamento : " & varDescDepto & vbCr & "Pieza :  " & varDescPieza & vbCr & "Material : " & varDescMaterial, vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I O N  !!") = vbNo Then Exit Sub
            'de.cn.Execute "Delete ConsumosXPieza  where  producto = " & Val(varProducto) & " and departamento = " & varDepartamento & "  And material = " & varMaterial & " And pieza = " & varPieza
            
            .DeleteRows Row, 1
            .MaxRows = .MaxRows - 1
            sprDet2.SetFocus
        End If
    End With
    
    Me.SetFocus
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub sprDet2_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    With sprDet2
        If sprDet2.ActiveCol = 14 Then
            If KeyAscii = 13 Then
            
                Dim rs As ADODB.Recordset
                Set rs = New ADODB.Recordset
                Dim varCol As Integer
                Dim varRen As Integer
                
                varCol = sprDet2.ActiveCol
                varRen = sprDet2.ActiveRow
                
                .Col = 14
                .Row = .ActiveRow
            
                If .Text = "" Then
                    varAyudaCatalogo = "Materiales"
                    varcveAyuda = ""
                    frmAyudaCatalogos.Show 1
                    .Text = varcveAyuda
                End If
                
                rs.Open "SELECT m.cveMaterial  , m.Material , ump.unidad, m.EquivalenciaUCosteo, m.costoA " & _
                    "from materiales m " & _
                    "inner join unidadesMP ump on m.unidadcosteo = ump.cveunidad " & _
                    "where cvematerial = " & Val(.Text), de.cn, adOpenKeyset, adLockReadOnly
        
            
                If rs.RecordCount > 0 Then
                    .Col = 14: .Text = rs!cvematerial
                    .Col = 15: .Text = rs!Material
                    .Col = 17: .Text = rs!unidad
        
                    If rs!equivalenciaucosteo > 0 Then
                        .Col = 18: .Text = Format((rs!costoA / rs!equivalenciaucosteo), "#,##0.00")
                    Else
                        MsgBox "Material sin precio de costos en el catálogo. No se puede calcular el precio para el costeo", vbCritical, "Mensaje"
                         .Col = 18: .Text = "0.00"
                    End If
    
                Else
                    MsgBox "No existe material con esta clave", vbCritical, "Mensaje"
                    .Col = 14: .Text = ""
                    .Col = 15: .Text = ""
                    .Col = 17: .Text = ""
                    .Col = 18: .Text = ""
                End If
            Else
                .Col = 15: .Text = ""
                .Col = 17: .Text = ""
                .Col = 18: .Text = ""
            End If
        End If
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtProductoDestino_Change()
    sprDet2.MaxRows = 0
End Sub

Private Sub txtProductoDestino_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtProductoDestino) = "" Then
'            varAyudaCatalogo = "Productos"
'            varcveAyuda = ""
'            frmAyudaCatalogos.Show 1
'            txtProductoDestino = varcveAyuda
            varAyudaCatalogo = "Productos"
            varcveAyuda = ""
            'frmAyudaCatalogos.Show 1
            frmAyudaProductos.Show 1
            If varProductoAyuda > 0 Then txtProductoDestino = varProductoAyuda Else txtProductoDestino = ""
        End If
        
        txtProductoDestino_Validate True
        If Trim(txtProductoDestino) <> "" Then sprDet2.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtProductoDestino_Validate(Cancel As Boolean)
   On Error GoTo error
    
    If Trim(txtProductoDestino) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select p.cveProducto as clave, p.estilo + ', ' + p.corrida + ', ' + p.combinacion + ', ' + p.marca + ', ' + p.horma + ', ' + isnull(suela.suela, '** Sin suela **')   as descripcion,p.consumosliberados,p.consumosrevisados  " & _
        "from vwproductos p " & _
        "left join (select producto, m.material as suela " & _
                    "from ConsumosXPieza cp " & _
                    "inner join materiales m on cp.material = m.cvematerial " & _
                    "where m.suela = 1) suela on p.cveproducto = suela.producto" & _
        " where p.cveproducto = " & Val(txtProductoDestino) & _
        " order by p.Estilo, p.Corrida, p.Combinacion, p.Marca, p.Horma ", de.cn, adOpenKeyset, adLockReadOnly
            
                
    If rs.RecordCount > 0 Then
        lblProdDestino = rs!Descripcion
        If rs!consumosLiberados = 0 And rs!consumosRevisados = 0 Then
            lblProdDestino.BackColor = &HFFFFFF
        Else
            If rs!consumosLiberados = 1 Then
                lblProdDestino.BackColor = &H39A657
            Else
                lblProdDestino.BackColor = &H33D0F5
            End If
        End If
        LlenaGrid2
        
'        MsgBox "El producto destino ya tiene consumos, PROCESO CANCELADO", vbExclamation, "Mensaje"
'
'        lblProdDestino.Visible = False
'        txtProductoDestino.Visible = False
'        btnGuardar.Visible = False
        'sprDet2.MaxRows = 0
    Else
        
        lblProdDestino.BackColor = &HBF6624
        
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtProductoOrigen_Change()
    sprDet.MaxRows = 0
    sprDet2.MaxRows = 0
End Sub

Private Sub txtProductoOrigen_KeyPress(KeyAscii As Integer)
     On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtProductoOrigen) = "" Then
'            varAyudaCatalogo = "Productos"
'            varcveAyuda = ""
'            frmAyudaCatalogos.Show 1
'            txtProductoOrigen = varcveAyuda
            varAyudaCatalogo = "Productos"
            varcveAyuda = ""
            'frmAyudaCatalogos.Show 1
            frmAyudaProductos.Show 1
            If varProductoAyuda > 0 Then txtProductoOrigen = varProductoAyuda Else txtProductoOrigen = ""
        End If
        
        txtProductoOrigen_Validate True
        If Trim(txtProductoOrigen) <> "" Then txtProductoDestino.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtProductoOrigen_Validate(Cancel As Boolean)
    On Error GoTo error
    
    If Trim(txtProductoOrigen) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    'rs.Open "select * from consumosxpieza where producto = " & Val(txtProductoOrigen), de.cn, adOpenKeyset, adLockReadOnly
'    rs.Open "select p.cveProducto as clave, vwp.estilo + ' ' + vwp.corrida + ' ' + vwp.combinacion + ' ' + m.marca + ' ' + h.horma + ' ' + isnull(suela.suela, '** Sin suela **')  + ' ' + cte.cliente as descripcion " & _
'        "from productos p " & _
'        "inner join vwproductos vwp on p.cveproducto = vwp.cveproducto " & _
'        "inner join clientes cte on p.cliente = cte.cvecliente " & _
'        "left join (select producto, m.material as suela " & _
'                    "from ConsumosXPieza cp " & _
'                    "inner join materiales m on cp.material = m.cvematerial " & _
'                    "where m.suela = 1) suela on p.cveproducto = suela.producto" & _
'        " where p.cveproducto = " & Val(txtProductoOrigen) & _
'        " order by e.Estilo, c.Corrida, cm.Combinacion, m.Marca, h.Horma, cte.cliente", de.cn, adOpenKeyset, adLockReadOnly
        
    rs.Open "select p.cveProducto as clave, p.estilo + ', ' + p.corrida + ', ' + p.combinacion + ', ' + p.marca + ', ' + p.horma + ', ' + isnull(suela.suela, '** Sin suela **') as descripcion " & _
        "from vwproductos p " & _
        "left join (select producto, m.material as suela " & _
                    "from ConsumosXPieza cp " & _
                    "inner join materiales m on cp.material = m.cvematerial " & _
                    "where m.suela = 1) suela on p.cveproducto = suela.producto" & _
        " where p.cveproducto = " & Val(txtProductoOrigen) & _
        " order by p.Estilo, p.Corrida, p.Combinacion, p.Marca, p.Horma ", de.cn, adOpenKeyset, adLockReadOnly
                
                
    If rs.RecordCount > 0 Then
        lblProdOrigen = rs!Descripcion
        LlenaGrid
    Else
        MsgBox "El producto origen no tiene consumos, PROCESO CANCELADO", vbExclamation, "Mensaje"
        txtProductoOrigen = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
