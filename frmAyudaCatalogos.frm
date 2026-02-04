VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmAyudaCatalogos 
   BackColor       =   &H00BF6624&
   Caption         =   "Ayuda para catálogos"
   ClientHeight    =   8400
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8265
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   8400
   ScaleWidth      =   8265
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox Check1 
      BackColor       =   &H00BF6624&
      Caption         =   "Mostrar descontinuados"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   465
      Left            =   1275
      TabIndex        =   5
      Top             =   150
      Visible         =   0   'False
      Width           =   3090
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   0
      Picture         =   "frmAyudaCatalogos.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnEnviar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Enviar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   5925
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   975
      Width           =   1920
   End
   Begin VB.TextBox txtBuscar 
      Height          =   375
      Left            =   1005
      TabIndex        =   0
      Top             =   1050
      Width           =   4875
   End
   Begin FPSpreadADO.fpSpread sprAyuda 
      Height          =   6420
      Left            =   165
      TabIndex        =   2
      Top             =   1500
      Width           =   7785
      _Version        =   524288
      _ExtentX        =   13732
      _ExtentY        =   11324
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
      MaxRows         =   1
      SpreadDesigner  =   "frmAyudaCatalogos.frx":051B
   End
   Begin VB.Image imgFoto 
      BorderStyle     =   1  'Fixed Single
      Height          =   1995
      Left            =   225
      Stretch         =   -1  'True
      Top             =   6600
      Visible         =   0   'False
      Width           =   3780
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Buscar:"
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
      Left            =   165
      TabIndex        =   3
      Top             =   1170
      Width           =   615
   End
End
Attribute VB_Name = "frmAyudaCatalogos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rsBuscar As ADODB.Recordset
Dim varRenglonSel As Integer
Dim varEnfoque As Boolean
Dim rs As ADODB.Recordset
Dim varfilt As String

Private Sub MuestraImagen()
    imgFoto.Visible = True
    sprAyuda.Height = Me.Height - (imgFoto.Height + 2500)
    imgFoto.Top = sprAyuda.Top + sprAyuda.Height + 100
End Sub

Private Sub LlenaEncabezados()
    With sprAyuda
        .MaxRows = 1
        .MaxCols = 2
        .Row = 0
        If varAyudaCatalogo = "Materiales" Then
            .MaxCols = 3
            .Col = 3
            .Text = "Estatus"
        End If
        If varAyudaCatalogo = "ExplosionMP" Then
            .Col = 1
            .Text = "Explosión"
            .ColWidth(1) = 7
            
            .Col = 2
            .Text = "Descripción"
            .ColWidth(2) = 0
        Else
            .Col = 1
            .Text = "Clave"
            .ColWidth(1) = 7
            
            .Col = 2
            .Text = "Descripción"
            .ColWidth(2) = 50
        End If
    End With
End Sub

Private Sub LlenaGrid()
    Dim r As Double

    sprAyuda.MaxRows = 0
    
    LlenaEncabezados
    
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        With sprAyuda
            .MaxRows = rs.RecordCount
            r = 1
             Do While Not rs.EOF
                .Row = r
                .Col = 1: .Text = rs!clave
                .Col = 2: .Text = rs!Descripcion
                If varAyudaCatalogo = "Materiales" Then .Col = 3: .Text = rs!Estatus
                rs.MoveNext
                r = r + 1
            Loop
        
        End With
    End If
End Sub

Private Sub InicializaDatos()
    If rs.State = 1 Then rs.Close

    Select Case varAyudaCatalogo
        Case "Plantillas"
            rs.Open "select cvEPLANTILLA as clave, descripcion from EncPlantilladeAsignacionProcesosProd order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "ExplosionMP"
            rs.Open "select distinct Explosion as clave, '' as descripcion from ExplosionDeMP order by Explosion desc", de.cn, adOpenKeyset, adLockReadOnly
        Case "ProcesosProd"
            rs.Open "select cveproceso as clave, proceso as descripcion from procesosprod order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "MaquilasProd"
            rs.Open "select cveMaquilador as clave, maquilador as descripcion from Maquiladoras order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "BandasProd"
            If varAyudaFiltro = "0" Then
                rs.Open "select cvebandaprod as clave, banda as descripcion from bandasprod order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
            Else
                rs.Open "select cvebandaprod as clave, banda as descripcion from bandasprod where cvemaquilador = " & varAyudaFiltro & " order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
            End If
        Case "RazonesSocialesProv"
            rs.Open "select cverazonsocial as clave, razonsocial as descripcion from razonessocialesprov where proveedor = " & varAyudaFiltro & " order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "Puestos"
            rs.Open "select cvePuesto as clave, Puesto as descripcion from puestosempleados order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "DeptosNom"
            rs.Open "select cvedepartamento as clave, departamento as descripcion from deptosnom order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "ConceptosPag"
            rs.Open "select cveConcepto as clave, concepto as descripcion from conceptospag order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "AlmacenesMP"
            rs.Open "select cvealmacen as clave, almacen as descripcion from almacenes where tipo = 'MP' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "ConceptosMP"
            rs.Open "select cveconcepto as clave, concepto as descripcion from conceptosMovMP order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "ConceptosMovMPSalida"
            rs.Open "select cveconcepto as clave, concepto as descripcion from conceptosMovMP where efecto = 'S' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "ConceptosMovMPEntrada"
            rs.Open "select cveconcepto as clave, concepto as descripcion from conceptosMovMP where efecto = 'E' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "AlmacenesPT"
            rs.Open "select cvealmacen as clave, almacen as descripcion from almacenes where tipo = 'PT' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "ConceptosMovPT"
            rs.Open "select cveconcepto as clave, concepto as descripcion from conceptosmovpt order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "ComplementosProducto"
            rs.Open "select cveComplemento as clave, Complemento as descripcion from complementosproductos order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "GastosCosteoPT"
            rs.Open "select cveGasto as clave, concepto as descripcion from GastosCosteoPT order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "TipodeGastos"
            rs.Open "select cveTipoGasto as clave, TipoGasto as descripcion from TiposdeGastos order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "ConceptosCob"
            rs.Open "select cveConcepto as clave, concepto as descripcion from conceptoscob order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "TipoMateriales"
            rs.Open "select cvetipomat as clave, tipomat as descripcion from tipomateriales order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
            
        Case "Fracciones"
            rs.Open "select cveFraccion as clave, fraccion as descripcion from fracciones order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "DeptosProd"
            rs.Open "select cvedepartamento as clave, departamento as descripcion from deptosprod order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "PiezasConsumos"
            rs.Open "select cvePieza as clave, pieza as descripcion from piezasconsumos order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "UnidadesMP"
            rs.Open "select cveunidad as clave, unidad as descripcion from UnidadesMP order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "ClasesMP"
            rs.Open "select cveClase as clave, clase as descripcion from clasesMP order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "ProductosSAT"
            rs.Open "select cveproductosat as clave, productosat as descripcion from productosSAT order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "UnidadesSAT"
            rs.Open "select cveunidadsat as clave, unidadsat as descripcion from unidadesSAT order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "Productos"
            If Check1.Value = 1 Then varfilt = " where p.Descontinuado = 0" Else varfilt = ""
            rs.Open "select p.cveProducto as clave, vwp.estilo + ', ' + vwp.corrida + ', ' + vwp.combinacion + ', ' + vwp.marca + ', ' + vwp.horma + ', ' + isnull(suela.suela, '** Sin suela **')  + ' ' + vwp.cliente as descripcion " & _
                "from productos p " & _
                "inner join vwProductos vwP on p.cveproducto = vwp.cveproducto " & _
                "left join (select producto, m.material as suela " & _
                            "from ConsumosXPieza cp " & _
                            "inner join materiales m on cp.material = m.cvematerial " & _
                            "where m.suela = 1) suela on p.cveproducto = suela.producto" & _
                varfilt & " order by vwP.Estilo, vwP.Corrida, vwP.Combinacion, vwP.Marca, vwP.Horma, vwP.cliente", de.cn, adOpenKeyset, adLockReadOnly
                
        Case "Destajos"
            rs.Open "select num_des as clave, des_des as descripcion from destajos order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "UnidadMP"
            rs.Open "select cveunidad as clave, unidad as descripcion from UnidadesMP order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "Suelas"
            rs.Open "select num_mate as clave, des_mate as descripcion from material where essuela = 1 order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "Hormas"
            rs.Open "select cvehorma as clave, horma as descripcion from hormas order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "Regimen"
            rs.Open "select claveRegimen as clave, NombreRegimen as descripcion from RegimenFiscales order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "Marcas"
            rs.Open "select cvemarca as clave, marca as descripcion from marcas order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "ClasesMP"
            rs.Open "select cveclase as clave, clase as descripcion from clasesMP order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "UnidadesMP"
            rs.Open "select cveunidad as clave, unidad as descripcion from unidadesMP order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "UnidadesSAT"
            rs.Open "select claveunidad as clave, nombreunidad as descripcion from unidadesSAT order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "ProductosSAT"
            rs.Open "select claveProdSat as clave, productoSAT as descripcion from ProductosSAT order by clave", de.cn, adOpenKeyset, adLockReadOnly
        Case "Ciudades"
            If varAyudaFiltro = 0 Then
                rs.Open "select cveciudad as clave, ciudad as descripcion from ciudades order by ciudad", de.cn, adOpenKeyset, adLockReadOnly
            Else
                rs.Open "select cveciudad as clave, ciudad as descripcion from ciudades where estado = " & varAyudaFiltro & " order by ciudad", de.cn, adOpenKeyset, adLockReadOnly
            End If
        Case "Estados"
            If varAyudaFiltro = "" Then
                rs.Open "select cveestado as clave, estado as descripcion from estados order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
            Else
                rs.Open "select cveestado as clave, estado as descripcion from estados where pais = " & varAyudaFiltro & " order by estado", de.cn, adOpenKeyset, adLockReadOnly
            End If
        Case "Paises"
            rs.Open "select cvePais as clave, pais as descripcion from paises order by pais", de.cn, adOpenKeyset, adLockReadOnly
        Case "RazonSocial"
            rs.Open "select cverazonsocial as clave, razonsocial as descripcion from razonessociales where cliente = " & varAyudaFiltro & " order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "Materiales"
            rs.Open "select cvematerial as clave, material as descripcion, (Case when descontinuado = 1 then 'Descontinuado' when descontinuado = 0 then 'Activo' end) as estatus from materiales order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "MaterialesInd"
            rs.Open "select cvematerial as clave, material as descripcion, (Case when descontinuado = 1 then 'Descontinuado' when descontinuado = 0 then 'Activo' end) as estatus from materiales where cveMaterial not in (Select distinct Material from consumosXpieza) order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "MaterialesDir"
            rs.Open "select cvematerial as clave, material as descripcion, (Case when descontinuado = 1 then 'Descontinuado' when descontinuado = 0 then 'Activo' end) as estatus from materiales where cveMaterial in (Select distinct Material from consumosXpieza) order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "Proveedores"
            rs.Open "select cveproveedor as clave, proveedor as descripcion from proveedores order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "Empleados"
            rs.Open "select cveempleado as clave, empleado as descripcion from empleados order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "Combinaciones"
            rs.Open "select cvecombinacion as clave, COMBINACION as descripcion from combinaciones order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "Corridas"
            rs.Open "select cvecorrida as clave, corrida as descripcion from corridas order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "Clientes"
            rs.Open "select cvecliente as clave, cliente as descripcion from clientes order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "Estilos"
            rs.Open "select cveestilo as clave, estilo as descripcion from estilos order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "Vendedores"
            rs.Open "select cvevendedor as clave, vendedor as descripcion from vendedores order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "RazonesSociales"
            rs.Open "select cveRazonSocial clave, RazonSocial as descripcion from RazonesSociales order by RazonSocial", de.cn, adOpenKeyset, adLockReadOnly
        Case "Procesos"
        rs.Open "select CveProceso as clave, proceso as descripcion from ProcesosAvances order by proceso", de.cn, adOpenKeyset, adLockReadOnly
        Case "Prestaciones"
            rs.Open "Select num_con as clave, des_con as descripcion from conceptos where reservado = 1 and habilitado = 1 and esint = 0", de.cn, adOpenStatic, adLockReadOnly
        Case "Interes"
            rs.Open "Select num_con as clave, des_con as descripcion from conceptos where reservado = 1 and habilitado = 1 and esint = 1", de.cn, adOpenStatic, adLockReadOnly
    End Select
    
    LlenaGrid
    
    varcveAyuda = ""
    varDescAyuda = ""
End Sub


Private Sub btnEnviar_Click()
    Dim varResp As Integer
    
    On Error GoTo error
    If varAyudaCatalogo = "Materiales" Then
        sprAyuda.Row = sprAyuda.ActiveRow
        sprAyuda.Col = 3
        If sprAyuda.Text = "Descontinuado" Then MsgBox "No se permiten seleccionar materiales descontinuados": Exit Sub
    End If
    varcveAyuda = ""
    varDescAyuda = ""
    
    If varRenglonSel > 0 Then
        sprAyuda.Row = varRenglonSel
        sprAyuda.Col = 1
        varcveAyuda = Trim(sprAyuda.Text)
        sprAyuda.Col = 2
        varDescAyuda = Trim(sprAyuda.Text)
    End If
    
    If Trim(txtBuscar) <> "" Then
        If varcveAyuda = "" Or varDescAyuda = "" Then
            'varResp = MsgBox("No hay registro con esta descripción, ¿desea Crearlo?", vbYesNo, "Mensaje")
            If varResp = 6 Then
                varcveAyuda = "0"
                varDescAyuda = Trim(txtBuscar)
            End If
        End If
    End If
    
    Unload Me
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Mensaje"
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
    End If
End Sub

Private Sub Form_Load()
    On Error GoTo error
    If varAyudaCatalogo = "Materiales" Or varAyudaCatalogo = "MaterialesInd" Then sprAyuda.MaxCols = 3: Check1.Visible = True
    Set rs = New ADODB.Recordset
    InicializaDatos
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


Private Sub Form_Resize()
    On Error Resume Next
    sprAyuda.Width = Me.Width - 800
    sprAyuda.Height = Me.Height - 2600
    imgFoto.Visible = False
End Sub

Private Sub sprAyuda_Click(ByVal Col As Long, ByVal Row As Long)
    On Error GoTo error
    varRenglonSel = Row
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
            
    Select Case varAyudaCatalogo
        Case "Materiales"
            
            With sprAyuda
                .Row = Row
                .Col = 1
                rs.Open "select * from materiales where cvematerial = " & Val(.Text), de.cn, adOpenKeyset, adLockReadOnly
                MuestraImagen
                imgFoto = LoadPicture(rs!rutafoto)
            End With
        Case "Productos"
            With sprAyuda
                .Row = Row
                .Col = 1
                rs.Open "select * from productos where cveProducto = " & Val(.Text), de.cn, adOpenKeyset, adLockReadOnly
                MuestraImagen
                imgFoto = LoadPicture(rs!rutafoto)
            End With
    End Select
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub sprAyuda_DblClick(ByVal Col As Long, ByVal Row As Long)
    On Error GoTo error
    varRenglonSel = Row
    
    btnEnviar_Click
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub sprAyuda_GotFocus()
    If varEnfoque Then
        sprAyuda.Col = 1
        sprAyuda.Row = 1
        varEnfoque = False
    End If
End Sub

Private Sub sprAyuda_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        varRenglonSel = sprAyuda.ActiveRow
        btnEnviar.SetFocus
    End If
End Sub

Private Sub txtBuscar_Change()
    On Error GoTo error
    If rs.State = 1 Then rs.Close
    
    Select Case varAyudaCatalogo
        Case "Plantillas"
            rs.Open "select cvEPLANTILLA as clave, descripcion from EncPlantilladeAsignacionProcesosProd where descripcion like '%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "Interes"
            rs.Open "Select num_con as clave, des_con as descripcion from conceptos where reservado = 1 and habilitado = 1 and esint = 1", de.cn, adOpenStatic, adLockReadOnly
        Case "ProcesosProd"
            rs.Open "select cveproceso as clave, proceso as descripcion from procesosprod where proceso like '%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "MaquilasProd"
            rs.Open "select cvemaquilador as clave, maquilador as descripcion from maquiladoras where maquilador like '%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "BandasProd"
            If varAyudaFiltro = 0 Then
                rs.Open "select cvebandaprod as clave, banda as descripcion from bandasprod where banda like '%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
            Else
                rs.Open "select cvebandaprod as clave, banda as descripcion from bandasprod where cvemaquilador = " & varAyudaFiltro & " and banda like '%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
            End If
        Case "RazonesSocialesProv"
            rs.Open "select cverazonsocial as clave, razonsocial as descripcion from razonessocialesprov where proveedor = " & varAyudaFiltro & " and razonsocial like '%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "Puestos"
            rs.Open "select cvepuesto as clave, puesto as descripcion from puestosempleados where puesto like'%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "DeptosNom"
            rs.Open "select cveDepartamento as clave, departamento as descripcion from deptosNom where departamento like'%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "ConceptosPag"
            rs.Open "select cveconcepto as clave, concepto as descripcion from conceptospag where concepto like'%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "AlmacenesMP"
            rs.Open "select cvealmacen as clave, almacen as descripcion from almacenes where tipo = 'MP' and almacen like'%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "ConceptosMP"
            rs.Open "select cveconcepto as clave, concepto as descripcion from conceptosMovMP where concepto like '%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "ConceptosMovMPSalida"
            rs.Open "select cveconcepto as clave, concepto as descripcion from conceptosMovMP where efecto = 'S' and concepto like '%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "ConceptosMovMPEntrada"
            rs.Open "select cveconcepto as clave, concepto as descripcion from conceptosMovMP where efecto = 'E' and concepto like '%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "AlmacenesPT"
            rs.Open "select cvealmacen as clave, almacen as descripcion from almacenes where tipo = 'PT' and almacen like'%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "ConceptosMovPT"
            rs.Open "select cveconcepto as clave, concepto as descripcion from conceptosmovpt where concepto like'%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "ComplementosProducto"
            rs.Open "select cvecomplemento as clave, complemento as descripcion from complementosproductos where complemento like'%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "GastosCosteoPT"
            rs.Open "select cveGasto as clave, concepto as descripcion from GastosCosteoPT where concepto like'%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "TipodeGastos"
            rs.Open "select cveTipoGasto as clave, TipoGasto as descripcion from TiposdeGastos where TipoGasto like'%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "ConceptosCob"
            rs.Open "select cveconcepto as clave, concepto as descripcion from conceptoscob where concepto like'%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "TipoMateriales"
            rs.Open "select cveTipoMat as clave, TipoMat as descripcion from tipoMateriales where tipomat like'%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "Fracciones"
            rs.Open "select cveFraccion as clave, fraccion as descripcion from fracciones where fraccion like'%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "DeptosProd"
            rs.Open "select cveDepartamento as clave, departamento as descripcion from deptosprod where departamento like'%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "PiezasConsumos"
            rs.Open "select cvepieza as clave, pieza as descripcion from piezasconsumos where pieza like'%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "UnidadesMP"
            rs.Open "select cveunidad as clave, unidad as descripcion from unidadesMP where unidad like'%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "Vendedores"
            rs.Open "select cvevendedor as clave, vendedor as descripcion from vendedores where vendedor like'%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "ClasesMP"
            rs.Open "select cveClase as clave, clase as descripcion from clasesMP where clase like'%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "ProductosSAT"
            rs.Open "select cveproductosat as clave, productosat as descripcion from productosSAT where productosat like'%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "UnidadesSAT"
            rs.Open "select cveunidadsat as clave, unidadsat as descripcion from unidadesSAT where unidadsat like'%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "Productos"
'            rs.Open "select * from (select p.cveProducto as clave, e.estilo + ' ' + c.corrida + ' ' + cm.combinacion + ' ' + m.marca + ' ' + h.horma + ' ' + isnull(suela.material, '** Sin suela **') + ' ' + cte.cliente as descripcion " & _
'                "from productos p " & _
'                "inner join estilos e on p.estilo = e.cveEstilo " & _
'                "inner join Corridas c on p.Corrida = c.cveCorrida " & _
'                "inner join Combinaciones cm on p.Combinacion = cm.cveCombinacion " & _
'                "inner join marcas m on p.marca = m.cvemarca " & _
'                "inner join hormas h on p.horma = h.cvehorma " & _
'                "inner join clientes cte on p.cliente = cte.cvecliente " & _
'                "left join consumosxpieza co on p.cveproducto = co.producto " & _
'                "left join (select * from materiales where suela = 1) suela on co.material = suela.cvematerial " & _
'                ") d where descripcion like'%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
            If Check1 = 1 Then varfilt = "" Else varfilt = " And p.Descontinuado = 0"
            rs.Open "select * from (select p.cveProducto as clave, vwp.estilo + ', ' + vwp.corrida + ', ' + vwp.combinacion + ', ' + vwp.marca + ', ' + vwp.horma + ', ' + isnull(suela.suela, '** Sin suela **')  + ' ' + vwp.cliente as descripcion " & _
                "from productos p " & _
                "inner join vwProductos vwP on p.cveproducto = vwp.cveproducto " & _
                "left join (select producto, m.material as suela " & _
                            "from ConsumosXPieza cp " & _
                            "inner join materiales m on cp.material = m.cvematerial " & _
                            "where m.suela = 1) suela on p.cveproducto = suela.producto" & _
                ") d where descripcion like'%" & Trim(txtBuscar) & "%'" & varfilt & " order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "Destajos"
            rs.Open "select num_des as clave, des_des as descripcion from destajos where des_des like'%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "UnidadMP"
            rs.Open "select cveunidad as clave, unidad as descripcion from unidadesMP where unidad like'%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "Suelas"
            rs.Open "select num_mate as clave, des_mate as descripcion from material where essuela = 1 and des_mate like'%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "Hormas"
            rs.Open "select cvehorma as clave, horma as descripcion from hormas where horma like'%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "Regimen"
            rs.Open "select claveregimen as clave, nombreregimen as descripcion from RegimenFiscales where nombreregimen like'%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "Marcas"
            rs.Open "select cvemarca as clave, marca as descripcion from marcas where marca like'%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "ClasesMP"
            rs.Open "select num_clas as clave, des_clas as descripcion from clasesMP where des_clas like'%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "UnidadesMP"
            rs.Open "select cveunidad as clave, unidad as descripcion from UnidadesMP where unidad like'%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "UnidadesSAT"
            rs.Open "select claveunidad as clave, nombreunidad as descripcion from unidadessat where nombreunidad like'%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "ProductosSAT"
            rs.Open "select claveProdSat as clave, productoSAT as descripcion from ProductosSAT where productoSAT like'%" & Trim(txtBuscar) & "%' order by clave", de.cn, adOpenKeyset, adLockReadOnly
        Case "Ciudades"
            'rs.Open "select cveciudad as clave, ciudad as descripcion from ciudades where estado = " & varAyudaFiltro & " and left(ciudad, " & Len(txtBuscar) & ") = '" & Trim(txtBuscar) & "' order by estado", De.cn, adOpenKeyset, adLockReadOnly
            If varAyudaFiltro > 0 Then
                rs.Open "select cveciudad as clave, ciudad as descripcion from ciudades where estado = " & varAyudaFiltro & " and ciudad like '%" & Trim(txtBuscar) & "%' order by estado", de.cn, adOpenKeyset, adLockReadOnly
            Else
                rs.Open "select cveciudad as clave, ciudad as descripcion from ciudades where ciudad like '%" & Trim(txtBuscar) & "%' order by estado", de.cn, adOpenKeyset, adLockReadOnly
            End If
        Case "Estados"
            If varAyudaFiltro = "" Then
                rs.Open "select cveestado as clave, estado as descripcion from estados where pais = " & varAyudaFiltro & " and estado like '%" & Trim(txtBuscar) & "%' order by estado", de.cn, adOpenKeyset, adLockReadOnly
            Else
                rs.Open "select cveestado as clave, estado as descripcion from estados where estado like '%" & Trim(txtBuscar) & "%' order by estado", de.cn, adOpenKeyset, adLockReadOnly
            End If
        Case "Paises"
            rs.Open "select cvepais as clave, pais as descripcion from paises where pais like '%" & Trim(txtBuscar) & "%' order by pais", de.cn, adOpenKeyset, adLockReadOnly
        Case "RazonSocial"
            rs.Open "select cverazonsocial as clave, razonsocial as descripcion from razonessociales where cliente = " & varAyudaFiltro & " and razonsocial like '%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "Materiales"
            If Check1 = 1 Then varfilt = "" Else varfilt = " and Descontinuado = 0"
            rs.Open "select cvematerial as clave, material as descripcion, (case when descontinuado = 0 then 'Activo' when descontinuado = 1 then 'Descontinuado' end) as Estatus from materiales where material like'%" & Trim(txtBuscar) & "%'" & varfilt & "  order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "MaterialesDir"
            rs.Open "select cvematerial as clave, material as descripcion, (Case when descontinuado = 1 then 'Descontinuado' when descontinuado = 0 then 'Activo' end) as estatus from materiales where cveMaterial in (Select distinct Material from consumosXpieza) and material like'%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
       Case "MaterialesInd"
            'rs.Open "select cvematerial as clave, material as descripcion, (Case when descontinuado = 1 then 'Descontinuado' when descontinuado = 0 then 'Activo' end) as estatus from materiales where cveMaterial in (Select distinct Material from consumosXpieza) and material like'%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
            rs.Open "select cvematerial as clave, material as descripcion, (Case when descontinuado = 1 then 'Descontinuado' when descontinuado = 0 then 'Activo' end) as estatus from materiales where cveMaterial not in (Select distinct Material from consumosXpieza) and material like'%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "Proveedores"
            rs.Open "select cveproveedor as clave, proveedor as descripcion from proveedores where proveedor like '%" & Trim(txtBuscar) & "%' order by proveedor", de.cn, adOpenKeyset, adLockReadOnly
        Case "Empleados"
            'rs.Open "select num_emp as clave, nom_emp as descripcion from empleados where left(nom_emp, " & Len(txtBuscar) & ") = '" & Trim(txtBuscar) & "' order by nom_emp", De.cn, adOpenKeyset, adLockReadOnly
            rs.Open "select cveempleado as clave, empleado as descripcion from empleados where empleado like '%" & Trim(txtBuscar) & "%' order by descripcion ", de.cn, adOpenKeyset, adLockReadOnly
        Case "Combinaciones"
            rs.Open "select cvecombinacion as clave, combinacion as descripcion from combinaciones where combinacion like '%" & Trim(txtBuscar) & "%' order by descripcion ", de.cn, adOpenKeyset, adLockReadOnly
        Case "Corridas"
            rs.Open "select cvecorrida as clave, corrida as descripcion from corridas where corrida like '%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "Clientes"
            rs.Open "select cvecliente as clave, cliente as descripcion from clientes where cliente like'%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "Estilos"
            rs.Open "select cveestilo as clave, estilo as descripcion from estilos where estilo like '%" & Trim(txtBuscar) & "%' order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
        Case "RazonesSociales"
            rs.Open "select cveRazonSocial clave, RazonSocial as descripcion from RazonesSociales where cveRazonSocial like '%" & Trim(txtBuscar) & "%' order by RazonSocial", de.cn, adOpenKeyset, adLockReadOnly
        Case "Procesos"
            rs.Open "select CveProceso as clave, proceso as descripcion from ProcesosAvances  where proceso like '%" & Trim(txtBuscar) & "%' order by proceso", de.cn, adOpenKeyset, adLockReadOnly
        Case "Prestacion"
      
            rs.Open "Select num_con as clave, des_con as descripcion from conceptos where reservado = 1 and habilitado = 1 and esint = 0", de.cn, adOpenStatic, adLockReadOnly

    End Select
    
    LlenaGrid
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtBuscar_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 39 Then KeyAscii = 0: Exit Sub
    If KeyAscii = 13 Then
        If sprAyuda.MaxRows >= 1 Then
            varRenglonSel = 1
            btnEnviar.SetFocus
            btnEnviar_Click
            Exit Sub
        End If

        varEnfoque = True
        sprAyuda.SetFocus
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

