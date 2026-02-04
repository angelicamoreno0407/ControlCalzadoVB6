VERSION 5.00
Begin {9EB8768B-CDFA-44DF-8F3E-857A8405E1DB} arRepODC 
   Caption         =   "Explosion por orden de compra"
   ClientHeight    =   15450
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   28680
   StartUpPosition =   3  'Windows Default
   _ExtentX        =   50588
   _ExtentY        =   27252
   SectionData     =   "arRepODC.dsx":0000
End
Attribute VB_Name = "arRepODC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Private Sub Detail_BeforePrint()
If CLng(Field8.Text) = 0 Then
    Field8.Text = Format(CDbl(Field8.Text), "###,##0.0000")
Else
    If CDbl(Field8.Text) / CLng(Field8.Text) = 1 Then Field8.Text = CLng(Field8.Text) Else Field8.Text = Format(CDbl(Field8.Text), "###,##0.0000")
End If
End Sub

Private Sub GroupFooter2_BeforePrint()
    '2020/07/28  Isra. lo comenté pq no encuantro para que lo usan, la etiqueta label35 no existe, y las observaciones se imprimen en un txt que apunta al campo de observaciones de la oc, por lo que el siguiente código no le encuentro el uso
'''    Dim rsObs As ADODB.Recordset
'''    Dim x As Double
'''    Dim dato As String
'''
'''    Set rsObs = New ADODB.Recordset
'''    'rsObs.Open "Select observacion from ordencompra where programa=" & Field3.Text & " and año=" & Field21.Text & " and especial= 4  and pro_alm='" & Field20.Text & "'", De.cn, adOpenKeyset, adLockReadOnly
'''    rsObs.Open "select e.FolioODC, e.explosion, p.cveproveedor, p.proveedor, CONCAT(p.calle , ', ' , p.colonia , ', ' , p.ciudad) as Domicilio, e.FechaCaptura, e.FechaCancela, e.FechaEntrega, e.Estatus, e.Subtotal, e.IVA, e.Total, e.Observaciones, d.renglon, m.cvematerial, m.material, d.cantidad, d.pu, d.cantidad * d.pu as importe " & _
'''                "from EncODCProv e " & _
'''                "inner join proveedores p on e.proveedor = p.cveproveedor " & _
'''                "inner join DetODCProv d on e.FolioODC = d.FOLIOODC " & _
'''                "inner join materiales m on d.material = m.cvematerial " & _
'''                "Where e.explosion = " & Field14.Text & " and p.cveproveedor = '" & cveProv.Text & "' ", de.cn, adOpenKeyset, adLockReadOnly
'''
'''
'''    If rsObs.RecordCount = 0 Then
''''        Label35 = ""
''''    Else
'''        For x = 1 To rsObs.RecordCount
'''            If IsNull(rsObs!observacion) Then dato = "" Else dato = rsObs!observacion
'''            If dato <> "" Then Label35 = Label35 + " " + dato
'''            rsObs.MoveNext
'''        Next x
'''    End If
    
End Sub

Private Sub GroupHeader2_Format()
    On Error Resume Next
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select e.*, c.cveciudad, c.ciudad, edo.cveestado, edo.estado, p.cvepais, p.pais " & _
        "from empresa e " & _
        "inner join ciudades c on e.ciudad = c.cveciudad " & _
        "inner join estados edo on c.estado = edo.cveestado " & _
        "inner join paises p on edo.pais = p.cvepais ", de.cn, adOpenKeyset, adLockReadOnly

    If rs.RecordCount > 0 Then
        lblNombre = rs!NombreComercial
        lblDireccion = rs!calle & "  Ext.  " & rs!numext & "  Int.  " & rs!numint
        lblColonia = rs!colonia
        lblLocalidad = rs!Localidad
        lblCiudad = rs!ciudad
        lblTelefonos = rs!telefono
        lblMail = rs!email
        
        imgLogo.Picture = LoadPicture(rs!LogoEmpresa)
    End If
    
    If txtFCancelada = "01/01/2001" Then
        txtFCancelada.Visible = False
        lblCancelada.Visible = False
    End If
    
End Sub

Private Sub PageHeader_Format()
    If txtEstatus = "A" Then lblEstatus = "Activa"
    If txtEstatus = "C" Then lblEstatus = "Concluida"
    If txtEstatus = "X" Then lblEstatus = "Cancelada"
End Sub
