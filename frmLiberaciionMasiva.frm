VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmLiberacionMasiva 
   BackColor       =   &H00BF6624&
   Caption         =   "Revision y Liberacion Masiva"
   ClientHeight    =   9345
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   19935
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   9345
   ScaleWidth      =   19935
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdRevisar 
      Caption         =   "Revisar"
      Height          =   390
      Left            =   13650
      TabIndex        =   28
      Top             =   2850
      Width           =   1890
   End
   Begin VB.CommandButton cmdLiberar 
      Caption         =   "Liberar"
      Height          =   390
      Left            =   13650
      TabIndex        =   27
      Top             =   2400
      Width           =   1890
   End
   Begin VB.CommandButton cmdCanRev 
      Caption         =   "Cancelar Revision"
      Height          =   390
      Left            =   15675
      TabIndex        =   26
      Top             =   2850
      Width           =   1890
   End
   Begin VB.CommandButton cmdCanLib 
      Caption         =   "Cancelar Liberacion"
      Height          =   390
      Left            =   15675
      TabIndex        =   25
      Top             =   2400
      Width           =   1890
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1500
      Picture         =   "frmLiberaciionMasiva.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   24
      Top             =   0
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H8000000D&
      Caption         =   "Estado"
      ForeColor       =   &H00FFFFFF&
      Height          =   3090
      Left            =   9450
      TabIndex        =   19
      Top             =   750
      Width           =   2865
      Begin VB.OptionButton Option3 
         BackColor       =   &H8000000D&
         Caption         =   "No Revisados y No Liberados"
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Left            =   450
         TabIndex        =   22
         Top             =   1350
         Value           =   -1  'True
         Width           =   2190
      End
      Begin VB.OptionButton Option2 
         BackColor       =   &H8000000D&
         Caption         =   "Solo Revisados"
         ForeColor       =   &H0000FFFF&
         Height          =   390
         Left            =   450
         TabIndex        =   21
         Top             =   900
         Width           =   2190
      End
      Begin VB.OptionButton Option1 
         BackColor       =   &H8000000D&
         Caption         =   "Revisados y Liberados"
         ForeColor       =   &H0000FF00&
         Height          =   390
         Left            =   450
         TabIndex        =   20
         Top             =   450
         Width           =   2190
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H8000000D&
      Caption         =   "Parametros"
      ForeColor       =   &H00FFFFFF&
      Height          =   3090
      Left            =   375
      TabIndex        =   3
      Top             =   750
      Width           =   8790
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
         Left            =   225
         TabIndex        =   23
         Top             =   2550
         Width           =   3090
      End
      Begin VB.TextBox txtEstilo 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   960
         TabIndex        =   8
         Top             =   450
         Width           =   825
      End
      Begin VB.TextBox txtCorrida 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   1035
         TabIndex        =   7
         Top             =   900
         Width           =   825
      End
      Begin VB.TextBox txtCombinacion 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   1470
         TabIndex        =   6
         Top             =   1350
         Width           =   825
      End
      Begin VB.TextBox txtCliente 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   1020
         TabIndex        =   5
         Top             =   2250
         Width           =   825
      End
      Begin VB.TextBox txtMarca 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   945
         TabIndex        =   4
         Top             =   1800
         Width           =   825
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Estilo:"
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
         Left            =   225
         TabIndex        =   18
         Top             =   525
         Width           =   615
      End
      Begin VB.Label lblEstilo 
         BackStyle       =   0  'Transparent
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
         Left            =   1935
         TabIndex        =   17
         Top             =   525
         Width           =   3990
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Corrida:"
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
         Left            =   225
         TabIndex        =   16
         Top             =   975
         Width           =   765
      End
      Begin VB.Label lblCorrida 
         BackStyle       =   0  'Transparent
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
         Left            =   1920
         TabIndex        =   15
         Top             =   975
         Width           =   3990
      End
      Begin VB.Label Label7 
         BackStyle       =   0  'Transparent
         Caption         =   "Combinación:"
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
         Left            =   225
         TabIndex        =   14
         Top             =   1425
         Width           =   1140
      End
      Begin VB.Label lblCombinacion 
         BackStyle       =   0  'Transparent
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
         Left            =   2445
         TabIndex        =   13
         Top             =   1425
         Width           =   5040
      End
      Begin VB.Label lblCliente 
         BackStyle       =   0  'Transparent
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
         Left            =   1995
         TabIndex        =   12
         Top             =   2325
         Width           =   6840
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Cliente:"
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
         Left            =   225
         TabIndex        =   11
         Top             =   2325
         Width           =   690
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Marca:"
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
         Left            =   225
         TabIndex        =   10
         Top             =   1875
         Width           =   615
      End
      Begin VB.Label lblMArca 
         BackStyle       =   0  'Transparent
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
         Left            =   1800
         TabIndex        =   9
         Top             =   1875
         Width           =   6540
      End
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   0
      Picture         =   "frmLiberaciionMasiva.frx":05EB
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnEnviar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Enviar"
      Enabled         =   0   'False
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
      Left            =   13200
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   1425
      Visible         =   0   'False
      Width           =   1695
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   5340
      Left            =   375
      TabIndex        =   0
      Top             =   3900
      Width           =   19065
      _Version        =   524288
      _ExtentX        =   33629
      _ExtentY        =   9419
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
      MaxCols         =   12
      MaxRows         =   1
      SpreadDesigner  =   "frmLiberaciionMasiva.frx":0B06
   End
   Begin VB.Image imgFoto 
      BorderStyle     =   1  'Fixed Single
      Height          =   2145
      Left            =   15675
      Stretch         =   -1  'True
      Top             =   75
      Width           =   3780
   End
End
Attribute VB_Name = "frmLiberacionMasiva"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim varRenglonSel As Double
 Dim permLiberar
 Dim permREvisar

Private Sub LlenaGrid()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim varFiltro As String
    Dim r As Double
    Dim c As Double
    Dim varfilt As String
    sprDet.MaxRows = 0
    
    If Trim(txtEstilo) <> "" Then varFiltro = " where p.estilo = " & Val(txtEstilo)
    
    If Trim(txtCorrida) <> "" Then
        If Trim(varFiltro) = "" Then
            varFiltro = " where p.corrida = " & Val(txtCorrida)
        Else
            varFiltro = varFiltro & " and p.corrida = " & Val(txtCorrida)
        End If
    End If
    
    If Trim(txtCombinacion) <> "" Then
        If Trim(varFiltro) = "" Then
            varFiltro = " where p.combinacion = " & Val(txtCombinacion)
        Else
            varFiltro = varFiltro & " and p.combinacion = " & Val(txtCombinacion)
        End If
    End If
    
    If Trim(txtMarca) <> "" Then
        If Trim(varFiltro) = "" Then
            varFiltro = " where p.marca = " & Val(txtMarca)
        Else
            varFiltro = varFiltro & " and p.marca = " & Val(txtMarca)
        End If
    End If
    
    If varAyudaCteProducto > 0 Then
        If Trim(txtCliente) <> "" Then MsgBox "Existe un filtro de clientes previo por lo que no se filtrará el cliente indicado en este formulario.", vbExclamation, "Mensaje"
        If Trim(varFiltro) = "" Then
            varFiltro = " where p.cliente in(0, " & varAyudaCteProducto & ")"
        Else
            varFiltro = varFiltro & " and p.cliente in(0, " & varAyudaCteProducto & ")"
        End If
    Else
        If Trim(txtCliente) <> "" Then
            If varFiltro = "" Then
                varFiltro = " where p.cliente = " & Val(txtCliente)
            Else
                varFiltro = varFiltro & " and p.cliente = " & Val(txtCliente)
            End If
        End If
    End If
    
    If Trim(varFiltro) = "" Then
        If Check1 = 1 Then varfilt = "" Else varfilt = " where p.descontinuado = 0"
    Else
        If Check1 = 1 Then varfilt = "" Else varfilt = " and p.descontinuado = 0"
    End If
    Dim varfilt3
    If Option1 Then
        varfilt3 = " and p.consumosliberados=1 and p.consumosrevisados =1 "
    Else
        If Option2 Then
             varfilt3 = " and p.consumosliberados=0 and p.consumosrevisados =1 "
        Else
             varfilt3 = " and p.consumosliberados=0 and p.consumosrevisados =0 "
        End If
    End If
    rs.Open "select p.cveProducto, vwp.estilo ,(case p.descontinuado when 1 then 'Descontinuado' else 'Activo' end) as estatus, vwp.corrida, vwp.combinacion, vwp.marca, vwp.horma , isnull(suela.suela, '** Sin suela **')  as suela, vwp.cliente, p.Descontinuado, p.consumosliberados, p.consumosrevisados, p.fecconsrevisado, p.fecconsliberado, p.ProdSATGeneral, p.ProdSATEspecifica, p.UnidadSAT " & _
        "from productos p " & _
        "inner join vwProductos vwP on p.cveproducto = vwp.cveproducto " & _
        "left join (select producto, m.material as suela " & _
                    "from ConsumosXPieza cp " & _
                    "inner join materiales m on cp.material = m.cvematerial " & _
                    "where m.suela = 1) suela on p.cveproducto = suela.producto " & _
        varFiltro & varfilt & varfilt3 & _
        "order by vwP.Estilo, vwP.Corrida, vwP.Combinacion, vwP.Marca, vwP.Horma, vwP.cliente ", de.cn, adOpenKeyset, adLockReadOnly
        
        
        
    
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        r = 1
        With sprDet
            .MaxRows = rs.RecordCount
            
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!Cveproducto
                .Col = 2: .Text = rs!Estilo
                .Col = 3: .Text = rs!Corrida
                .Col = 4: .Text = rs!Combinacion
                .Col = 5: .Text = rs!marca
                .Col = 6: .Text = rs!cliente
                .Col = 7: .Text = rs!suela
                
                .Col = 8
                If rs!consumosrevisados = 1 Then
                    .Text = rs!fecconsrevisado
                    For c = 1 To .MaxCols   ' COLUMNAS
                        .Col = c
                        '.BackColor = RGB(245, 126, 31) 0 naranja
                        '.BackColor = RGB(216, 230, 348) ' azul claro
                        '.BackColor = RGB(255, 255, 0)   ' amarillo claro
                        '.BackColor = RGB(255, 164, 32)    ' naranja claro
                        .BackColor = RGB(245, 208, 51)       ' naranja claro otro
                        .BackColorStyle = BackColorStyleOverVertGridOnly
                        .BackColorStyle = BackColorStyleUnderGrid
                    Next
                Else
                    .Text = ""
                End If
                
                .Col = 9
                If rs!consumosliberados = 1 Then
                    .Text = rs!fecconsliberado
                    For c = 1 To .MaxCols   ' COLUMNAS
                        .Col = c
                        '.BackColor = RGB(216, 230, 348) ' azil claro
                        .BackColor = RGB(87, 166, 57)   ' azil claro
                        .BackColorStyle = BackColorStyleOverVertGridOnly
                        .BackColorStyle = BackColorStyleUnderGrid
                    Next
                Else
                    .Text = ""
                End If
                .Col = 10: If rs!descontinuado = 1 Then .Text = "NO" Else .Text = "SI"
                .Col = 11: If rs!consumosrevisados = 1 Then .Text = "SI" Else .Text = "NO"
                '.Lock = False
                .Col = 12: If rs!consumosliberados = 1 Then .Text = "SI" Else .Text = "NO"
                '.Lock = False
              
                
                rs.MoveNext
                r = r + 1
            Loop
           
            
        End With
    End If
End Sub

Private Sub btnEnviar_Click()
    On Error GoTo error
    sprDet.Row = sprDet.ActiveRow
    sprDet.Col = 10
    If sprDet.Text <> "SI" Then MsgBox "No se permite seleccionar productos descontinuados", vbCritical: Exit Sub
    If varRenglonSel > 0 Then
        sprDet.Col = 1
        sprDet.Row = varRenglonSel
        varProductoAyuda = Val(sprDet.Text)
    End If

    Unload Me
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnGuardar_Click()
    On Error GoTo errores
    Dim x
    Dim Liberar, Revisar, producto
    de.cn.BeginTrans
    For x = 1 To sprDet.MaxRows
    
        sprDet.Row = x
        sprDet.Col = 1
        producto = sprDet.Text
        sprDet.Col = 12
        Liberar = sprDet.Value
        sprDet.Col = 11
        Revisar = sprDet.Value
        
        If Liberar = 1 Then
           de.cn.Execute "update productos set consumosrevisados = 1, consumosliberados = 1, usuarioconslibera = " & varUsuario & ", fecconsliberado = '" & FechaYHoraServidor & "', usuarioconsrevisa = " & varUsuario & ", fecconsrevisado = '" & FechaYHoraServidor & "' where cveproducto = " & producto
        Else
           de.cn.Execute "update productos set consumosrevisados = " & Revisar & ", consumosliberados = " & Liberar & ", usuarioconslibera = " & varUsuario & ", fecconsliberado = '" & FechaYHoraServidor & "', usuarioconsrevisa = " & varUsuario & ", fecconsrevisado = '" & FechaYHoraServidor & "' where cveproducto = " & producto
        End If
        
        
         
    Next x
    de.cn.CommitTrans
    MsgBox "INFORMACION GUARDADA CORRECTAMENTE", vbInformation, "CCalzado"
    LlenaGrid
    Exit Sub
errores:
    MsgBox "No se pudo Actualizar la informacion " + Err.Description
    de.cn.RollbackTrans
    Exit Sub
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub Check1_Click()
    LlenaGrid
End Sub



Private Sub cmdCanLib_Click()
If permLiberar <> 1 Then
    MsgBox "Usuario sin permiso para liberar productos", vbInformation, "CCalzado"
    Exit Sub
End If
 On Error GoTo errores
    Dim x
    Dim Liberar, Revisar, producto
    de.cn.BeginTrans
    For x = 1 To sprDet.MaxRows
    
        sprDet.Row = x
        sprDet.Col = 1
        producto = sprDet.Text
'        sprDet.Col = 12
'        Liberar = sprDet.Value
'        sprDet.Col = 11
'        Revisar = sprDet.Value
        
         If Option1 Then
            de.cn.Execute "update productos set consumosliberados = 0, usuarioconslibera = " & varUsuario & ", fecconsliberado = '" & FechaYHoraServidor & "' where cveproducto = " & producto
         End If
         
        
    Next x
    de.cn.CommitTrans
    MsgBox "INFORMACION GUARDADA CORRECTAMENTE", vbInformation, "CCalzado"
    LlenaGrid
    Exit Sub
errores:
    MsgBox "No se pudo Actualizar la informacion " + Err.Description
    de.cn.RollbackTrans
    Exit Sub
End Sub

Private Sub cmdCanRev_Click()
If permREvisar <> 1 Then
    MsgBox "Usuario sin permiso para Revisar productos", vbInformation, "CCalzado"
    Exit Sub
End If
 On Error GoTo errores
    Dim x
    Dim Liberar, Revisar, producto
    de.cn.BeginTrans
    For x = 1 To sprDet.MaxRows
    
        sprDet.Row = x
        sprDet.Col = 1
        producto = sprDet.Text
'        sprDet.Col = 12
'        Liberar = sprDet.Value
'        sprDet.Col = 11
'        Revisar = sprDet.Value
        
         If Option2 Then
            de.cn.Execute "update productos set consumosrevisados = 0, consumosliberados = 0, usuarioconsrevisa = " & varUsuario & ", fecconsrevisado = '" & FechaYHoraServidor & "' where cveproducto = " & producto
         End If
         
        
    Next x
    de.cn.CommitTrans
    MsgBox "INFORMACION GUARDADA CORRECTAMENTE", vbInformation, "CCalzado"
    LlenaGrid
    Exit Sub
errores:
    MsgBox "No se pudo Actualizar la informacion " + Err.Description
    de.cn.RollbackTrans
    Exit Sub




End Sub

Private Sub cmdLiberar_Click()
Dim rsListaPrecios As ADODB.Recordset
Set rsListaPrecios = New ADODB.Recordset

If permLiberar <> 1 Then
    MsgBox "Usuario sin permiso para liberar productos", vbInformation, "CCalzado"
    Exit Sub
End If
 On Error GoTo errores
    Dim x
    Dim Liberar, Revisar, producto, varProductos
    varProductos = "in(999999999"
    
    
    For x = 1 To sprDet.MaxRows
    
        sprDet.Row = x
        sprDet.Col = 1
        producto = sprDet.Text
        varProductos = varProductos + "," + producto
'        sprDet.Col = 12
'        Liberar = sprDet.Value
'        sprDet.Col = 11
'        Revisar = sprDet.Value
     Next x
     varProductos = varProductos + ")"
     'checo las configuraciones para ver si bloqueo si no tiene precios
        Dim rsPL As ADODB.Recordset
        Set rsPL = New ADODB.Recordset
        rsPL.Open "Select preciosliberacion from configuraciones ", de.cn, adOpenKeyset, adLockReadOnly
        If rsPL!preciosliberacion Then
            'primero checo si algun producto no esta en la lista de precios
            rsListaPrecios.Open "select * from productos where cveproducto " & varProductos & " and cveproducto not in(select producto from listapreciosptporcte) ", de.cn, adOpenKeyset, adLockReadOnly
            If rsListaPrecios.RecordCount > 0 Then
                MsgBox "Hay algunos productos que no tienen registrado precio, por lo que no se liberaran. ", vbInformation, "CCalzado"
        
            End If
            rsListaPrecios.Close
        End If
     
        de.cn.BeginTrans
        If rsPL!preciosliberacion Then
            If Option2 Then
               de.cn.Execute "update productos set consumosliberados = 1, usuarioconslibera = " & varUsuario & ", fecconsliberado = '" & FechaYHoraServidor & "' where cveproducto  " & varProductos & " and cveproducto  in (select producto from listapreciosptporcte)"
            End If
            
            If Option3 Then
                If permREvisar <> 1 Then
                    MsgBox "Usuario sin permiso para Revisar productos", vbInformation, "CCalzado"
                    de.cn.RollbackTrans
                    Exit Sub
                End If
                de.cn.Execute "update productos set consumosrevisados = 1, consumosliberados = 1, usuarioconslibera = " & varUsuario & ", fecconsliberado = '" & FechaYHoraServidor & "', usuarioconsrevisa = " & varUsuario & ", fecconsrevisado = '" & FechaYHoraServidor & "' where cveproducto " & varProductos & " and cveproducto  in (select producto from listapreciosptporcte)"
            End If
        Else
            If Option2 Then
               de.cn.Execute "update productos set consumosliberados = 1, usuarioconslibera = " & varUsuario & ", fecconsliberado = '" & FechaYHoraServidor & "' where cveproducto  " & varProductos
            End If
            
            If Option3 Then
                If permREvisar <> 1 Then
                    MsgBox "Usuario sin permiso para Revisar productos", vbInformation, "CCalzado"
                    de.cn.RollbackTrans
                    Exit Sub
                End If
                de.cn.Execute "update productos set consumosrevisados = 1, consumosliberados = 1, usuarioconslibera = " & varUsuario & ", fecconsliberado = '" & FechaYHoraServidor & "', usuarioconsrevisa = " & varUsuario & ", fecconsrevisado = '" & FechaYHoraServidor & "' where cveproducto  " & varProductos
            End If
        End If
         
        
    rsPL.Close
    de.cn.CommitTrans
    MsgBox "INFORMACION GUARDADA CORRECTAMENTE", vbInformation, "CCalzado"
    LlenaGrid
    Exit Sub
errores:
    MsgBox "No se pudo Actualizar la informacion " + Err.Description
    de.cn.RollbackTrans
    Exit Sub
    
       
    
End Sub

Private Sub cmdRevisar_Click()
If permREvisar <> 1 Then
    MsgBox "Usuario sin permiso para Revisar productos", vbInformation, "CCalzado"
    Exit Sub
End If
 On Error GoTo errores
    Dim x
    Dim Liberar, Revisar, producto
    de.cn.BeginTrans
    For x = 1 To sprDet.MaxRows
    
        sprDet.Row = x
        sprDet.Col = 1
        producto = sprDet.Text
'        sprDet.Col = 12
'        Liberar = sprDet.Value
'        sprDet.Col = 11
'        Revisar = sprDet.Value
        
         If Option3 Then
             de.cn.Execute "update productos set consumosrevisados = 1, usuarioconsrevisa = " & varUsuario & ", fecconsrevisado = '" & FechaYHoraServidor & "' where cveproducto = " & producto
         End If
         
        
    Next x
    de.cn.CommitTrans
    MsgBox "INFORMACION GUARDADA CORRECTAMENTE", vbInformation, "CCalzado"
    LlenaGrid
    Exit Sub
errores:
    MsgBox "No se pudo Actualizar la informacion " + Err.Description
    de.cn.RollbackTrans
    Exit Sub


End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
    End If
End Sub

Private Sub Form_Load()
    On Error GoTo error
    
    ' valido sl permiso para autorizar la revisión de los consumos
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from usuarios where cveusuario = '" & varUsuario & "'", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        permLiberar = rs!consumosliberados
        permREvisar = rs!consumosrevisados
    Else
        MsgBox "Error al validar los permisos del usuario. Prceso cancelado", vbCritical, "Mensaje"
        
        Exit Sub
    End If
    LlenaGrid
    cmdCanLib.Enabled = False
    cmdCanRev.Enabled = False
    cmdLiberar.Enabled = True
    cmdRevisar.Enabled = True
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    'sprDet.Height = Me.Height - 3800
    sprDet.Width = Me.Width - 900
End Sub

Private Sub Form_Unload(Cancel As Integer)
    varAyudaCteProducto = 0
End Sub

Private Sub Option1_Click()
LlenaGrid
cmdCanLib.Enabled = True
cmdCanRev.Enabled = False
cmdLiberar.Enabled = False
cmdRevisar.Enabled = False
End Sub

Private Sub Option2_Click()
LlenaGrid
cmdCanLib.Enabled = False
cmdCanRev.Enabled = True
cmdLiberar.Enabled = True
cmdRevisar.Enabled = False
End Sub

Private Sub Option3_Click()
LlenaGrid
cmdCanLib.Enabled = False
cmdCanRev.Enabled = False
cmdLiberar.Enabled = True
cmdRevisar.Enabled = True

End Sub

Private Sub sprDet_Click(ByVal Col As Long, ByVal Row As Long)
'    On Error Resume Next
'    varRenglonSel = Row
'
'    Dim rs As ADODB.Recordset
'    Set rs = New ADODB.Recordset
'
'    With sprDet
'        .Row = Row
'        .Col = 1
'        rs.Open "select * from productos where cveProducto = " & Val(.Text), de.cn, adOpenKeyset, adLockReadOnly
'
'        imgFoto = LoadPicture(rs!rutafoto)
'    End With
'    Exit Sub
''
''error:
''    MsgBox Err.Description, vbCritical, "Error"
''
If Col = 12 Then
    If permLiberar <> 1 Then
        MsgBox "Usuario sin permimos para liberar productos", vbInformation, "CCalzado"
        Exit Sub
    End If

End If

If Col = 11 Then
    If permREvisar <> 1 Then
        MsgBox "Usuario sin permimos para revisar productos", vbInformation, "CCalzado"
        Exit Sub
    End If

End If

End Sub

'Private Sub sprDet_DblClick(ByVal Col As Long, ByVal Row As Long)
'    On Error GoTo error
'    varRenglonSel = Row
'
'    btnEnviar_Click
'    Exit Sub
'
'error:
'    MsgBox Err.Description, vbCritical, "Error"
'End Sub

Private Sub sprDet_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        With sprDet
            .Col = 1
            .Row = .ActiveRow
            varProductoAyuda = Val(.Text)
            Unload Me
        End With
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCliente_Change()
    On Error GoTo error
    lblCliente = ""
    
    LlenaGrid
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCliente_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtCliente) = "" Then
            varAyudaCatalogo = "Clientes"
            frmAyudaCatalogos.Show 1
            txtCliente = varcveAyuda
        End If
        
        txtCliente_Validate True
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCliente_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtCliente) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from clientes where cvecliente = " & Val(txtCliente), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtCliente = rs!cvecliente
        lblCliente = rs!cliente
    Else
        MsgBox "No existe cliente con la clave indicada.", vbCritical, "Mensaje"
        txtCliente = ""
        Exit Sub
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCombinacion_Change()
    On Error GoTo error
    lblCombinacion = ""
    LlenaGrid
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCombinacion_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtCombinacion) = "" Then
            varAyudaCatalogo = "Combinaciones"
            frmAyudaCatalogos.Show 1
            txtCombinacion = varcveAyuda
        End If
        
        txtCombinacion_Validate True
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCombinacion_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtCombinacion) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from combinaciones where cvecombinacion = " & Val(txtCombinacion), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtCombinacion = rs!cvecombinacion
        lblCombinacion = rs!Combinacion
        LlenaGrid
    Else
        MsgBox "No existe combinación con la clave indicada", vbCritical, "Mensaje"
        txtCombinacion = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCorrida_Change()
    On Error GoTo error
    lblCorrida = ""
    LlenaGrid
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCorrida_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtCorrida) = "" Then
            varAyudaCatalogo = "Corridas"
            frmAyudaCatalogos.Show 1
            txtCorrida = varcveAyuda
        End If
        
        txtCorrida_Validate True
        txtCombinacion.SetFocus
        Exit Sub
    End If
    
    ValidaSoloNumero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCorrida_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtCorrida) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from corridas where cvecorrida = " & Val(txtCorrida), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtCorrida = rs!cvecorrida
        lblCorrida = rs!Corrida
        LlenaGrid
    Else
        MsgBox "No existe corrida con la clave indicada", vbCritical, "Mensaje"
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtEstilo_Change()
    On Error GoTo error
    lblEstilo = ""
    LlenaGrid
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtEstilo_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtEstilo) = "" Then
            varAyudaCatalogo = "Estilos"
            frmAyudaCatalogos.Show 1
            txtEstilo = varcveAyuda
        End If
        
        txtEstilo_Validate True
        txtCorrida.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtEstilo_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtEstilo) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from estilos where cveestilo = " & Val(txtEstilo), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtEstilo = rs!cveestilo
        lblEstilo = rs!Estilo
        LlenaGrid
    Else
        MsgBox "No existe estilo con la clave indicada", vbCritical, "Mensaje"
        txtEstilo = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtMarca_Change()
    On Error GoTo error
    lblMArca = ""
    LlenaGrid
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtMarca_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtMarca) = "" Then
            varAyudaCatalogo = "Marcas"
            varcveAyuda = 0
            frmAyudaCatalogos.Show 1
            txtMarca = varcveAyuda
        End If
        
        txtMarca_Validate True
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtMarca_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtMarca) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from marcas where cvemarca = " & Val(txtMarca), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtMarca = rs!cvemarca
        lblMArca = rs!marca
    Else
        MsgBox "No existe marca con la clave indicada.", vbCritical, "Mensaje"
        txtMarca = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
