VERSION 5.00
Begin VB.Form frmguias 
   BackColor       =   &H00BF6624&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Guias"
   ClientHeight    =   8970
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   13200
   Icon            =   "frmguias.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8970
   ScaleWidth      =   13200
   Begin VB.Frame Frame2 
      BackColor       =   &H00BF6624&
      Caption         =   "DESTINO:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   5535
      Left            =   120
      TabIndex        =   38
      Top             =   3240
      Width           =   12975
      Begin VB.TextBox txtRazonSocial 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   4155
         TabIndex        =   55
         Top             =   450
         Width           =   540
      End
      Begin VB.CommandButton cmdImprimir 
         Height          =   495
         Left            =   9120
         Picture         =   "frmguias.frx":08CA
         Style           =   1  'Graphical
         TabIndex        =   54
         ToolTipText     =   "Imprimir"
         Top             =   4680
         Width           =   735
      End
      Begin VB.TextBox txtTransporte 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   7800
         TabIndex        =   19
         Top             =   2160
         Width           =   3600
      End
      Begin VB.TextBox txtatados 
         Height          =   285
         Left            =   1545
         TabIndex        =   26
         Top             =   4200
         Width           =   6000
      End
      Begin VB.TextBox txttotal 
         Height          =   285
         Left            =   1545
         TabIndex        =   27
         Top             =   4590
         Width           =   6000
      End
      Begin VB.TextBox txtvalor 
         Height          =   285
         Left            =   1545
         ScrollBars      =   2  'Vertical
         TabIndex        =   28
         Top             =   4995
         Width           =   6000
      End
      Begin VB.Frame Frame4 
         Caption         =   "Seguro:"
         Height          =   1095
         Left            =   8880
         TabIndex        =   49
         Top             =   2760
         Width           =   2895
         Begin VB.OptionButton op1s 
            Caption         =   "Asegurado"
            Height          =   255
            Left            =   120
            TabIndex        =   24
            Top             =   240
            Value           =   -1  'True
            Width           =   1575
         End
         Begin VB.OptionButton op2s 
            Caption         =   "Sin Seguro"
            Height          =   255
            Left            =   1680
            TabIndex        =   25
            Top             =   240
            Width           =   1575
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Ocurre:"
         Height          =   1095
         Left            =   600
         TabIndex        =   48
         Top             =   2760
         Width           =   8175
         Begin VB.TextBox txtocurre 
            Height          =   375
            Left            =   240
            TabIndex        =   23
            Top             =   480
            Width           =   7575
         End
         Begin VB.OptionButton op3 
            Caption         =   "Transborde"
            Height          =   255
            Left            =   3240
            TabIndex        =   22
            Top             =   240
            Width           =   1575
         End
         Begin VB.OptionButton op2 
            Caption         =   "Oficina"
            Height          =   255
            Left            =   1680
            TabIndex        =   21
            Top             =   240
            Width           =   1575
         End
         Begin VB.OptionButton op1 
            Caption         =   "Domicilio"
            Height          =   255
            Left            =   120
            TabIndex        =   20
            Top             =   240
            Value           =   -1  'True
            Width           =   1575
         End
      End
      Begin VB.TextBox txtestado2 
         Height          =   285
         Left            =   8625
         TabIndex        =   15
         Top             =   1320
         Width           =   3600
      End
      Begin VB.TextBox txtpais2 
         Height          =   285
         Left            =   8625
         TabIndex        =   16
         Top             =   1725
         Width           =   3600
      End
      Begin VB.TextBox txtcolonia2 
         Height          =   285
         Left            =   1545
         TabIndex        =   13
         Top             =   1680
         Width           =   6000
      End
      Begin VB.TextBox txtcp2 
         Height          =   285
         Left            =   1065
         TabIndex        =   17
         Top             =   2160
         Width           =   825
      End
      Begin VB.TextBox txtciudad2 
         Height          =   285
         Left            =   8625
         TabIndex        =   14
         Top             =   960
         Width           =   3600
      End
      Begin VB.TextBox txtdireccion2 
         Height          =   285
         Left            =   1545
         TabIndex        =   12
         Top             =   1275
         Width           =   6000
      End
      Begin VB.TextBox txtnombre2 
         Height          =   285
         Left            =   1545
         TabIndex        =   11
         Top             =   885
         Width           =   6000
      End
      Begin VB.TextBox txtcliente2 
         Height          =   285
         Left            =   1710
         MaxLength       =   6
         TabIndex        =   10
         Top             =   480
         Width           =   1005
      End
      Begin VB.TextBox txttelefonos2 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   2985
         TabIndex        =   18
         Top             =   2160
         Width           =   3600
      End
      Begin VB.Label Label23 
         BackStyle       =   0  'Transparent
         Caption         =   "Razón social:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   2925
         TabIndex        =   56
         Top             =   495
         Width           =   1215
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Transporte:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Index           =   21
         Left            =   6720
         TabIndex        =   53
         Top             =   2220
         Width           =   990
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Descripción:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Index           =   20
         Left            =   480
         TabIndex        =   52
         Top             =   4245
         Width           =   1080
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Index           =   17
         Left            =   600
         TabIndex        =   51
         Top             =   4650
         Width           =   510
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Index           =   13
         Left            =   600
         TabIndex        =   50
         Top             =   5040
         Width           =   510
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Estado:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Index           =   10
         Left            =   7680
         TabIndex        =   47
         Top             =   1365
         Width           =   660
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Pais:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Index           =   9
         Left            =   7680
         TabIndex        =   46
         Top             =   1770
         Width           =   435
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Colonia"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Index           =   8
         Left            =   600
         TabIndex        =   45
         Top             =   1725
         Width           =   645
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "CP:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Index           =   7
         Left            =   600
         TabIndex        =   44
         Top             =   2250
         Width           =   1005
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Ciudad:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Index           =   5
         Left            =   7680
         TabIndex        =   43
         Top             =   1005
         Width           =   1005
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Direccion:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Index           =   4
         Left            =   600
         TabIndex        =   42
         Top             =   1335
         Width           =   1005
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nombre:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Index           =   3
         Left            =   600
         TabIndex        =   41
         Top             =   930
         Width           =   1005
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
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
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Index           =   2
         Left            =   600
         TabIndex        =   40
         Top             =   525
         Width           =   660
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Telefonos:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Index           =   1
         Left            =   2040
         TabIndex        =   39
         Top             =   2220
         Width           =   915
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "ORIGEN:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   3015
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   12975
      Begin VB.TextBox txttelefonos1 
         Height          =   285
         Left            =   3585
         TabIndex        =   9
         Top             =   2160
         Width           =   3600
      End
      Begin VB.TextBox txtCliente1 
         Height          =   285
         Left            =   1560
         MaxLength       =   6
         TabIndex        =   1
         Top             =   480
         Visible         =   0   'False
         Width           =   1005
      End
      Begin VB.TextBox txtnombre1 
         Height          =   285
         Left            =   1545
         TabIndex        =   2
         Top             =   885
         Width           =   6000
      End
      Begin VB.TextBox txtdireccion1 
         Height          =   285
         Left            =   1545
         TabIndex        =   3
         Top             =   1275
         Width           =   6000
      End
      Begin VB.TextBox txtciudad1 
         Height          =   285
         Left            =   8640
         TabIndex        =   5
         Top             =   840
         Width           =   3600
      End
      Begin VB.TextBox txtcp1 
         Height          =   285
         Left            =   1560
         TabIndex        =   8
         Top             =   2160
         Width           =   825
      End
      Begin VB.TextBox txtcolonia1 
         Height          =   285
         Left            =   1545
         TabIndex        =   4
         Top             =   1680
         Width           =   6000
      End
      Begin VB.TextBox txtpais1 
         Height          =   285
         Left            =   8625
         TabIndex        =   7
         Top             =   1605
         Width           =   3600
      End
      Begin VB.TextBox txtestado1 
         Height          =   285
         Left            =   8625
         TabIndex        =   6
         Top             =   1200
         Width           =   3600
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Telefonos:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Index           =   0
         Left            =   2640
         TabIndex        =   37
         Top             =   2220
         Width           =   915
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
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
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Index           =   19
         Left            =   600
         TabIndex        =   36
         Top             =   525
         Visible         =   0   'False
         Width           =   660
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nombre:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Index           =   18
         Left            =   600
         TabIndex        =   35
         Top             =   930
         Width           =   1005
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Direccion:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Index           =   16
         Left            =   600
         TabIndex        =   34
         Top             =   1335
         Width           =   1005
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Ciudad:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Index           =   15
         Left            =   7680
         TabIndex        =   33
         Top             =   885
         Width           =   1005
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "CP:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Index           =   14
         Left            =   600
         TabIndex        =   32
         Top             =   2250
         Width           =   1005
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Colonia"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Index           =   12
         Left            =   600
         TabIndex        =   31
         Top             =   1725
         Width           =   645
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Pais:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Index           =   11
         Left            =   7680
         TabIndex        =   30
         Top             =   1650
         Width           =   435
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Estado:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Index           =   6
         Left            =   7680
         TabIndex        =   29
         Top             =   1245
         Width           =   660
      End
   End
End
Attribute VB_Name = "frmguias"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim rs As ADODB.Recordset, blnAgregar As Boolean
Dim strDatos$
Dim rsEmpresa As ADODB.Recordset
Private Sub cmdImprimir_Click()
With drGuias

.lblnombre1.Caption = txtnombre1.Text
.Label2.Caption = txtnombre1.Text
.lbldireccion1.Caption = "DIR.: " + txtdireccion1.Text
.Label3.Caption = "DIR.: " + txtdireccion1.Text
.lblcolonia1.Caption = "COL.: " + txtcolonia1.Text
.Label4.Caption = "COL.: " + txtcolonia1.Text
.lblciudad1.Caption = "CD.: " + txtciudad1.Text
.Label5.Caption = "CD.: " + txtciudad1.Text
.lblEstado1.Caption = "EDO.: " + txtestado1.Text
.Label6.Caption = "EDO.: " + txtestado1.Text
.lblcp1.Caption = "CP.: " + txtcp1.Text
.Label7.Caption = "CP.: " + txtcp1.Text
.lbltelefonos1 = "TEL.: " + txttelefonos1.Text
.Label8 = "TEL.: " + txttelefonos1.Text

.lblnombre2.Caption = "CTE.: " + txtnombre2.Text
.Label14.Caption = "CTE.: " + txtnombre2.Text
.lbldireccion2.Caption = "DIR.: " + txtdireccion2.Text
.Label9.Caption = "DIR.: " + txtdireccion2.Text
.lblcolonia2.Caption = "COL.: " + txtcolonia2.Text
.Label10.Caption = "COL.: " + txtcolonia2.Text
.lblciudad2.Caption = "CD.: " + txtciudad2.Text
.Label11.Caption = "CD.: " + txtciudad2.Text
.lblestado2.Caption = "EDO.: " + txtestado2.Text
.Label12.Caption = "EDO.: " + txtestado2.Text
.lblcp2.Caption = "CP.: " + txtcp2.Text
.Label15.Caption = "CP.: " + txtcp2.Text
.lbltelefonos.Caption = "TEL.: " + txttelefonos2.Text
.Label16.Caption = "TEL.: " + txttelefonos2.Text
.lbltransporte.Caption = "TRANSPORTE: " + txtTransporte.Text
.Label17.Caption = "TRANSPORTE: " + txtTransporte.Text
.lblpais2.Caption = "PAIS.: " + txtpais2.Text
.Label13.Caption = "PAIS.: " + txtpais2.Text
If op1.Value Then

.lblocurre.Caption = ""
.Label18.Caption = ""
End If

If op2.Value Then

.lblocurre.Caption = "OCURRE OFICINA"
.Label18.Caption = "OCURRE OFICINA"
End If

If op3.Value Then

.lblocurre.Caption = "TRANSBORDE"
.Label18.Caption = "TRANSBORDE"
End If
.lblocurre.Caption = .lblocurre.Caption + " " + txtocurre.Text
.Label18.Caption = .lblocurre.Caption

If op1s.Value Then
 .lblseguro.Caption = "ASEGURADO"
 .Label19.Caption = "ASEGURADO"
Else
 .lblseguro.Caption = "SIN SEGURO"
 .Label19.Caption = "SIN SEGURO"
End If
 
.lblatados.Caption = "DESCRIPCIÓN: " + txtatados.Text
.Label20.Caption = "DESCRIPCIÓN: " + txtatados.Text
.lbltotal.Caption = "TOTAL: " + txttotal.Text
.Label21.Caption = "TOTAL: " + txttotal.Text
.lblvalor.Caption = "VALOR: " + txtvalor.Text
.Label22.Caption = "VALOR: " + txtvalor.Text
End With
drGuias.Show
End Sub

Private Sub Form_Load()
Set rs = New ADODB.Recordset
Set rsEmpresa = New ADODB.Recordset
rsEmpresa.Open "Select * from vwempresa", de.cn, adOpenKeyset, adLockReadOnly
If rsEmpresa.RecordCount > 0 Then
    txtnombre1 = rsEmpresa!Nombre
    txtdireccion1 = rsEmpresa!direccion
    txtcolonia1 = rsEmpresa!Colonia
    txtciudad1 = rsEmpresa!ciudad
    txtestado1 = rsEmpresa!estado
    txtpais1 = rsEmpresa!pais
    txtcp1 = rsEmpresa!LugarExpedicion
    txttelefonos1 = rsEmpresa!telefono
End If
rsEmpresa.Close

    
    
    
End Sub

Private Sub txtatados_GotFocus()
SeleccionaTexto txtatados
End Sub

Private Sub txtatados_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txttotal.SetFocus
End If

End Sub

Private Sub txtciudad1_GotFocus()
SeleccionaTexto txtciudad1
End Sub

Private Sub txtciudad2_GotFocus()
SeleccionaTexto txtciudad2
End Sub

'Private Sub txtCliente1_KeyPress(KeyAscii As Integer)
'Select Case KeyAscii
'        Case 8
'            Exit Sub
'        Case 13
'            txtCliente1_Validate True
'        Case 27
'            Unload Me
'        Case Is < Asc("0"), Is > Asc("9")
'            KeyAscii = 0
'    End Select
'End Sub
'
'Private Sub txtCliente1_Validate(Cancel As Boolean)
'
'
'    If txtCliente1 <> "" Then
'        rs.MoveFirst
'        rs.Find "cveCliente = " & txtCliente1
'        If rs.EOF Or rs.BOF Then
'            'blnAgregar = True
'            MsgBox "Cliente no existe", vbInformation, "Pirma"
'
'        Else
'            ActualizaControles
'            txtcliente2.SetFocus
'            'blnAgregar = False
'        End If
'        Cancel = False
'    End If
'End Sub
Private Sub ActualizaControles2()
    If rs.State = 1 Then rs.Close
        
    rs.Open "Select * from vwGuias where cvecliente=" & txtcliente2 & " and cveRazonsocial=" & txtRazonSocial & " ", de.cn, adOpenKeyset, adLockPessimistic
    With rs
        'txtcliente2 = !cvecliente
        txtnombre2 = !Nombre
        txtdireccion2 = !direccion
        txtciudad2 = !ciudad
        txtcp2 = !cp
        txttelefonos2 = !telefono
        txtcolonia2 = !Colonia
        txtpais2 = !pais
        txtestado2 = !estado
        txtTransporte = !transporte
    End With
    rs.Close
End Sub
Private Sub ActualizaControles()
    With rs
        txtCliente1 = !cvecliente
        txtnombre1 = !Nombre
        txtdireccion1 = !direccion
        txtciudad1 = !ciudad
        txtcp1 = !cp
        txttelefonos1 = !telefono
        txtcolonia1 = !Colonia
        txtpais1 = !pais
        txtestado1 = !estado
        
        

    End With
End Sub

Private Sub txtCliente2_KeyPress(KeyAscii As Integer)
    

    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtcliente2) = "" Then
            varAyudaCatalogo = "Clientes"
            frmAyudaCatalogos.Show 1
            txtcliente2 = varcveAyuda
            
        End If
        txtCliente2_Validate True
        If Trim(txtcliente2) <> "" Then txtRazonSocial.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCliente2_Validate(Cancel As Boolean)
    

    On Error GoTo error
    If Trim(txtcliente2) = "" Then Exit Sub
    Dim i As Integer
    
    Set rs = New ADODB.Recordset
    
    If Val(txtcliente2) = 0 Then MsgBox "Indique un cliente válido.", vbCritical, "Mensaje": txtcliente2 = "": Exit Sub
    
    rs.Open "select * from clientes where cvecliente = " & Val(txtcliente2), de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then
        If rs!baja = 1 Then MsgBox "Cliente dado de baja, captura  no permitida.", vbCritical, "Mensaje": txtCliente = "": Exit Sub
        
        txtcliente2 = rs!cvecliente
        
    Else
        MsgBox "No existe cliente con esta clave", vbCritical, "Mensaje"
    End If
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


Private Sub txtcolonia1_GotFocus()
SeleccionaTexto txtcolonia1
End Sub

Private Sub txtcolonia2_GotFocus()
SeleccionaTexto txtcolonia2

End Sub

Private Sub txtcp1_GotFocus()
SeleccionaTexto txtcp1
End Sub



Private Sub txtcp2_GotFocus()
SeleccionaTexto txtcp2
End Sub

Private Sub txtdireccion1_GotFocus()
SeleccionaTexto txtdireccion1
End Sub



Private Sub txtdireccion2_GotFocus()
SeleccionaTexto txtdireccion2
End Sub

Private Sub txtestado1_GotFocus()
SeleccionaTexto txtestado1
End Sub

Private Sub txtestado2_GotFocus()
SeleccionaTexto txtestado2
End Sub

Private Sub txtnombre1_GotFocus()
    SeleccionaTexto txtnombre1
End Sub

Private Sub txtnombre2_GotFocus()
SeleccionaTexto txtnombre2
End Sub

Private Sub txtocurre_GotFocus()
SeleccionaTexto txtocurre
End Sub

Private Sub txtocurre_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txtatados.SetFocus
End If
End Sub

Private Sub txtpais1_GotFocus()
SeleccionaTexto txtpais1
End Sub

Private Sub txtpais2_GotFocus()
SeleccionaTexto txtpais2
End Sub

Private Sub txtRazonSocial_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtRazonSocial) = "" Then
            If Trim(txtcliente2) = "" Then MsgBox "Indique el cliente", vbCritical, "Mensaje": Exit Sub
            varAyudaCatalogo = "RazonSocial"
            varAyudaFiltro = txtcliente2
            frmAyudaCatalogos.Show 1
            txtRazonSocial = varcveAyuda
        End If

        txtRazonSocial_Validate True
        
        Exit Sub
    End If

    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtRazonSocial_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtRazonSocial) = "" Then Exit Sub

    ActualizaControles2
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txttelefonos1_GotFocus()
SeleccionaTexto txttelefonos1
End Sub

Private Sub txttelefonos2_GotFocus()
SeleccionaTexto txttelefonos2
End Sub

Private Sub txttotal_GotFocus()
SeleccionaTexto txttotal
End Sub

Private Sub txttotal_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txtvalor.SetFocus
End If

End Sub

Private Sub txtTransporte_GotFocus()
SeleccionaTexto txtTransporte

End Sub

Private Sub txtvalor_GotFocus()
SeleccionaTexto txtvalor

End Sub

Private Sub txtvalor_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
cmdImprimir.SetFocus
End If

End Sub
