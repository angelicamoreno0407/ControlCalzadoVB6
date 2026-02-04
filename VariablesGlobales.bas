Attribute VB_Name = "VariablesGlobales"
Public varAyudaCatalogo As String
Public varUsInicial As String
Public varAyudaFiltro As String
Public varcveAyuda As String
Public varUsuario As Integer
Public varDescAyuda As String
Public varCancelaLote As Integer
'Public varFiltroAyuda As Double
Public varEstiloAyuda As String
Public varProceso As String
Public varAutorizado As String
Public varUsuarioCancela As Integer
Public varUsuarioAutorizado As Integer
Public varSerieAyuda As String
Public bus
Public varTipoAyuda As String
Public varFolioAyuda As Double
Public varHistorico As Integer
Public varSemanal As Integer
Public varProductoAyuda As Double
Public varAyudaCteProducto As Double
'Public varAyudaFiltraLote As Double
Public varAyudaPedido As Double
Public varAyudaLoteBus As Double
Public varLotCli As Integer
Public varLotCliDes As Integer
Public varTipoDoc As String
Public varEmpresaNube As Integer
Public VarRSNube
Public VarVersion
Public Sesion
Public CnNube
Public LogoEmpresa
Public NombreCorto
Public CnTransfer
Public varImpEntradaalGrabar
Public varFilLotBus
Public PermListaPreciosMaq
Public permCierrePagoMaq
Public varImgBct
Public varPaquete
Public permAltaConceptosNomina
Public permEmpleados
Public permExplosionesOC
Public varMostrarSaldosFormato1
Public varNombreUsuario
Public varEtiquetaNom20
Public CantCPublic
Public OrigenPublic
Public rutafotoEmp
Public LeyendaNOmina
Public LeyendaNominaEspecial
Public LeyendaNominaNormal
Public Formato4Nom
' **************************************************
Public Const BIF_RETURNONLYFSDIRS = 1
Public Const BIF_DONTGOBELOWDOMAIN = 2
Public Const BIF_BROWSEFORCOMPUTER = &H1000
Public Const MAX_PATH = 260

Public Declare Function SHGetPathFromIDList Lib "shell32" (ByVal pidList As Long, ByVal lpBuffer As String) As Long
Public Declare Function lstrcat Lib "kernel32" Alias "lstrcatA" (ByVal lpString1 As String, ByVal lpString2 As String) As Long

Public Declare Function SHBrowseForFolder Lib "shell32" (lpbi As BrowseInfo) As Long

Public Type BrowseInfo
    hwndOwner As Long
    pIDLRoot As Long
    pszDisplayName As Long
    lpszTitle As Long
    ulFlags As Long
    lpfnCallback As Long
    lParam As Long
    iImage As Long
End Type
'   ******************************************************

Public LoteDetalle
