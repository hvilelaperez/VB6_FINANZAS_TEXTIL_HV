VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Private mConnect As String
Public Property Get Parent() As Object
    Set Parent = oMDIParent
End Property

Public Property Let Parent(ByVal vNewValue As Object)
    Set oMDIParent = vNewValue
    If IsNumeric(oMDIParent.Tag) Then
        AnoPeriodoContableVigente = oMDIParent.Tag
    End If
End Property

Public Property Get AnoPeriodoContableVigente() As String
    AnoPeriodoContableVigente = sAnoPeriodoContableVigente
End Property

Public Property Let AnoPeriodoContableVigente(ByVal vNewValue As String)
    sAnoPeriodoContableVigente = vNewValue
    sAnoContableVigente = mid(sAnoPeriodoContableVigente, 1, 4)
    sPeriodoContableVigente = mid(sAnoPeriodoContableVigente, 5, 2)
End Property

Public Property Get Language() As Integer
    Language = iLanguage
End Property
Public Property Let Language(ByVal vNewValue As Integer)
    iLanguage = vNewValue
End Property


Public Property Let Rutas(ByVal mRutas As Variant)
    vRuta = mRutas
End Property
Public Property Get Rutas()
    Rutas = vRuta
End Property
Public Property Let Cod_Empresa(ByVal mCod_Empresa As String)
    vemp = mCod_Empresa
    vemp1 = vemp
    bCargaConexion = True
End Property
Public Property Let Cod_Perfil(ByVal mCod_Perfil As String)
    vper = mCod_Perfil
End Property
Public Property Let Cod_Opcion(ByVal mCod_Opcion As String)
    gsCod_Opcion = mCod_Opcion
End Property
Public Property Let Key_Node(ByVal mKey_Node As String)
    'gsKey_Node = mKey_Node
End Property
Public Property Let Permisos(ByVal mPermisos As String)
    'gsPermisos = mPermisos
End Property
Public Property Let Nom_Empresa(ByVal vNewValue As String)
    'gsNomEmpresa = vnewvalue
End Property

Public Property Let Nom_Aplicacion(ByVal vNewValue As String)
    'gsNomAplicacion = vnewvalue
End Property

Public Property Let Nom_Opcion(ByVal vNewValue As String)
    vNomFor = vNewValue
End Property

Public Property Let UserName(ByVal vNewValue As String)
    vusu = vNewValue
End Property

Public Property Get UserName() As String
    UserName = vusu
End Property

Public Property Let ConnectEmpresa(ByVal vNewValue As String)
    mConnect = vNewValue
    cCONNECT = mConnect
End Property

Public Property Let ConnectSeguridad(ByVal vNewValue As String)
    cSEGURIDAD = vNewValue
End Property

Public Function GetForm(sFormName) As Object
    sFormName = Trim(UCase(sFormName))
    Select Case sFormName
    Case "FRMREGFINAN"
        Set GetForm = New frmRegFinan
    Case "FRMREGMOV"
        Set GetForm = New frmRegMov
    Case "FRMDOCUMAUTORIZXGENERAR"
        Set GetForm = New frmDocumAutorizxGenerar
    Case "FRMSHOWCHEQUESEMISION"
        Set GetForm = New FrmShowChequesEmision
    Case "FRMSHOWCOMPRETENCION"
        Set GetForm = New frmShowCompRetencion
'    Case "FRMDOCUMENTOSPENDIENTESCOBRANZA"
'        Set GetForm = New FrmDocumentosPendientesCobranza
    Case "FRMSHOWCHEQUESDIFERIDOS"
        Set GetForm = New frmShowChequesDiferidos
    Case "FRMSHOWSALDOS_CONTABLES"
        Set GetForm = New frmShowSaldos_Contables
    Case "FRMSHOWSALDOS_BANCARIOS"
        Set GetForm = New frmShowSaldos_Bancarios
    Case "FRMREGBANCOS"
        Set GetForm = New frmRegBancos
    Case "FRM_CONTROL_CHEQUES"
        Set GetForm = New Frm_Control_Cheques
    Case "FRMREPANALITICOCUENTAS"
        Set GetForm = New frmRepAnaliticoCuentas
    Case "FRMRPTRETENCIONES"
        Set GetForm = New FrmRptRetenciones
    Case "FRMSHOWFI_CONCEPTOS"
        Set GetForm = New frmShowFI_Conceptos
    Case "FRMPROCESOCONCILIACIONBANCARIA"
        Set GetForm = New frmProcesoConciliacionBancaria
    Case "FRMSHOWCONCILIACIONBANCARIA"
        Set GetForm = New frmShowConciliacionBancaria
    Case "FRMREGFINANCTACTE"
        Set GetForm = New frmRegFinanCtaCte
    Case "FRMREGTIPDOC"
        Set GetForm = New frmRegTipDoc
    Case "FRMREGDETRACCIONES"
        Set GetForm = New frmRegDetracciones
    Case "FRMREPANALITICOCUENTASCONT"
        Set GetForm = New frmRepAnaliticoCuentasCont
    Case "FRMREPTRANSFERENCIAS"
        Set GetForm = New frmRepTransferencias
    Case "FRMSHOWDETRACCIONES"
        Set GetForm = New frmShowDetracciones
    Case "FRMMANTTIPO_CERTIFICADOS"
        Set GetForm = New frmMantTipo_Certificados
    Case "FRMGENERACIONPAQDETRACCIONES"
        Set GetForm = New frmGeneracionPaqDetracciones
    Case "FRMSHOWDOCUMPENDPAGO"
        Set GetForm = New frmShowDocumPendPago
    Case "FRMREGCHEQUESANULADOS"
        Set GetForm = New frmRegChequesAnulados
    Case "FRMSHOWRETENCIONMANUAL"
        Set GetForm = New frmShowRetencionManual
    Case "FRMSHOWACTUALIZACIONCOBRANZADETRACCION"
        Set GetForm = New frmShowActualizacionCobranzaDetraccion
    Case "FRMSHOWOPCIONESAVANZADAS"
        Set GetForm = New frmShowOpcionesAvanzadas
    Case "FRMSHOWFORMCONSULTA"
        Set GetForm = New frmShowFormConsulta
    Case "FRM_PAGO_MASIVO_VACACIONES"
        Set GetForm = New Frm_Pago_Masivo_Vacaciones
    Case "FRMGENERACIONPAQDETRACCIONESCLIENTES"
        Set GetForm = New frmGeneracionPaqDetraccionesClientes
    Case "FRMCONCILIARCHEQUE"
        Set GetForm = New FrmConciliarCheque
    Case "FRMGENERAMOVBANCARIODATABANCO"
        Set GetForm = New FrmGeneraMovBancarioDataBanco
    Case "FRMGENERAMOVBANCARIODATABANCOCOMISION"
        Set GetForm = New FrmGeneraMovBancarioDataBancoComision
        
    End Select
    
End Function



