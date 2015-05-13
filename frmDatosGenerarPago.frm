VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form frmDatosGenerarPago 
   Caption         =   "Generar Pagos"
   ClientHeight    =   7620
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7965
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7620
   ScaleWidth      =   7965
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TxtNumOC 
      Height          =   285
      Left            =   4320
      MaxLength       =   6
      TabIndex        =   56
      Top             =   3240
      Width           =   735
   End
   Begin VB.TextBox TxtSerOC 
      Height          =   285
      Left            =   1440
      MaxLength       =   3
      TabIndex        =   54
      Top             =   3240
      Width           =   615
   End
   Begin VB.TextBox txtNom_Banco 
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   2010
      MaxLength       =   30
      TabIndex        =   3
      Top             =   465
      Width           =   5850
   End
   Begin VB.TextBox txtCod_Banco 
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   1395
      MaxLength       =   3
      TabIndex        =   2
      Top             =   465
      Width           =   555
   End
   Begin VB.Frame fraAsiento 
      Caption         =   "Seleccione Asiento"
      Height          =   2130
      Left            =   2400
      TabIndex        =   35
      Top             =   3480
      Visible         =   0   'False
      Width           =   3915
      Begin VB.ListBox lstAsientos 
         Height          =   1035
         ItemData        =   "frmDatosGenerarPago.frx":0000
         Left            =   150
         List            =   "frmDatosGenerarPago.frx":0002
         TabIndex        =   36
         Top             =   285
         Width           =   3600
      End
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   510
         Left            =   720
         TabIndex        =   37
         Top             =   1425
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmDatosGenerarPago.frx":0004
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
   End
   Begin VB.TextBox txtBeneficiario 
      BackColor       =   &H80000014&
      Height          =   300
      Left            =   1395
      MaxLength       =   60
      ScrollBars      =   3  'Both
      TabIndex        =   10
      Top             =   1620
      Width           =   6495
   End
   Begin VB.TextBox txtSer_Cheque 
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   5100
      MaxLength       =   3
      TabIndex        =   8
      Top             =   1230
      Width           =   555
   End
   Begin VB.TextBox txtNum_Cheque 
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   5715
      MaxLength       =   30
      TabIndex        =   9
      Top             =   1230
      Width           =   2175
   End
   Begin VB.TextBox txtTipo_Cambio_Otros 
      Alignment       =   1  'Right Justify
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   6285
      TabIndex        =   14
      Text            =   "0"
      Top             =   2415
      Width           =   1185
   End
   Begin VB.TextBox txtTipo_Cambio 
      Alignment       =   1  'Right Justify
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   6285
      TabIndex        =   13
      Text            =   "0"
      Top             =   2040
      Width           =   1185
   End
   Begin VB.TextBox txtDes_Chequera 
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   2025
      MaxLength       =   30
      TabIndex        =   7
      Top             =   1230
      Width           =   2175
   End
   Begin VB.TextBox txtSec_Chequera 
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   1410
      MaxLength       =   3
      TabIndex        =   6
      Top             =   1230
      Width           =   555
   End
   Begin VB.TextBox Text2 
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   5700
      MaxLength       =   30
      TabIndex        =   21
      Top             =   825
      Width           =   2175
   End
   Begin VB.TextBox Text1 
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   5085
      MaxLength       =   3
      TabIndex        =   20
      Top             =   825
      Width           =   555
   End
   Begin VB.TextBox txtDes_TipPago 
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   2025
      MaxLength       =   30
      TabIndex        =   1
      Top             =   75
      Width           =   5850
   End
   Begin VB.TextBox txtCod_Transaccion 
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   1410
      TabIndex        =   0
      Top             =   75
      Width           =   555
   End
   Begin VB.TextBox txtCod_Cuenta 
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   2025
      MaxLength       =   30
      TabIndex        =   5
      Top             =   840
      Width           =   2175
   End
   Begin VB.TextBox txtCod_SecCuenta 
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   1410
      MaxLength       =   3
      TabIndex        =   4
      Top             =   840
      Width           =   555
   End
   Begin VB.TextBox txtGlosa 
      BackColor       =   &H80000014&
      Height          =   300
      Left            =   1365
      MaxLength       =   30
      ScrollBars      =   3  'Both
      TabIndex        =   15
      Top             =   2880
      Width           =   6495
   End
   Begin MSComCtl2.DTPicker dtpFec_Movimiento 
      Height          =   315
      Left            =   1365
      TabIndex        =   11
      Top             =   2070
      Width           =   1290
      _ExtentX        =   2275
      _ExtentY        =   556
      _Version        =   393216
      Format          =   95223809
      CurrentDate     =   37543
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2865
      TabIndex        =   42
      Top             =   6960
      Width           =   2325
      _ExtentX        =   4101
      _ExtentY        =   900
      Custom          =   $"frmDatosGenerarPago.frx":009A
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1100
      ControlHeigth   =   490
      ControlSeparator=   80
   End
   Begin MSComCtl2.DTPicker dtpFec_CobroPrevista 
      Height          =   315
      Left            =   1365
      TabIndex        =   12
      Top             =   2475
      Width           =   1290
      _ExtentX        =   2275
      _ExtentY        =   556
      _Version        =   393216
      Format          =   95223809
      CurrentDate     =   37543
   End
   Begin VB.Frame fraTotal 
      Caption         =   "Ingrese el Importe Total Cargado"
      Height          =   1545
      Left            =   30
      TabIndex        =   38
      Top             =   5235
      Width           =   7830
      Begin VB.CheckBox ChkBenef 
         Caption         =   "Benef"
         Height          =   255
         Left            =   7020
         TabIndex        =   52
         Top             =   1100
         Width           =   735
      End
      Begin VB.TextBox txtNum_RucAne 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   5380
         MaxLength       =   15
         TabIndex        =   50
         Top             =   1110
         Width           =   1545
      End
      Begin VB.TextBox txtCod_TipAne 
         Height          =   285
         Left            =   1545
         MaxLength       =   1
         TabIndex        =   48
         Top             =   1110
         Width           =   400
      End
      Begin VB.TextBox txtDes_Ane 
         Height          =   285
         Left            =   2020
         TabIndex        =   47
         Top             =   1110
         Width           =   2625
      End
      Begin VB.CommandButton cmdConcepto 
         Caption         =   "..."
         Height          =   285
         Left            =   6015
         TabIndex        =   43
         Top             =   435
         Width           =   375
      End
      Begin VB.TextBox txtConcepto_Des 
         Height          =   285
         Left            =   2505
         TabIndex        =   40
         Top             =   420
         Width           =   3465
      End
      Begin VB.TextBox txt_Importe 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1545
         TabIndex        =   41
         Text            =   "0"
         Top             =   765
         Width           =   1305
      End
      Begin VB.TextBox txtConcepto_Cod 
         Height          =   285
         Left            =   1545
         MaxLength       =   4
         TabIndex        =   39
         Top             =   420
         Width           =   825
      End
      Begin VB.Label Label18 
         Caption         =   "RUC  :"
         Height          =   255
         Left            =   4820
         TabIndex        =   51
         Top             =   1125
         Width           =   735
      End
      Begin VB.Label Label17 
         Caption         =   "Anexo  :"
         Height          =   255
         Left            =   105
         TabIndex        =   49
         Top             =   1125
         Width           =   855
      End
      Begin VB.Label Label16 
         Caption         =   "Concepto  :"
         Height          =   255
         Left            =   105
         TabIndex        =   45
         Top             =   435
         Width           =   855
      End
      Begin VB.Label Label15 
         Caption         =   "Importe :"
         Height          =   255
         Left            =   105
         TabIndex        =   44
         Top             =   780
         Width           =   615
      End
   End
   Begin VB.Frame fraTransferencia 
      Caption         =   "Transferencia"
      Height          =   1605
      Left            =   30
      TabIndex        =   27
      Top             =   3510
      Visible         =   0   'False
      Width           =   7830
      Begin VB.ListBox txtSec_CtaCte_Externo 
         Height          =   840
         ItemData        =   "frmDatosGenerarPago.frx":012C
         Left            =   1515
         List            =   "frmDatosGenerarPago.frx":012E
         TabIndex        =   32
         Top             =   615
         Width           =   6015
      End
      Begin VB.TextBox txtNom_Banco_Externo 
         BackColor       =   &H80000014&
         Enabled         =   0   'False
         Height          =   285
         Left            =   2145
         MaxLength       =   30
         TabIndex        =   29
         Top             =   225
         Width           =   5385
      End
      Begin VB.TextBox txtCod_Banco_Externo 
         BackColor       =   &H80000014&
         Enabled         =   0   'False
         Height          =   285
         Left            =   1530
         MaxLength       =   3
         TabIndex        =   28
         Top             =   225
         Width           =   555
      End
      Begin VB.Label Label12 
         Caption         =   "Cuenta Cte Bancaria Externa :"
         Height          =   420
         Left            =   165
         TabIndex        =   31
         Tag             =   "Anexo Type"
         Top             =   510
         Width           =   1230
      End
      Begin VB.Label Label11 
         Caption         =   "Banco Externo:"
         Height          =   180
         Left            =   165
         TabIndex        =   30
         Tag             =   "Anexo Type"
         Top             =   270
         Width           =   1170
      End
   End
   Begin VB.Label Label20 
      AutoSize        =   -1  'True
      Caption         =   "Número Orden de Compra :"
      Height          =   195
      Left            =   2280
      TabIndex        =   55
      Top             =   3240
      Width           =   1935
   End
   Begin VB.Label Label19 
      AutoSize        =   -1  'True
      Caption         =   "Serie O/C. :"
      Height          =   195
      Left            =   120
      TabIndex        =   53
      Top             =   3240
      Width           =   840
   End
   Begin VB.Label Label1 
      Caption         =   "Banco :"
      Height          =   180
      Left            =   30
      TabIndex        =   46
      Tag             =   "Anexo Type"
      Top             =   510
      Width           =   1005
   End
   Begin VB.Label Label14 
      Caption         =   "Beneficiario :"
      Height          =   180
      Left            =   75
      TabIndex        =   34
      Tag             =   "Anexo Type"
      Top             =   1665
      Width           =   990
   End
   Begin VB.Label Label13 
      Caption         =   " Nro Cheque :"
      Height          =   180
      Left            =   4185
      TabIndex        =   33
      Tag             =   "Anexo Type"
      Top             =   1260
      Width           =   930
   End
   Begin VB.Label Label10 
      Caption         =   "Tipo de Cambio Otra Moneda a $"
      Height          =   225
      Left            =   3600
      TabIndex        =   26
      Tag             =   "Anexo Type"
      Top             =   2475
      Width           =   2610
   End
   Begin VB.Label Label7 
      Caption         =   "Tipo de Cambio $ a S/.:"
      Height          =   225
      Left            =   3600
      TabIndex        =   25
      Tag             =   "Anexo Type"
      Top             =   2100
      Width           =   1800
   End
   Begin VB.Label Label2 
      Caption         =   "Fecha de Cobro Prevista"
      Height          =   450
      Left            =   45
      TabIndex        =   24
      Top             =   2445
      Width           =   1350
   End
   Begin VB.Label Label6 
      Caption         =   "Chequera :"
      Height          =   180
      Left            =   45
      TabIndex        =   23
      Tag             =   "Anexo Type"
      Top             =   1245
      Width           =   810
   End
   Begin VB.Label Label5 
      Caption         =   "Moneda:"
      Height          =   195
      Left            =   4245
      TabIndex        =   22
      Tag             =   "Anexo Type"
      Top             =   885
      Width           =   735
   End
   Begin VB.Label Label9 
      Caption         =   "Fecha Movimiento:"
      Height          =   225
      Left            =   45
      TabIndex        =   19
      Top             =   2115
      Width           =   1380
   End
   Begin VB.Label Label8 
      Caption         =   "Tipo Cancelación:"
      Height          =   465
      Left            =   45
      TabIndex        =   18
      Tag             =   "Anexo Type"
      Top             =   0
      Width           =   1005
   End
   Begin VB.Label Label3 
      Caption         =   "Cuenta Bancaria :"
      Height          =   180
      Left            =   45
      TabIndex        =   17
      Tag             =   "Anexo Type"
      Top             =   855
      Width           =   1230
   End
   Begin VB.Label Label4 
      Caption         =   "Glosa :"
      Height          =   180
      Left            =   45
      TabIndex        =   16
      Tag             =   "Anexo Type"
      Top             =   2940
      Width           =   720
   End
End
Attribute VB_Name = "frmDatosGenerarPago"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public oParent As Object
Public Codigo As String, DESCRIPCION As String
Public TipoAdd As String
Public bOk As Boolean
Public strSQL As String
Public sFlg_GenerarPagoDirectamente As String, dNum_Paquete_Detracciones As Double
Public dNum_Autorizacion As Double, sCod_TipAnex As String, sCod_Anxo As String, _
       sFlag_Moneda As String
Dim sFlg_Cheque As String
Dim sCod_TipDocCancelacion As String
Dim sTipoDocAutorizar As String

Public strCod_Anxo As String

Private Sub GenerarPagos()
On Error GoTo errx
Dim sSQl As String
Dim sSec_CtaCte_Externo As String

If UCase(oParent.Name) <> "FRMSHOWDOCUMPENDPAGO" Then
    sFlg_GenerarPagoDirectamente = "N"
End If

'Dim Con As New ADODB.Connection
'Con.ConnectionString = cCONNECT
'Con.Open
'Con.BeginTrans

If sFlg_GenerarPagoDirectamente = "S" Then
    'If Not oParent.AUTORIZARYENVIARALPAGO2(Con) Then
    '    Aviso "No se pudo realizar con exito la autorización de los documentos", 1
    '    Exit Sub
    'End If
End If

If txtSec_CtaCte_Externo.ListIndex <> -1 Then
    sSec_CtaCte_Externo = txtSec_CtaCte_Externo.Text
Else
    sSec_CtaCte_Externo = ""
End If

If txtConcepto_Cod.Text <> "" Then
    If txt_Importe.Text <= 0 Then
        Aviso "IMPORTE DE CONCEPTO ES OBLIGATORIO CUANDO SE SELECCIONA UN CONCEPTO ASOCIADO", 1
        Exit Sub
    End If
End If

If dNum_Paquete_Detracciones = 0 Then
'    sSQl = "FI_Procesa_Movimientos_Bancarios1 '$','$','$',$,$,'$','$','$','$','$','$','$','$','$','$','$','$','$','$','$'"
'    sSQl = VBsprintf(sSQl, TxtCod_Banco.Text, txtCod_SecCuenta.Text, TxtSec_Chequera.Text, _
'        txtTipo_Cambio.Text, txtTipo_Cambio_Otros.Text, dtpFec_Movimiento.Value, dtpFec_CobroPrevista.Value, _
'        txtGlosa.Text, vusu, ComputerName(), txtCod_Transaccion.Text, txtCod_Banco_Externo.Text, _
 '        sSec_CtaCte_Externo, 0, txtSer_Cheque.Text, txtNum_Cheque.Text, _
'        txtBeneficiario.Text, txtConcepto_Cod.Text, txt_Importe.Text, dNum_Paquete_Detracciones)
        
    sSQl = "FI_AUTORIZA_Y_GENERA_MOV_BANCARIO '$','$', '$','$','$',$,$,'$','$','$','$','$','$','$','$','$','$','$','$','$','$','$','$','$'"
    sSQl = VBsprintf(sSQl, dNum_Autorizacion, sTipoDocAutorizar, txtCod_Banco.Text, txtCod_SecCuenta.Text, txtSec_Chequera.Text, _
        txtTipo_Cambio.Text, txtTipo_Cambio_Otros.Text, dtpFec_Movimiento.Value, dtpFec_CobroPrevista.Value, _
        txtGlosa.Text, vusu, ComputerName(), txtCod_Transaccion.Text, txtCod_Banco_Externo.Text, _
        sSec_CtaCte_Externo, 0, txtSer_Cheque.Text, txtNum_Cheque.Text, _
        txtBeneficiario.Text, txtConcepto_Cod.Text, txt_Importe.Text, dNum_Paquete_Detracciones, RTrim(txtCod_TipAne.Text), _
        RTrim(strCod_Anxo), Trim(TxtSerOC.Text), Trim(TxtNumOC.Text))
        
Else
    sSQl = "UP_CN_Docum_PAGOS_PAQUETE_DETRACCION  '$','$','$', '$','$','$',$,$,'$','$','$','$','$','$','$','$','$','$','$','$','$','$'"
    sSQl = VBsprintf(sSQl, dNum_Paquete_Detracciones, sAnoContableVigente, sPeriodoContableVigente, txtCod_Banco.Text, txtCod_SecCuenta.Text, txtSec_Chequera.Text, _
        txtTipo_Cambio.Text, txtTipo_Cambio_Otros.Text, dtpFec_Movimiento.Value, dtpFec_CobroPrevista.Value, _
        txtGlosa.Text, vusu, ComputerName(), txtCod_Transaccion.Text, txtCod_Banco_Externo.Text, _
        sSec_CtaCte_Externo, 0, txtSer_Cheque.Text, txtNum_Cheque.Text, _
        txtBeneficiario.Text, txtConcepto_Cod.Text, txt_Importe.Text)
End If

ExecuteSQL cCONNECT, sSQl

'ExecuteCommandSQL cCONNECT, ssql
'Con.Execute sSQl
'Con.CommitTrans
Mensaje kMESSAGE_INF_PROCESS_SATISFACTO

If sFlg_GenerarPagoDirectamente = "S" Or dNum_Paquete_Detracciones > 0 Then
    
    Load frmMovimBancPagoDirecto
    frmMovimBancPagoDirecto.dnum_Autorizacion_Pago = dNum_Autorizacion
    frmMovimBancPagoDirecto.dNum_Paquete_Detracciones = dNum_Paquete_Detracciones
    frmMovimBancPagoDirecto.Buscar
    frmMovimBancPagoDirecto.ChkSeleccionar.Value = "0"
    
    MuestraVoucher
    frmMovimBancPagoDirecto.Buscar
    frmMovimBancPagoDirecto.Show vbModal
    Set frmMovimBancPagoDirecto = Nothing
End If

If dNum_Paquete_Detracciones > 0 Then
    oParent.Reporte
End If

oParent.Buscar

Unload Me

Exit Sub
errx:
    errores err.Number
'    If Not Con Is Nothing Then
'        Con.RollbackTrans
'        Con.Close
'        Set Con = Nothing
'    End If
    
    oParent.Buscar
    Unload Me
End Sub

Private Sub CargarTipoDocumentoaAutorizar()
On Error GoTo errorx
    Dim sSQl As String

    sSQl = "select cod_tipdoc from CN_SegLetNC where cod_opcion = '$'"
    sSQl = VBsprintf(sSQl, gsCod_Opcion)
    sTipoDocAutorizar = RTrim(DevuelveCampo(sSQl, cCONNECT))

Exit Sub
errorx:
    errores err.Number
End Sub

Private Sub ChkBenef_Click()
    If ChkBenef.Value = 1 Then
       txtBeneficiario.Text = txtDes_Ane.Text
    Else
       txtBeneficiario.Text = ""
    End If
End Sub

Private Sub dtpFec_CobroPrevista_CallbackKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer, ByVal CallbackField As String, CallbackDate As Date)
    If KeyCode = vbKeyReturn Then
        dtpFec_CobroPrevista.SetFocus
    End If
End Sub

Private Sub dtpFec_CobroPrevista_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        txtTipo_Cambio.SetFocus
    End If

End Sub

Private Sub dtpFec_CobroPrevista_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        dtpFec_CobroPrevista.SetFocus
    End If
End Sub


Private Sub dtpFec_Movimiento_CallbackKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer, ByVal CallbackField As String, CallbackDate As Date)

    If KeyCode = vbKeyReturn Then
        txtTipo_Cambio.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_venta('" & dtpFec_Movimiento.Value & "','')", cCONNECT)
        txtTipo_Cambio_Otros.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_venta('" & dtpFec_Movimiento.Value & "','EUR')", cCONNECT)
        dtpFec_CobroPrevista.SetFocus
    End If

End Sub

Private Sub dtpFec_Movimiento_Change()
        txtTipo_Cambio.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_venta ('" & dtpFec_Movimiento.Value & "','')", cCONNECT)
        txtTipo_Cambio_Otros.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_venta ('" & dtpFec_Movimiento.Value & "','EUR')", cCONNECT)
        
        dtpFec_CobroPrevista.Value = dtpFec_Movimiento
End Sub

Private Sub dtpFec_Movimiento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        txtTipo_Cambio.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_venta ('" & dtpFec_Movimiento.Value & "','')", cCONNECT)
        txtTipo_Cambio_Otros.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_venta ('" & dtpFec_Movimiento.Value & "','EUR')", cCONNECT)
        dtpFec_CobroPrevista.SetFocus
    End If

End Sub

Private Sub dtpFec_Movimiento_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtTipo_Cambio.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_venta ('" & dtpFec_Movimiento.Value & "','')", cCONNECT)
        txtTipo_Cambio_Otros.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_venta ('" & dtpFec_Movimiento.Value & "','EUR')", cCONNECT)
        dtpFec_CobroPrevista.SetFocus
    End If
End Sub

Private Sub Form_Load()
    CargarTipoDocumentoaAutorizar
    
    dtpFec_CobroPrevista.Value = Date
    dtpFec_Movimiento.Value = Date
    
    txtTipo_Cambio.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_venta ('" & dtpFec_Movimiento.Value & "','')", cCONNECT)
    txtTipo_Cambio_Otros.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_venta ('" & dtpFec_Movimiento.Value & "','EUR')", cCONNECT)
    sFlg_GenerarPagoDirectamente = DevuelveCampo("SELECT  isnull(Flg_Gererar_Pago_Directamente,'N') FROM CN_CONTROL_ADICIONAL ", cCONNECT)
    
    If sFlg_GenerarPagoDirectamente = "S" Then
        fraTotal.Visible = True
    Else
        fraTotal.Visible = False
    End If
    
    OrdenCompra (sCod_Anxo)
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "GENERAR"
            GenerarPagos
        Case "SALIR"
            Unload Me
    End Select
End Sub


Private Sub txt_Importe_GotFocus()
    SelectionText txt_Importe
End Sub

Private Sub txtAnexo_Des_KeyPress(KeyAscii As Integer)

End Sub
Private Sub TxtSerOC_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        TxtSerOC.Text = Right("000" & Trim(TxtSerOC.Text), 3)
        TxtNumOC.SetFocus
    End If
End Sub
Private Sub TxtNumOC_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        TxtNumOC.Text = Right("000000" & Trim(TxtNumOC.Text), 6)
    End If
End Sub
Private Sub txtBeneficiario_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        dtpFec_Movimiento.SetFocus
    End If
End Sub

Private Sub txtCod_Banco_Change()
    txtCod_SecCuenta.Text = ""
    txtCod_Cuenta.Text = ""
End Sub

Private Sub txtCod_Banco_Externo_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If Trim(txtCod_Banco.Text) <> "" Then
            Call BUSCA_BANCO_EXTERNO(1, 1)
        Else
            txtNom_Banco.Text = ""
            Call BUSCA_BANCO_EXTERNO(2, 1)
        End If
    End If

End Sub

Private Sub TxtCod_Banco_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If Trim(txtCod_Banco.Text) <> "" Then
            Call BUSCA_BANCO(1, 1)
        Else
            txtNom_Banco.Text = ""
            Call BUSCA_BANCO(2, 1)
        End If
    End If

End Sub


Private Sub txtCod_TipAne_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr$(KeyAscii)))
End Sub


Private Sub txtConcepto_Cod_GotFocus()
    SelectionText txtConcepto_Cod
End Sub

Private Sub txtDes_Ane_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
     Call Busca_Opcion_Anexo1("Num_Ruc", "Des_Anexo", txtCod_TipAne, txtNum_RucAne, txtDes_Ane, txtCod_TipAne, 2, Me)
     SendKeys "{TAB}"
     If Codigo <> "" Then
                    If Ubic = 1 Then
                        txtCod_Transaccion.Text = Trim(Codigo)
                        txtDes_TipPago.Text = Trim(DESCRIPCION)
                        SendKeys "{TAB}"
                    Else
                    End If
     End If
  Else
     KeyAscii = Asc(UCase(Chr$(KeyAscii)))
  End If
End Sub

Private Sub txtDes_TipPago_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
End Sub

Private Sub txtGlosa_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If sFlg_GenerarPagoDirectamente = "S" Then
            txtConcepto_Cod.SetFocus
        Else
            FunctButt1.SetFocus
        End If
    End If
End Sub

Private Sub txtNom_Banco_Change()
    txtCod_SecCuenta.Text = ""
    txtCod_Cuenta.Text = ""
End Sub

Private Sub txtnom_Banco_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        Call BUSCA_BANCO(2, 1)
    End If
End Sub

Private Sub txtCod_SecCuenta_KEYPRESS(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If Trim(txtCod_SecCuenta.Text) <> "" Then
            Call BUSCA_SEC_CUENTA(1, 1)
        Else
            Call BUSCA_SEC_CUENTA(2, 1)
        End If
    End If
End Sub

Sub BUSCA_BANCO(Tipo As Integer, Ubic As Integer)
Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset

Set oTipo.oParent = Me
txtCod_Banco = Trim(txtCod_Banco)
txtNom_Banco = Trim(txtCod_Banco)
If Ubic = 1 Then
    oTipo.SQuery = "EXEC CN_SM_MUESTRA_BANCO_CANCELACION_ANX_TRAN " & Tipo & ", '" & _
                   sCod_TipAnex & "', '" & sCod_Anxo & "', '" & txtCod_Banco _
                   & "', '" & txtNom_Banco & "', '" & txtCod_Transaccion & "'"
Else
    
End If
oTipo.CARGAR_DATOS
oTipo.gexLista.Columns("Código").Width = 750
oTipo.gexLista.Columns("Descripción").Width = 3500
oTipo.Show 1
If Codigo <> "" Then
    If Ubic = 1 Then
        txtCod_Banco.Text = Trim(Codigo)
        txtNom_Banco.Text = Trim(DESCRIPCION)
        txtCod_SecCuenta.SetFocus
    Else
    End If
End If
Codigo = ""
DESCRIPCION = ""
Set oTipo = Nothing
Set Rs = Nothing
End Sub

'Sub Busca_Banco(Tipo As Integer, Ubic As Integer)
'    Select Case Tipo
'        Case 1:
'                If Ubic = 1 Then
'                    Strsql = "SELECT Nom_Banco FROM TG_BANCO WHERE Cod_Banco = '" & txtCod_Banco.Text & "' AND Flg_Banco_Letra <> '*'"
'                    txtNom_Banco.Text = Trim(DevuelveCampo(Strsql, cCONNECT))
'
'                    txtCod_Transaccion.SetFocus
'                Else
'
'                End If
'        Case 2:
'                Dim oTipo As New frmBusqGeneral
'                Dim rs As New ADODB.Recordset
'                Set oTipo.oParent = Me
'                If Ubic = 1 Then
'                    oTipo.SQuery = "SELECT Cod_Banco as Código, Nom_Banco as Descripción  FROM TG_BANCO WHERE Nom_Banco  like '%" & Trim(txtNom_Banco.Text) & "%' AND Flg_Banco_Letra <> '*'"
'                Else
'                End If
'                oTipo.CARGAR_DATOS
'                oTipo.Show 1
'                If Codigo <> "" Then
'                    If Ubic = 1 Then
'                        txtCod_Banco.Text = Trim(Codigo)
'                        txtNom_Banco.Text = Trim(Descripcion)
'
'                        txtCod_Transaccion.SetFocus
'                    Else
'                    End If
'                End If
'                Set oTipo = Nothing
'                Set rs = Nothing
'    End Select
'End Sub
Sub BUSCA_SEC_CUENTA(Tipo As Integer, Ubic As Integer)
Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset
Set oTipo.oParent = Me

If Ubic = 1 Then
    oTipo.SQuery = "EXEC CN_SM_MUESTRA_CUENTAS_MONEDA_BANCO_TRAN '" & _
    txtCod_Banco.Text & "', '" & sFlag_Moneda & "', '" & txtCod_Transaccion & "'"
Else
    
End If
oTipo.CARGAR_DATOS
oTipo.gexLista.Columns("Código").Width = 750
oTipo.gexLista.Columns("Descripción").Width = 3500
oTipo.Show 1
If Codigo <> "" Then
    If Ubic = 1 Then
        txtCod_SecCuenta.Text = Trim(Codigo)
        txtCod_Cuenta.Text = Trim(DESCRIPCION)
        txtSec_Chequera.SetFocus
    Else
        
    End If
End If
Codigo = ""
DESCRIPCION = ""
Set oTipo = Nothing
Set Rs = Nothing

End Sub

'Sub BUSCA_SEC_CUENTA(Tipo As Integer, Ubic As Integer)
'    Select Case Tipo
'        Case 1:
'                If Ubic = 1 Then
'                    Strsql = "SELECT Sec_Cuenta_Banco FROM TG_BANCOS_CUENTAS WHERE Cod_Banco = '" & txtCod_Banco.Text & "' AND Sec_Cuenta_Banco = '" & txtCod_SecCuenta.Text & "'"
'                    txtCod_Cuenta.Text = Trim(DevuelveCampo(Strsql, cCONNECT))
'                    If sFlg_Cheque = "S" Then
'                        txtSec_Chequera.SetFocus
'                    Else
'                        dtpFec_Movimiento.SetFocus
'                    End If
'                Else
'                End If
'        Case 2:
'                Dim oTipo As New frmBusqGeneral
'                Dim rs As New ADODB.Recordset
'                Set oTipo.oParent = Me
'                If Ubic = 1 Then
'                    oTipo.SQuery = "SELECT Sec_Cuenta_Banco  as Código, Cod_cuenta as Descripción FROM TG_BANCOS_CUENTAS WHERE Cod_Banco  = '" & txtCod_Banco.Text & "'"
'                Else
'                End If
'                oTipo.CARGAR_DATOS
'                oTipo.Show 1
'                If Codigo <> "" Then
'                    If Ubic = 1 Then
'                        txtCod_SecCuenta.Text = Trim(Codigo)
'                        txtCod_Cuenta.Text = Trim(Descripcion)
'                        If sFlg_Cheque = "S" Then
'                            txtSec_Chequera.SetFocus
'                        Else
'                            dtpFec_Movimiento.SetFocus
'                        End If
'
'                    Else
'                    End If
'                End If
'                Set oTipo = Nothing
'                Set rs = Nothing
'    End Select
'End Sub

Sub BUSCA_SEC_CHEUQERA(Tipo As Integer, Ubic As Integer)
    Select Case Tipo
        Case 1:
                If Ubic = 1 Then
                    strSQL = "SELECT Sec_Chequera FROM TG_BANCOS_CUENTAS_CHEQUERAS WHERE Cod_Banco = '" & txtCod_Banco.Text & "' AND Sec_Cuenta_Banco = '" & txtCod_SecCuenta.Text & "' AND Flg_Activa = 'S' "
                    If sFlg_GenerarPagoDirectamente = "S" Then
                        txtSer_Cheque.SetFocus
                    Else
                        dtpFec_Movimiento.SetFocus
                    End If
                Else
                End If
        Case 2:
                Dim oTipo As New frmBusqGeneral
                Dim Rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                If Ubic = 1 Then
                    oTipo.SQuery = "SELECT Sec_CHEQUERA  as Código, Serie + ' ' + convert(varchar , ult_numero) as Descripción FROM TG_BANCOS_CUENTAS_CHEQUERAS WHERE Cod_Banco  = '" & txtCod_Banco.Text & "' AND SEC_CUENTA_BANCO = '" & txtCod_SecCuenta.Text & "' AND Flg_Activa = 'S'"
                Else
                End If
                oTipo.CARGAR_DATOS
                oTipo.Show 1
                If Codigo <> "" Then
                    If Ubic = 1 Then
                        txtSec_Chequera.Text = Trim(Codigo)
                        txtDes_Chequera.Text = Trim(DESCRIPCION)
                        If sFlg_GenerarPagoDirectamente = "S" Then
                            txtSer_Cheque.SetFocus
                        Else
                            dtpFec_Movimiento.SetFocus
                        End If
                    Else
                    End If
                End If
                Set oTipo = Nothing
                Set Rs = Nothing
    End Select
End Sub




Private Sub txtSec_Chequera_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If Trim(txtSec_Chequera.Text) <> "" Then
            Call BUSCA_SEC_CHEUQERA(1, 1)
        Else
            txtDes_Chequera.Text = ""
            Call BUSCA_SEC_CHEUQERA(2, 1)
        End If
        If Trim(txtSec_Chequera.Text) <> "" And DevuelveCampo("SELECT Flg_Muestra_Siguiente_Num_Cheque FROM FI_CONTROL", cCONNECT) = "S" Then
           Dim rsNum_Cheque As ADODB.Recordset
        
           sSQl = "EXEC FI_GENERA_NUM_CHEQUE " & _
                  "'" & txtCod_Banco.Text & "'," & _
                  "'" & txtCod_SecCuenta.Text & "'," & _
                  "'" & txtSec_Chequera.Text & "', " & _
                  "'N'"

           Set rsNum_Cheque = GetDataSet(cCONNECT, sSQl)
           If Not rsNum_Cheque.EOF Then
              txtSer_Cheque.Text = rsNum_Cheque!Ser_Cheque
              txtNum_Cheque = rsNum_Cheque!Num_Cheque
           End If
        End If
    End If
End Sub

Private Sub txtSec_CtaCte_Externo_Change()

End Sub

Private Sub txtSec_CtaCte_Externo_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        
    End If
End Sub


Private Sub txtSer_Cheque_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtNum_Cheque.SetFocus
    End If
End Sub

Private Sub txtNum_Cheque_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        Call Validar
    End If
End Sub

Private Sub Validar()
On Error GoTo errx
Dim sSQl As String

sSQl = "Fi_ValidaCheque '$','$','$' "

sSQl = VBsprintf(sSQl, txtCod_Banco, txtCod_SecCuenta, txtNum_Cheque)

ExecuteCommandSQL cCONNECT, sSQl

txtBeneficiario.SetFocus

Exit Sub
errx:
    errores err.Number
End Sub


Private Sub txtTipo_Cambio_GotFocus()
    SelectionText txtTipo_Cambio
End Sub

Private Sub txtTipo_Cambio_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtTipo_Cambio_Otros.SetFocus
    End If
End Sub

Private Sub txtTipo_Cambio_Otros_GotFocus()
    SelectionText txtTipo_Cambio_Otros
End Sub

Private Sub txtTipo_Cambio_Otros_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtGlosa.SetFocus
    End If
End Sub

Private Sub txtCod_Transaccion_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If Trim(txtCod_Transaccion.Text) <> "" Then
            Call BUSCA_TIPO_PAGO(1, 1)
        Else
            txtDes_TipPago.Text = ""
            Call BUSCA_TIPO_PAGO(2, 1)
        End If
    End If
End Sub
Sub OrdenCompra(Codigo As String)
    strSQL = "Select Origen From Cn_AnexosContables Where Cod_TipAnEX='P' And Cod_Anxo = '" & Codigo & "'"
    If Trim(DevuelveCampo(strSQL, cCONNECT)) = "E" Then
        Label19.Visible = True
        Label20.Visible = True
        TxtSerOC.Visible = True
        TxtNumOC.Visible = True
    Else
        Label19.Visible = False
        Label20.Visible = False
        TxtSerOC.Visible = False
        TxtNumOC.Visible = False
    End If
End Sub
Sub BUSCA_TIPO_PAGO(Tipo As Integer, Ubic As Integer)
    sCod_TipDocCancelacion = ""
    sFlg_Cheque = ""
    
    Select Case Tipo
        Case 1:
                If Ubic = 1 Then
                    strSQL = "SELECT Descripcion FROM FI_Tipo_Transaccion WHERE Grupo_Transaccion = 'PAG' AND Cod_Transaccion = '" & txtCod_Transaccion.Text & "'"
                    txtDes_TipPago.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    SendKeys "{TAB}"
                End If
        Case 2:
                Dim oTipo As New frmBusqGeneral
                Dim Rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                If Ubic = 1 Then
                    oTipo.SQuery = "SELECT COD_TRANSACCION as Código, Descripcion as Descripción FROM FI_Tipo_Transaccion WHERE Grupo_Transaccion = 'PAG' AND Descripcion like '%" & Trim(txtDes_TipPago.Text) & "%'"
                Else
                End If
                oTipo.CARGAR_DATOS
                oTipo.Show 1
                If Codigo <> "" Then
                    If Ubic = 1 Then
                        txtCod_Transaccion.Text = Trim(Codigo)
                        txtDes_TipPago.Text = Trim(DESCRIPCION)
                        SendKeys "{TAB}"
                    Else
                    End If
                End If
                Set oTipo = Nothing
                Set Rs = Nothing
    End Select
    sCod_TipDocCancelacion = DevuelveCampo("SELECT Cod_TipDocCancelacion FROM FI_Tipo_Transaccion WHERE Cod_Transaccion = '" & txtCod_Transaccion.Text & "'", cCONNECT)
    sFlg_Cheque = DevuelveCampo("SELECT Flg_Cheque FROM FI_TIPDOC_CANCELACION WHERE COD_TIPDOCCANCELACION  = '" & sCod_TipDocCancelacion & "'", cCONNECT)
    Codigo = ""
    DESCRIPCION = ""
    If sCod_TipDocCancelacion = "AU" Then
        Me.fraTransferencia.Visible = True
    End If
End Sub


Sub BUSCA_BANCO_EXTERNO(Tipo As Integer, Ubic As Integer)
    Select Case Tipo
        Case 1:
                If Ubic = 1 Then
                    strSQL = "SELECT DES_Banco_Externo FROM TG_BANCO_EXTERNO WHERE Cod_Banco_Externo = '" & txtCod_Banco.Text & "'"
                    txtNom_Banco.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
                    txtCod_Transaccion.SetFocus
                Else
                End If
        Case 2:
                Dim oTipo As New frmBusqGeneral
                Dim Rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                If Ubic = 1 Then
                    oTipo.SQuery = "SELECT Cod_Banco as Código, Nom_Banco as Descripción  FROM TG_BANCO_EXTERNO WHERE Nom_Banco  like '%" & Trim(txtNom_Banco.Text) & "%' AND Flg_Banco_Letra <> '*'"
                Else
                End If
                oTipo.CARGAR_DATOS
                oTipo.Show 1
                If Codigo <> "" Then
                    If Ubic = 1 Then
                        txtCod_Banco.Text = Trim(Codigo)
                        txtNom_Banco.Text = Trim(DESCRIPCION)
                        
                        txtCod_Transaccion.SetFocus
                    Else
                    End If
                End If
                Set oTipo = Nothing
                Set Rs = Nothing
    End Select
End Sub


Public Sub MuestraVoucher()
On Error GoTo errx
Dim sSQl As String
Dim rsAsientos As ADODB.Recordset

If frmMovimBancPagoDirecto.GridEX1.RowCount = 0 Then Exit Sub

sSQl = "FI_Muestra_Data_Asientos $"
sSQl = VBsprintf(sSQl, frmMovimBancPagoDirecto.GridEX1.Value(frmMovimBancPagoDirecto.GridEX1.Columns("num_Transaccion").Index))

lstAsientos.Clear
Set rsAsientos = GetDataSet(cCONNECT, sSQl)
If Not rsAsientos Is Nothing Then
    If RTrim(rsAsientos!Cod_TipoDiario) <> "" Then
        lstAsientos.AddItem "Voucher Original" & Space(200) & "1"
    End If
    
    If RTrim(rsAsientos!Cod_tipoDiario_Diferido) <> "" Then
        lstAsientos.AddItem "Voucher Diferido" & Space(200) & "2"
    End If
    
    If RTrim(rsAsientos!Cod_tipoDiario_Extorno) <> "" Then
        lstAsientos.AddItem "Voucher Extorno" & Space(200) & "3"
    End If
    rsAsientos.Close
End If
Set rsAsientos = Nothing

If lstAsientos.ListCount = 1 Then
    lstAsientos.ListIndex = 0
    
    MuestraVoucher2
Else
    Me.fraAsiento.Visible = True
End If

Exit Sub
errx:
    errores err.Number
End Sub

Private Sub MuestraVoucher2()
On Error GoTo errx
Dim sSQl As String
Dim rsAsientos As ADODB.Recordset
    
    sSQl = "FI_Muestra_Data_Asientos $"
    sSQl = VBsprintf(sSQl, frmMovimBancPagoDirecto.GridEX1.Value(frmMovimBancPagoDirecto.GridEX1.Columns("num_Transaccion").Index))
    
    Set rsAsientos = GetDataSet(cCONNECT, sSQl)
    
    If lstAsientos.ListIndex <> -1 Then
        If Right(lstAsientos.List(lstAsientos.ListIndex), 1) = "1" Then
            sCod_TipoDiario = rsAsientos!Cod_TipoDiario
            sAno = rsAsientos!Ano_Contable
            sMes = rsAsientos!Mes_Contable
            lNum_Registro = rsAsientos!Num_Registro
        End If
        If Right(lstAsientos.List(lstAsientos.ListIndex), 1) = "2" Then
            sCod_TipoDiario = rsAsientos!Cod_tipoDiario_Diferido
            sAno = rsAsientos!Ano_contable_Diferido
            sMes = rsAsientos!Mes_Contable_Diferido
            lNum_Registro = rsAsientos!num_Registro_Diferido
        End If
        If Right(lstAsientos.List(lstAsientos.ListIndex), 1) = "3" Then
            sCod_TipoDiario = rsAsientos!Cod_tipoDiario_Extorno
            sAno = rsAsientos!Ano_contable_Extorno
            sMes = rsAsientos!Mes_Contable_Extorno
            lNum_Registro = rsAsientos!num_Registro_Extorno
        End If
        rsAsientos.Close
    Else
        sCod_TipoDiario = ""
        sAno = ""
        sMes = ""
        lNum_Registro = 0
    End If
    Set rsAsientos = Nothing
    
    Load frmShowVoucher
    frmShowVoucher.sCod_TipoDiario = sCod_TipoDiario
    frmShowVoucher.sAno = sAno
    frmShowVoucher.sMes = sMes
    
    frmShowVoucher.lNum_Registro = lNum_Registro
    frmShowVoucher.sTipoAsiento = Right(lstAsientos.List(lstAsientos.ListIndex), 1)
    frmShowVoucher.lNum_Transaccion = frmMovimBancPagoDirecto.GridEX1.Value(frmMovimBancPagoDirecto.GridEX1.Columns("num_Transaccion").Index)
    frmShowVoucher.dImporte = frmMovimBancPagoDirecto.GridEX1.Value(frmMovimBancPagoDirecto.GridEX1.Columns("Importe").Index)
    frmShowVoucher.sFlg_Status = frmMovimBancPagoDirecto.GridEX1.Value(frmMovimBancPagoDirecto.GridEX1.Columns("Stat_DocCancel").Index)
    frmShowVoucher.Buscar
    frmShowVoucher.Imprimir
    frmShowVoucher.Show vbModal
    Set frmShowVoucher = Nothing
    
    Me.fraAsiento.Visible = False
Exit Sub
errx:
    errores err.Number
End Sub

Private Sub txt_Importe_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        FunctButt1.SetFocus
    End If
End Sub

Private Sub txtConcepto_Cod_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cod_Concepto_Finanzas", "Des_Concepto_Finanzas", "Fi_Conceptos where Cod_Concepto_Finanzas in  (Select Cod_Concepto_Finanzas From  Fi_Tipo_Transaccion Where Cod_Transaccion = '" & strCod_Transaccion & "') or Flg_Seleccionable <> '' and ", txtConcepto_Cod, txtConcepto_Des, 1, Me)
End Sub

Private Sub cmdConcepto_Click()
    Load frmShowFI_Conceptos
    Set frmShowFI_Conceptos.oParent = Me
    frmShowFI_Conceptos.Show vbModal
    Set frmShowFI_Conceptos = Nothing
End Sub

Private Sub Procesar()
On Error GoTo errx
Dim sSQl As String
Dim iFila As Long
Dim i As Long
Dim vConfirma As Variant

If dnum_Autorizacion_Pago = 0 Then Exit Sub

vConfirma = MsgBox("Confirma Concepto / Importee ingresado ?", vbYesNo + vbQuestion, "CONFIRMACION")
If vConfirma = vbNo Then Exit Sub

sSQl = "FI_Modifica_ConceptoAjusta_Total_Movimientos '$' , '$' ,'$' "
sSQl = VBsprintf(sSQl, dnum_Autorizacion_Pago, txtConcepto_Cod, txt_Importe)
ExecuteCommandSQL cCONNECT, sSQl

Mensaje kMESSAGE_INF_PROCESS_SATISFACTO
Me.fraTotal.Visible = False

MuestraVoucher

Exit Sub
errx:
    errores err.Number
End Sub

Private Sub txtConcepto_Des_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cod_Concepto_Finanzas", "Des_Concepto_Finanzas", "Fi_Conceptos where Cod_Concepto_Finanzas in  (Select Cod_Concepto_Finanzas From  Fi_Tipo_Transaccion Where Cod_Transaccion = '" & strCod_Transaccion & "') or Flg_Seleccionable <> '' and ", txtConcepto_Cod, txtConcepto_Des, 2, Me)
End Sub

