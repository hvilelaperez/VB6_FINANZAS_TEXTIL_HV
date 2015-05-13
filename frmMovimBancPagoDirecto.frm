VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmMovimBancPagoDirecto 
   Caption         =   "Operaciones Generadas"
   ClientHeight    =   7680
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12780
   LinkTopic       =   "Form1"
   ScaleHeight     =   7680
   ScaleWidth      =   12780
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraTotal 
      Caption         =   "Ingrese el Importe Total Cargado"
      Height          =   1890
      Left            =   3615
      TabIndex        =   30
      Top             =   5250
      Visible         =   0   'False
      Width           =   6525
      Begin VB.TextBox txt_Importe 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1545
         TabIndex        =   34
         Text            =   "0"
         Top             =   765
         Width           =   1305
      End
      Begin VB.TextBox txtConcepto_Des 
         Height          =   285
         Left            =   2505
         TabIndex        =   33
         Top             =   420
         Width           =   3465
      End
      Begin VB.TextBox txtConcepto_Cod 
         Height          =   285
         Left            =   1545
         MaxLength       =   4
         TabIndex        =   32
         Top             =   420
         Width           =   825
      End
      Begin VB.CommandButton cmdConcepto 
         Caption         =   "..."
         Height          =   285
         Left            =   6030
         TabIndex        =   31
         Top             =   420
         Width           =   375
      End
      Begin FunctionsButtons.FunctButt FunctButt1X 
         Height          =   510
         Left            =   1935
         TabIndex        =   35
         Top             =   1215
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   "0~0~ACEPTAR~True~True~&Aceptar~0~0~1~~0~False~False~&Aceptar~~1~0~CANCELAR~True~True~&Cancelar~0~0~2~~0~False~False~&Cancelar~"
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label1 
         Caption         =   "Importe :"
         Height          =   255
         Left            =   105
         TabIndex        =   37
         Top             =   780
         Width           =   615
      End
      Begin VB.Label Label5 
         Caption         =   "Concepto  :"
         Height          =   255
         Left            =   105
         TabIndex        =   36
         Top             =   435
         Width           =   855
      End
   End
   Begin VB.CheckBox ChkSeleccionar 
      Alignment       =   1  'Right Justify
      Caption         =   "Marcar Todos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   45
      TabIndex        =   29
      Top             =   7065
      Value           =   1  'Checked
      Width           =   2310
   End
   Begin VB.Frame fraAsiento 
      Caption         =   "Seleccione Asiento"
      Height          =   2130
      Left            =   5190
      TabIndex        =   26
      Top             =   525
      Visible         =   0   'False
      Width           =   3915
      Begin VB.ListBox lstAsientos 
         Height          =   1035
         ItemData        =   "frmMovimBancPagoDirecto.frx":0000
         Left            =   150
         List            =   "frmMovimBancPagoDirecto.frx":0002
         TabIndex        =   27
         Top             =   285
         Width           =   3600
      End
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   510
         Left            =   720
         TabIndex        =   28
         Top             =   1425
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   "0~0~ACEPTAR~True~True~&Aceptar~0~0~1~~0~False~False~&Aceptar~~1~0~CANCELAR~True~True~&Cancelar~0~0~2~~0~False~False~&Cancelar~"
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
   End
   Begin VB.Frame fraAnulacion 
      Caption         =   "Anulación"
      Height          =   1635
      Left            =   5670
      TabIndex        =   22
      Top             =   630
      Visible         =   0   'False
      Width           =   2910
      Begin FunctionsButtons.FunctButt FunctButt4 
         Height          =   510
         Left            =   210
         TabIndex        =   23
         Top             =   825
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   "0~0~ACEPTAR~True~True~&Aceptar~0~0~1~~0~False~False~&Aceptar~~1~0~CANCELAR~True~True~&Cancelar~0~0~2~~0~False~False~&Cancelar~"
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin MSComCtl2.DTPicker dtpFec_Anulacion 
         Height          =   315
         Left            =   1245
         TabIndex        =   24
         Top             =   345
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         _Version        =   393216
         Format          =   58458113
         CurrentDate     =   37543
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha Anulación:"
         Height          =   375
         Left            =   270
         TabIndex        =   25
         Top             =   315
         Width           =   975
      End
   End
   Begin VB.Frame fraConciliacionBancaria 
      Caption         =   "Conciliación Bancaria"
      Height          =   2265
      Left            =   4942
      TabIndex        =   14
      Top             =   2310
      Visible         =   0   'False
      Width           =   4320
      Begin VB.TextBox txtTipo_Cambio_Otros 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2865
         TabIndex        =   16
         Text            =   "0"
         Top             =   1005
         Width           =   1185
      End
      Begin VB.TextBox txtTipo_Cambio 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2865
         TabIndex        =   15
         Text            =   "0"
         Top             =   630
         Width           =   1185
      End
      Begin MSComCtl2.DTPicker dtpFec_Conciliacion 
         Height          =   315
         Left            =   945
         TabIndex        =   17
         Top             =   285
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         _Version        =   393216
         Format          =   58458113
         CurrentDate     =   37543
      End
      Begin FunctionsButtons.FunctButt FuncConciliacion 
         Height          =   510
         Left            =   960
         TabIndex        =   18
         Top             =   1530
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   "0~0~ACEPTAR~True~True~&Aceptar~0~0~1~~0~False~False~&Aceptar~~1~0~CANCELAR~True~True~&Cancelar~0~0~2~~0~False~False~&Cancelar~"
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label10 
         Caption         =   "Fecha :"
         Height          =   255
         Left            =   195
         TabIndex        =   21
         Top             =   315
         Width           =   615
      End
      Begin VB.Label Label11 
         Caption         =   "Tipo de Cambio Otra Moneda a $"
         Height          =   225
         Left            =   180
         TabIndex        =   20
         Tag             =   "Anexo Type"
         Top             =   1065
         Width           =   2610
      End
      Begin VB.Label Label13 
         Caption         =   "Tipo de Cambio $ a S/.:"
         Height          =   225
         Left            =   180
         TabIndex        =   19
         Tag             =   "Anexo Type"
         Top             =   690
         Width           =   1800
      End
   End
   Begin VB.Frame fraConciliacionBancariaMult 
      BackColor       =   &H00C0FFC0&
      Caption         =   "Generación Voucher Múltiple"
      Height          =   2820
      Left            =   4800
      TabIndex        =   3
      Top             =   2370
      Visible         =   0   'False
      Width           =   4590
      Begin VB.TextBox txtTipo_CambioMult 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2865
         TabIndex        =   8
         Text            =   "0"
         Top             =   630
         Width           =   1185
      End
      Begin VB.TextBox txtTipo_Cambio_OtrosMult 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2865
         TabIndex        =   7
         Text            =   "0"
         Top             =   1005
         Width           =   1185
      End
      Begin VB.OptionButton optSIAgrupa 
         BackColor       =   &H00C0FFC0&
         Caption         =   "Agrupa Cuentas Banco"
         Height          =   285
         Left            =   105
         TabIndex        =   6
         Top             =   1395
         Value           =   -1  'True
         Width           =   2025
      End
      Begin VB.OptionButton optNOAgrupa 
         BackColor       =   &H00C0FFC0&
         Caption         =   "NO Agrupa Cuentas Banco"
         Height          =   285
         Left            =   2205
         TabIndex        =   5
         Top             =   1395
         Width           =   2235
      End
      Begin VB.CheckBox chkCertifReservados 
         BackColor       =   &H00C0FFC0&
         Caption         =   "Utilizar Certificados Reservados"
         Height          =   195
         Left            =   135
         TabIndex        =   4
         Top             =   1815
         Width           =   3210
      End
      Begin MSComCtl2.DTPicker dtpFec_ConciliacionMult 
         Height          =   315
         Left            =   945
         TabIndex        =   9
         Top             =   285
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         _Version        =   393216
         Format          =   58458113
         CurrentDate     =   37543
      End
      Begin FunctionsButtons.FunctButt FunctButtMult 
         Height          =   510
         Left            =   1065
         TabIndex        =   10
         Top             =   2175
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   "0~0~ACEPTAR~True~True~&Aceptar~0~0~1~~0~False~False~&Aceptar~~1~0~CANCELAR~True~True~&Cancelar~0~0~2~~0~False~False~&Cancelar~"
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label7 
         BackColor       =   &H00C0FFC0&
         Caption         =   "Tipo de Cambio $ a S/.:"
         Height          =   225
         Left            =   180
         TabIndex        =   13
         Tag             =   "Anexo Type"
         Top             =   690
         Width           =   1800
      End
      Begin VB.Label Label8 
         BackColor       =   &H00C0FFC0&
         Caption         =   "Tipo de Cambio Otra Moneda a $"
         Height          =   225
         Left            =   180
         TabIndex        =   12
         Tag             =   "Anexo Type"
         Top             =   1065
         Width           =   2610
      End
      Begin VB.Label Label14 
         BackColor       =   &H00C0FFC0&
         Caption         =   "Fecha :"
         Height          =   255
         Left            =   195
         TabIndex        =   11
         Top             =   315
         Width           =   615
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   15
      TabIndex        =   0
      Top             =   6270
      Width           =   12480
      _ExtentX        =   22013
      _ExtentY        =   1191
      Custom          =   $"frmMovimBancPagoDirecto.frx":0004
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   650
      ControlSeparator=   40
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6180
      Left            =   45
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   0
      Width           =   12645
      _ExtentX        =   22304
      _ExtentY        =   10901
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      HoldSortSettings=   -1  'True
      DefaultGroupMode=   1
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      RowHeaders      =   -1  'True
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmMovimBancPagoDirecto.frx":047C
      Column(2)       =   "frmMovimBancPagoDirecto.frx":0544
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmMovimBancPagoDirecto.frx":05E8
      FormatStyle(2)  =   "frmMovimBancPagoDirecto.frx":0720
      FormatStyle(3)  =   "frmMovimBancPagoDirecto.frx":07D0
      FormatStyle(4)  =   "frmMovimBancPagoDirecto.frx":0884
      FormatStyle(5)  =   "frmMovimBancPagoDirecto.frx":095C
      FormatStyle(6)  =   "frmMovimBancPagoDirecto.frx":0A14
      FormatStyle(7)  =   "frmMovimBancPagoDirecto.frx":0AF4
      FormatStyle(8)  =   "frmMovimBancPagoDirecto.frx":0BA0
      ImageCount      =   0
      PrinterProperties=   "frmMovimBancPagoDirecto.frx":0C50
   End
   Begin FunctionsButtons.FunctButt FunctButt5 
      Height          =   510
      Left            =   5475
      TabIndex        =   2
      Top             =   7020
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   900
      Custom          =   $"frmMovimBancPagoDirecto.frx":0E28
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmMovimBancPagoDirecto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim sOpcion As String
Dim iRowAnterior As Long
Dim iColAnterior As Long
Dim bClickColSelec As Boolean
Dim bCargaGRid As Boolean
Dim bPuedeAutorizar  As Boolean
Dim sTipoDocAutorizar As String
Dim strOpcion As String
Dim sFlg_ChequeDiversos As String
Public Codigo As String, DESCRIPCION As String, strCod_Anxo_Banco As String, strCod_Transaccion As String
Public TipoAdd As String
Public dnum_Autorizacion_Pago  As Double
Public dNum_Paquete_Detracciones As Double
Dim lvSW As Boolean
Dim sCod_TipoDiario As String, sAno As String, sMes As String, lNum_Registro As Long
Public oParent As Object

Private Sub dtpFec_Conciliacion_CallbackKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer, ByVal CallbackField As String, CallbackDate As Date)
    If KeyCode Then
        txtTipo_Cambio.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_Transaccion (" & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index) & ",'" & dtpFec_Conciliacion.Value & "')", cCONNECT)
        txtTipo_Cambio_Otros.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_Otros_Transaccion (" & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index) & ",'" & dtpFec_Conciliacion.Value & "','EUR')", cCONNECT)
    End If
End Sub

Private Sub dtpFec_Conciliacion_Change()
        txtTipo_Cambio.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_Transaccion (" & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index) & ",'" & dtpFec_Conciliacion.Value & "')", cCONNECT)
        txtTipo_Cambio_Otros.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_Otros_Transaccion (" & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index) & ",'" & dtpFec_Conciliacion.Value & "','EUR')", cCONNECT)
End Sub

Private Sub dtpFec_Conciliacion_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtTipo_Cambio.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_Transaccion (" & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index) & ",'" & dtpFec_Conciliacion.Value & "')", cCONNECT)
        txtTipo_Cambio_Otros.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_Otros_Transaccion (" & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index) & ",'" & dtpFec_Conciliacion.Value & "','EUR')", cCONNECT)
    End If
    
End Sub

Private Sub dtpFec_Conciliacion_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        txtTipo_Cambio.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_Transaccion (" & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index) & ",'" & dtpFec_Conciliacion.Value & "')", cCONNECT)
        txtTipo_Cambio_Otros.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_Otros_Transaccion (" & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index) & ",'" & dtpFec_Conciliacion.Value & "','EUR')", cCONNECT)
    End If

End Sub

Private Sub dtpFec_Conciliacionmult_CallbackKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer, ByVal CallbackField As String, CallbackDate As Date)
    If KeyCode Then
        txtTipo_CambioMult.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_Transaccion (" & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index) & ",'" & dtpFec_ConciliacionMult.Value & "')", cCONNECT)
        txtTipo_Cambio_OtrosMult.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_Otros_Transaccion (" & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index) & ",'" & dtpFec_ConciliacionMult.Value & "','EUR')", cCONNECT)
    End If
End Sub

Private Sub dtpFec_ConciliacionMult_Change()
        txtTipo_CambioMult.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_Transaccion (" & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index) & ",'" & dtpFec_ConciliacionMult.Value & "')", cCONNECT)
        txtTipo_Cambio_OtrosMult.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_Otros_Transaccion (" & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index) & ",'" & dtpFec_ConciliacionMult.Value & "','EUR')", cCONNECT)
End Sub

Private Sub dtpFec_ConciliacionMult_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtTipo_CambioMult.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_Transaccion (" & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index) & ",'" & dtpFec_ConciliacionMult.Value & "')", cCONNECT)
        txtTipo_Cambio_OtrosMult.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_Otros_Transaccion (" & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index) & ",'" & dtpFec_ConciliacionMult.Value & "','EUR')", cCONNECT)
    End If
    
End Sub

Private Sub Form_Load()

  lvSW = True
  dtpFec_Conciliacion.Value = Date
  dtpFec_Anulacion.Value = Date
  dtpFec_ConciliacionMult.Value = Date
  sOpcion = "1"
  
  FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name) & "/SALIR"
  FunctButt5.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)
  
  strOpcion = "C"
  
  iLanguage = CInt(GetSetting("Visuales", "Settings", "Language", "1"))

End Sub

Public Sub Buscar()

On Error GoTo dprDepurar

Dim ssql As String
Dim sTipo_Fecha As String
Dim iNum_Transaccion As Long

sTipo_Fecha = "M"
sOpcion = "6"

If GridEX1.RowCount > 0 And RTrim(GridEX1.Columns(1).Key) <> "" Then
    iNum_Transaccion = GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index)
End If

ssql = "Fi_Muestra_Mov_Bancarios '" & "" & "','" & "" & "','" & "" & "','" & "" & "','" & "" & "','" & "" & "','" & "" & "','" & sOpcion & "','" & sTipo_Fecha & "'," & 0 & ",'" & "" & "','" & "" & "','" & "" & "','" & "" & "','" & "" & "','" & dnum_Autorizacion_Pago & "','" & dNum_Paquete_Detracciones & "'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(ssql, cCONNECT)

GridEX1.Columns("Sec_Operacion").Width = 300
GridEX1.Columns("Sec_Operacion").Caption = "Sec"
GridEX1.Columns("Fec_Operacion").Width = 1230
GridEX1.Columns("Transaccion").Width = 2250
GridEX1.Columns("Importe").Width = 1080
GridEX1.Columns("Importe").Format = "###,###.00"
GridEX1.Columns("Banco_Destino").Width = 1500
GridEX1.Columns("Cuenta_Destino").Width = 2065
GridEX1.Columns("Anexo").Width = 2340
GridEX1.Columns("Nro_Cheque").Width = 1710
GridEX1.Columns("Nro_Carta").Width = 1185
GridEX1.Columns("Conciliado").Width = 870
GridEX1.Columns("Tip_DocCancel").Width = 1245
GridEX1.Columns("Stat_DocCancel").Width = 1305

GridEX1.Columns("Num_Transaccion").Visible = True
GridEX1.Columns("Cod_Transaccion").Visible = False
GridEX1.Columns("Cod_Banco").Visible = False
GridEX1.Columns("Fec_Carta").Visible = False
GridEX1.Columns("Destinatario").Visible = False
GridEX1.Columns("Parrafo1").Visible = False
GridEX1.Columns("Parrafo2").Visible = False
GridEX1.Columns("Parrafo3").Visible = False

GridEX1.Columns("SEL.").ColumnType = jgexCheckBox
GridEX1.Columns("SEL.").Visible = True
GridEX1.Columns("SEL.").EditType = jgexEditCheckBox
GridEX1.Columns("SEL.").Width = 500


If sOpcion <> 1 Then
    GridEX1.Columns("Nom_Banco_Origen").Visible = True
    GridEX1.Columns("Cuenta_Origen").Visible = True
    
    GridEX1.Columns("Nom_Banco_Origen").Width = 1500
    GridEX1.Columns("Cuenta_Origen").Width = 1606
    
Else
    GridEX1.Columns("Nom_Banco_Origen").Visible = False
    GridEX1.Columns("Cuenta_Origen").Visible = False

End If
GridEX1.ContinuousScroll = True


Call GridEX1.Find(GridEX1.Columns("Num_Transaccion").Index, jgexEqual, iNum_Transaccion)

Exit Sub

dprDepurar:

errores err.Number
  
End Sub

Private Sub Form_Unload(Cancel As Integer)
If Not oMDIParent Is Nothing Then oMDIParent.DropWindowList Me.Tag
End Sub

Private Sub FuncConciliacion_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            Conciliacion
        Case "CANCELAR"
            Me.fraConciliacionBancaria.Visible = False
    End Select
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo HandlerError

    Dim Msg As Variant
    
    Select Case ActionName
      
    Case "ADICIONAR"
      With frmRegMovSelTrans
        .strTransaccion = ""
        .Show 1
        strCod_Transaccion = .strTransaccion
        Select Case DevuelveCampo("Select Flg_Formulario From FI_Tipo_Transaccion Where Cod_Transaccion = '" & strCod_Transaccion & "'", cCONNECT)
        Case Is = "1"
          Carga_Form_Mov frmRegMovMantTrans
        Case Is = "2"
          Carga_Form_Mov frmRegMovMantFinan
        Case Is = "3"
          Carga_Form_Mov frmRegMovMantTransPago
        Case Is = "4"
          Carga_Form_Mov frmRegMovMantTransPagoOtro
        Case Is = "5"
          Carga_Form_Mov frmRegMovMantDiversos
        Case Is = "6"
          Carga_Form_Mov frmRegMovChequesDiversos
        End Select
      End With
      
    Case "DETALLE"
      If GridEX1.RowCount = 0 Then Exit Sub
      
      With frmRegMovDetalle
         If DevuelveCampo("select Flg_Planilla_Letra From FI_Tipo_Transaccion Where Cod_Transaccion = " & GridEX1.Value(GridEX1.Columns("Cod_Transaccion").Index), cCONNECT) = "N" Then .FunctButt1.ChangeProperty "VISIBLE", 3, "FALSE"
         
         If DevuelveCampo("select Flg_Modificable from Fi_Tipo_Transaccion Where Cod_Transaccion = '" & GridEX1.Value(GridEX1.Columns("Cod_Transaccion").Index) & "'", cCONNECT) = "N" Then
            .FunctButt1.ChangeProperty "VISIBLE", 0, "FALSE"
            .FunctButt1.ChangeProperty "VISIBLE", 1, "FALSE"
            .FunctButt1.ChangeProperty "VISIBLE", 2, "FALSE"
            .FunctButt1.ChangeProperty "VISIBLE", 3, "FALSE"
          End If
         
        .strSQL = "Fi_Muestra_Detalle_Mov_Bancarios " & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index)
        .intNum_Transaccion = GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index)
        .strCod_Transaccion = GridEX1.Value(GridEX1.Columns("Cod_Transaccion").Index)
        .sFlg_ChequeDiversos = GridEX1.Value(GridEX1.Columns("Flg_ChequeDiversos").Index)
        .Buscar
        .Show 1
        Buscar
        Call GridEX1.Find(GridEX1.Columns("Num_Transaccion").Index, jgexEqual, .intNum_Transaccion)
      End With
    Case "GENCARTA"
        If GridEX1.RowCount = 0 Then Exit Sub
        If GridEX1.Value(GridEX1.Columns("Cod_Transaccion").Index) <> "014" Then
          Carga_Carta frmGeneraCarta
        Else
          Carga_Carta frmGeneraCartaDocs
        End If
    Case "IMPRIMECARTA"
        If GridEX1.RowCount = 0 Then Exit Sub
        If Val(GridEX1.Value(GridEX1.Columns("num_carta").Index)) = 0 Then Exit Sub
        Call Imprime_Cartas
    Case "REVERSION"
        If GridEX1.RowCount = 0 Then Exit Sub
        Reversion
    Case "ANULACION"
        If GridEX1.RowCount = 0 Then Exit Sub
        Me.fraAnulacion.Visible = True
    Case "CONCILIACION"
        If GridEX1.RowCount = 0 Then Exit Sub
        If GridEX1.Value(GridEX1.Columns("Num_Transaccion_Conciliacion").Index) <> 0 Then
            Aviso "Transacción ha sido marcada como múltiple. Verificar", 1
            Exit Sub
        End If
        
        txtTipo_Cambio.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_Transaccion (" & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index) & ",'" & dtpFec_Conciliacion.Value & "')", cCONNECT)
        txtTipo_Cambio_Otros.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_Otros_Transaccion (" & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index) & ",'" & dtpFec_Conciliacion.Value & "','EUR')", cCONNECT)
        
        Me.fraConciliacionBancaria.Visible = True
    Case "REVCONCILIACION"
        If GridEX1.RowCount = 0 Then Exit Sub
        RevConciliacion
    Case "VOUCHER"
        If GridEX1.RowCount = 0 Then Exit Sub
        MuestraVoucher
    Case "CONCILMULTIPLE"
        If GridEX1.RowCount = 0 Then Exit Sub
        chkCertifReservados.Value = "0"
        
        If UCase(GridEX1.Value(GridEX1.Columns("SEL.").Index)) = 0 Then
            Aviso "Conciliación múltiple exige que transacción Principal se encuetre Marcada.Verificar", 1
            Exit Sub
        End If
        
        If UCase(GridEX1.Value(GridEX1.Columns("Flg_ConciliacionMultiple").Index)) = "S" Then
            txtTipo_CambioMult.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_Transaccion (" & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index) & ",'" & dtpFec_ConciliacionMult.Value & "')", cCONNECT)
            txtTipo_Cambio_OtrosMult.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_Otros_Transaccion (" & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index) & ",'" & dtpFec_ConciliacionMult.Value & "','EUR')", cCONNECT)
            Me.optSIAgrupa.Value = True
            Me.fraConciliacionBancariaMult.Visible = True
        End If
    Case "DESMARCARMULT"
        If GridEX1.RowCount = 0 Then Exit Sub
        If UCase(GridEX1.Value(GridEX1.Columns("Flg_ConciliacionMultiple").Index)) = "S" Then
            DesMarcarConciliacionMultiple
        End If
    Case "REEMPLAZACERTIF"
        If GridEX1.RowCount = 0 Then Exit Sub
        ReemplazaCertificadoRetencionIGV
    Case "TOTALLETRAS"
        Me.fraTotal.Visible = True
        txtConcepto_Cod.SetFocus
    Case "SALIR"
       Unload Me
       
    End Select
Exit Sub
Resume
HandlerError:
  errores err.Number
End Sub

Sub Carga_Form_Mov(frmMov As Form)
  Load frmMov
  With frmMov
    .StrOption = "I"
    .strCod_Transaccion = strCod_Transaccion
    .intNum_Transaccion = 0
    .Caption = "Adicion Movimiento " & DevuelveCampo("Select Descripcion From FI_Tipo_Transaccion Where Cod_Transaccion = '" & strCod_Transaccion & "'", cCONNECT)
    .txtFec_Operacion.Text = DevuelveCampo("Select Getdate()", cCONNECT)
    .txtTipo_Cambio = DevuelveCampo("Select dbo.SM_OBTIENE_TIPO_CAMBIO('" & .txtFec_Operacion.Text & "')", cCONNECT)
    .txtOtro_Tipo_Cambio = DevuelveCampo("Select dbo.SM_OBTIENE_TIPO_CAMBIO_EUROS('" & .txtFec_Operacion.Text & "')", cCONNECT)
    Set .oParent = Me
    .Show 1
    If .intNum_Transaccion <> 0 Then
      Buscar
      Call GridEX1.Find(GridEX1.Columns("Num_Transaccion").Index, jgexEqual, .intNum_Transaccion)
    End If
  End With
End Sub

Sub Carga_Form_Mov_Upd(frmMov As Form, strTipo As String)

Dim Rs As New ADODB.Recordset

Set Rs = CargarRecordSetDesconectado("Fi_Muestra_Mov_Bancario " & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index), cCONNECT)

  Load frmMov
  With frmMov
    .Caption = "Modifica Movimiento " & DevuelveCampo("Select Descripcion From FI_Tipo_Transaccion Where Cod_Transaccion = '" & strCod_Transaccion & "'", cCONNECT)
    .StrOption = "U"
    
    .txtBanco_Origen_Cod.Enabled = False
    .txtBanco_Origen_Des.Enabled = False
    .txtCuenta_Origen_Cod.Enabled = False
    .txtCuenta_Origen_Des.Enabled = False
    .txtFec_Operacion.Enabled = False
    .txtTipo_Cambio.Enabled = False
    .txtOtro_Tipo_Cambio.Enabled = False
    
    .strCod_Transaccion = Rs!Cod_Transaccion
    .intNum_Transaccion = Rs!Num_Transaccion
    .txtFec_Operacion.Text = Rs!Fec_Creacion
    .txtTipo_Cambio.Text = Rs!Tipo_Cambio
    .txtOtro_Tipo_Cambio.Text = Rs!Tipo_Cambio
    .txtBanco_Origen_Cod.Text = Rs!Cod_Banco
    .txtBanco_Origen_Des.Text = Rs!Banco_Origen
    .txtCuenta_Origen_Cod.Text = Rs!Sec_Cuenta_Banco
    .txtCuenta_Origen_Des.Text = Rs!Cuenta_Origen
    .txtObservacion.Text = Rs!Observaciones
    
    Select Case strTipo
    Case Is = 1
      .txtBanco_Destino_Cod.Text = Rs!Cod_Banco_Destino
      .txtBanco_Destino_Des.Text = Rs!Banco_Destino
      .txtCuenta_Destino_Cod.Text = Rs!Sec_Cuenta_Banco_Destino
      .txtCuenta_Destino_Des.Text = Rs!Cuenta_Destino
      .txt_Importe.Text = Rs!Importe
      
      .txtBanco_Destino_Cod.Enabled = False
      .txtBanco_Destino_Des.Enabled = False
      .txtCuenta_Destino_Cod.Enabled = False
      .txtCuenta_Destino_Des.Enabled = False
      .txt_Importe.Enabled = False
    Case Is = 3
      .txt_Importe.Text = Rs!Importe
      .txtCod_TipAne.Text = Rs!Cod_TipAnex
      .txtDes_TipAne.Text = Rs!Cliente
      .txtNum_Ruc.Text = Rs!Ruc
      .txtCuenta_Destino.Text = Rs!Nro_Cuenta_Pagador
      .txt_Importe.Text = Rs!Importe
      
      .txtCod_TipAne.Enabled = False
      .txtDes_TipAne.Enabled = False
      .txtNum_Ruc.Enabled = False
      .txtCuenta_Destino.Enabled = False
      .txt_Importe.Enabled = False
    Case Is = 4
      .txt_Importe.Text = Rs!Importe
      .txtCod_TipAne.Text = Rs!Cod_TipAnex
      .txtDes_TipAne.Text = Rs!Cliente
      .txtNum_Ruc.Text = Rs!Ruc
      .txt_Importe.Text = Rs!Importe
      .txtInter_Banco.Text = Rs!Nom_Banco_Intermediario
      .txtInter_Cuenta.Text = Rs!Nro_Cuenta_Intermediario
      .txtInter_Codigos.Text = Rs!Cod_Banco_Intermediario
      .txtPaga_Banco.Text = Rs!Nom_Banco_Pagador
      .txtPaga_Cuenta.Text = Rs!Nro_Cuenta_Pagador
      .txtPaga_Codigos.Text = Rs!Cod_Banco_Pagador
      
      .txtCod_TipAne.Enabled = False
      .txtDes_TipAne.Enabled = False
      .txtNum_Ruc.Enabled = False
      .txt_Importe.Enabled = False
    
    Case Is = 5
      .txtCod_TipAne.Text = Rs!Cod_TipAnex
      .txtDes_TipAne.Text = Rs!Cliente
      .txtNum_Ruc.Text = Rs!Ruc
      
      .txtCod_TipAne.Enabled = False
      .txtDes_TipAne.Enabled = False
      .txtNum_Ruc.Enabled = False
    Case Is = 6
      .txtCod_TipAne.Text = Rs!Cod_TipAnex
      .txtDes_TipAne.Text = Rs!Cliente
      .txtNum_Ruc.Text = Rs!Ruc
      .txtSec_Chequera.Text = Rs!Sec_Chequera
      .txtDes_Chequera.Text = Rs!Chequera
      
      .txtCod_TipAne.Enabled = False
      .txtDes_TipAne.Enabled = False
      .txtNum_Ruc.Enabled = False
      .txtSec_Chequera.Enabled = False
      .txtDes_Chequera.Enabled = False
    
    End Select
    Set .oParent = Me
    .Show 1
    If .intNum_Transaccion <> 0 Then
      Buscar
      Call GridEX1.Find(GridEX1.Columns("Num_Transaccion").Index, jgexEqual, .intNum_Transaccion)
    End If
  End With
End Sub

Sub Carga_Carta(frmMov As Form)

  If GridEX1.RowCount = 0 Then Exit Sub
  If Trim(GridEX1.Value(GridEX1.Columns("Nro_Carta").Index)) <> "" Then
    MsgBox "Esta Movimiento ya tiene generado una carta", vbInformation, "AVISO"
    Exit Sub
  End If
  Load frmMov
  With frmMov
    .intNum_Transaccion = GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index)
    .txtFec_Operacion.Text = GridEX1.Value(GridEX1.Columns("Fec_Operacion").Index)
    .txtDestinatario = DevuelveCampo("Select Contacto From Tg_Banco Where Cod_Banco = '" & GridEX1.Value(GridEX1.Columns("Cod_Banco").Index) & "'", cCONNECT)
    .Show 1
    Buscar
    Call GridEX1.Find(GridEX1.Columns("Num_Transaccion").Index, jgexEqual, .intNum_Transaccion)
  End With
  
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
  Buscar
End Sub

Private Sub FunctButt1X_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
                Procesar
        Case "CANCELAR"
            Me.fraTotal.Visible = False
        
    End Select
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            MuestraVoucher2
        Case "CANCELAR"
            Me.fraAsiento.Visible = False
    End Select
End Sub

Private Sub FunctButt4_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            Anulacion
        Case "CANCELAR"
            Me.fraAnulacion.Visible = False
    End Select
End Sub

Private Sub FunctButt5_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

On Error GoTo HandlerError

Dim Msg As Variant, intNum_Transaccion As Long


If GridEX1.RowCount = 0 Then Exit Sub

Select Case ActionName

Dim strTipo As String


  
Case "MODMOV"
  strTipo = DevuelveCampo("Select Flg_Formulario From FI_Tipo_Transaccion Where Cod_Transaccion = '" & GridEX1.Value(GridEX1.Columns("Cod_Transaccion").Index) & "'", cCONNECT)
  With frmRegMovSelTrans
    Select Case strTipo
    Case Is = "1"
      Carga_Form_Mov_Upd frmRegMovMantTrans, strTipo
    Case Is = "2"
      Carga_Form_Mov_Upd frmRegMovMantFinan, strTipo
    Case Is = "3"
      Carga_Form_Mov_Upd frmRegMovMantTransPago, strTipo
    Case Is = "4"
      Carga_Form_Mov_Upd frmRegMovMantTransPagoOtro, strTipo
    Case Is = "5"
      Carga_Form_Mov_Upd frmRegMovMantDiversos, strTipo
    Case Is = "6"
      Carga_Form_Mov_Upd frmRegMovChequesDiversos, strTipo
    End Select
  End With
  
Case "MODCARTA"
  If Val(GridEX1.Value(GridEX1.Columns("num_carta").Index)) = 0 Then Exit Sub
  If GridEX1.Value(GridEX1.Columns("Cod_Transaccion").Index) <> "014" And GridEX1.Value(GridEX1.Columns("Nro_Carta").Index) <> "" Then
    Load frmGeneraCarta
    With frmGeneraCarta
      .intNum_Transaccion = GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index)
      .txtFec_Operacion.Text = GridEX1.Value(GridEX1.Columns("Fec_Carta").Index)
      .txtDestinatario = GridEX1.Value(GridEX1.Columns("Destinatario").Index)
      .txtObservacion = GridEX1.Value(GridEX1.Columns("Parrafo1").Index)
      .txtObservacion1 = GridEX1.Value(GridEX1.Columns("Parrafo2").Index)
      .txtObservacion2 = GridEX1.Value(GridEX1.Columns("Parrafo3").Index)
      .Show 1
      Buscar
      Call GridEX1.Find(GridEX1.Columns("Num_Transaccion").Index, jgexEqual, .intNum_Transaccion)
    End With
  End If
Case "ANULACARTA"
  If Val(GridEX1.Value(GridEX1.Columns("num_carta").Index)) = 0 Then Exit Sub
  If MsgBox("Esta Seguro de Anular la Carta de este Movimiento", vbYesNo, "IMPORTANTE") = vbYes Then
     ExecuteCommandSQL cCONNECT, "Fi_Anula_Carta_Movimiento " & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index)
     intNum_Transaccion = GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index)
     Buscar
     Call GridEX1.Find(GridEX1.Columns("Num_Transaccion").Index, jgexEqual, intNum_Transaccion)
  End If
End Select

Exit Sub

Resume

HandlerError:
  errores err.Number
End Sub


Private Sub FunctButtMult_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            ConciliacionMultiple
        Case "CANCELAR"
            Me.fraConciliacionBancariaMult.Visible = False
    End Select
End Sub

Private Sub GridEX1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
    If GridEX1.Columns("Sel.").Index <> ColIndex Then
        Cancel = True
    Else
        If UCase(GridEX1.Value(GridEX1.Columns("Flg_TipoCambio_Negociado").Index)) = "S" Then
             Cancel = True
        Else
            Cancel = False
        End If
    End If
End Sub

Private Sub OptAMN_Click()
    sOpcion = "4"
End Sub

Private Sub optBanco_Click()
    sOpcion = "1"
End Sub

Private Sub optNum_Transaccion_Click()
    sOpcion = "2"
End Sub

Private Sub optTipo_Transaccion_Click()
    sOpcion = "3"
End Sub

Private Sub Reversion()
On Error GoTo errx
Dim ssql As String
Dim vConfirma As Variant

vConfirma = MsgBox("Confirma REVERSION DE MOVIMIENTO BANCARIO SELECCIONADO ?", vbYesNo + vbQuestion, "REVERSION")
If vConfirma = vbNo Then Exit Sub

ssql = "FI_Revierte_Movimiento_Bancario1 '$' ,'$' ,'$'"
ssql = VBsprintf(ssql, GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index), vusu, ComputerName())
ExecuteCommandSQL cCONNECT, ssql
Mensaje kMESSAGE_INF_PROCESS_SATISFACTO
Buscar
Exit Sub
errx:
    errores err.Number
End Sub

Private Sub Anulacion()
On Error GoTo errx
Dim ssql As String
Dim vConfirma  As Variant

vConfirma = MsgBox("Confirma ANULACION DE MOVIMIENTO BANCARIO SELECCIONADO ?", vbYesNo + vbQuestion, "REVERSION")
If vConfirma = vbNo Then Exit Sub

ssql = "FI_Anula_Movimiento_Bancario1 '$' , '$' ,'$' ,'$'"
ssql = VBsprintf(ssql, GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index), dtpFec_Anulacion.Value, vusu, ComputerName())
ExecuteCommandSQL cCONNECT, ssql
Mensaje kMESSAGE_INF_PROCESS_SATISFACTO
Me.fraAnulacion.Visible = False
Buscar
Exit Sub
errx:
    errores err.Number
End Sub

Private Sub Conciliacion()
On Error GoTo errx
Dim ssql As String
Dim iFila As Long
Dim i As Long
Dim vConfirma As Variant

If GridEX1.RowCount = 0 Then Exit Sub

iFila = GridEX1.Row

If UCase(GridEX1.Value(GridEX1.Columns("Flg_TipoCambio_Negociado").Index)) = "S" Then
    vConfirma = MsgBox("Confirma Conciliación Bancaria de este Movimiento Bancario ?", vbYesNo + vbQuestion, "CONFIRMACION")
    If vConfirma = vbNo Then Exit Sub
    
    ssql = "FI_Conciliacion_Movimientos1 '$' , '$' ,'$' ,'$'"
    ssql = VBsprintf(ssql, GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index), dtpFec_Conciliacion.Value, txtTipo_Cambio.Text, txtTipo_Cambio_Otros.Text)
    ExecuteCommandSQL cCONNECT, ssql
    
Else
    vConfirma = MsgBox("Confirma Conciliación Bancaria MULTIPLE (Todos los movimientos marcados)?", vbYesNo + vbQuestion, "CONFIRMACION")
    If vConfirma = vbNo Then Exit Sub

    GridEX1.Row = 1
    For i = 1 To Me.GridEX1.RowCount
        If GridEX1.Value(GridEX1.Columns("SEL.").Index) <> 0 Then
            ssql = "FI_Conciliacion_Movimientos1 '$' , '$' ,'$' ,'$'"
            ssql = VBsprintf(ssql, GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index), dtpFec_Conciliacion.Value, txtTipo_Cambio.Text, txtTipo_Cambio_Otros.Text)
            ExecuteCommandSQL cCONNECT, ssql
        End If
        GridEX1.MoveNext
    Next
End If
Call Buscar
GridEX1.Row = iFila

Mensaje kMESSAGE_INF_PROCESS_SATISFACTO
Me.fraConciliacionBancaria.Visible = False
Buscar
Exit Sub
errx:
    errores err.Number
End Sub

Private Sub RevConciliacion()
On Error GoTo errx
Dim ssql As String

ssql = "FI_Revierte_Conciliacion_Movimientos1 '$' "
ssql = VBsprintf(ssql, GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index))
ExecuteCommandSQL cCONNECT, ssql
Mensaje kMESSAGE_INF_PROCESS_SATISFACTO

Buscar
Exit Sub

errx:
    errores err.Number
End Sub

Private Sub MuestraVoucher()
On Error GoTo errx
Dim ssql As String
Dim rsAsientos As ADODB.Recordset

ssql = "FI_Muestra_Data_Asientos $"
ssql = VBsprintf(ssql, GridEX1.Value(GridEX1.Columns("num_Transaccion").Index))

lstAsientos.Clear
Set rsAsientos = GetDataSet(cCONNECT, ssql)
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
Dim ssql As String
Dim rsAsientos As ADODB.Recordset


ssql = "FI_Muestra_Data_Asientos $"
ssql = VBsprintf(ssql, GridEX1.Value(GridEX1.Columns("num_Transaccion").Index))

Set rsAsientos = GetDataSet(cCONNECT, ssql)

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
    frmShowVoucher.lNum_Transaccion = GridEX1.Value(GridEX1.Columns("num_Transaccion").Index)
    frmShowVoucher.dImporte = GridEX1.Value(GridEX1.Columns("Importe").Index)
    frmShowVoucher.sFlg_Status = GridEX1.Value(GridEX1.Columns("Stat_DocCancel").Index)
    frmShowVoucher.Buscar
    frmShowVoucher.Show vbModal
    Set frmShowVoucher = Nothing
    
    Me.fraAsiento.Visible = False


Exit Sub
errx:
    errores err.Number

End Sub

Private Sub Imprime_Cartas()
On Error GoTo Errox
Dim ssql As String
Dim oo As Object
Dim Ruta As String

    
    If GridEX1.Value(GridEX1.Columns("Cod_Transaccion").Index) = "014" Then
        ssql = "Fi_Muestra_Info_Carta_Letras " & Val(GridEX1.Value(GridEX1.Columns("num_carta").Index))
    Else
        ssql = "Fi_Muestra_Info_Carta " & Val(GridEX1.Value(GridEX1.Columns("num_carta").Index))
    End If

    Ruta = vRuta & "\RptCartas.xlt"
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    
    oo.Run "Reporte", Val(GridEX1.Value(GridEX1.Columns("num_carta").Index)), ssql, cCONNECT
    Set oo = Nothing
    
    Exit Sub
Errox:
    errores err.Number
    GridEX1.Redraw = True
End Sub

Private Sub ChkSeleccionar_Click()
GridEX1.Row = 1
Dim i As Long

For i = 1 To GridEX1.RowCount
   If UCase(GridEX1.Value(GridEX1.Columns("Flg_TipoCambio_Negociado").Index)) = "S" Then
        GridEX1.Value(GridEX1.Columns("Sel.").Index) = "0"
   Else
        If ChkSeleccionar.Value Then
            GridEX1.Value(GridEX1.Columns("Sel.").Index) = "1"
        Else
            GridEX1.Value(GridEX1.Columns("Sel.").Index) = "0"
        End If
   End If
   GridEX1.MoveNext
Next
GridEX1.Row = 1
End Sub

Private Sub ConciliacionMultiple()
On Error GoTo errx
Dim ssql As String
Dim iFila As Long
Dim i As Long
Dim vConfirma As Variant
Dim lTransaccionPrincipal  As Long
Dim sFlg_Agrupado As String
Dim sUsarCertificadoReservados As String

If optSIAgrupa Then
    sFlg_Agrupado = "S"
Else
    sFlg_Agrupado = "N"
End If
If GridEX1.RowCount = 0 Then Exit Sub

If chkCertifReservados.Value = "1" Then
 sUsarCertificadoReservados = "S"
Else
 sUsarCertificadoReservados = "N"
End If

iFila = GridEX1.Row

If UCase(GridEX1.Value(GridEX1.Columns("Flg_TipoCambio_Negociado").Index)) = "S" Then
    Aviso "Transacción no permitida para este tipo de movimiento. Verificar ", 1
    Exit Sub
Else
    vConfirma = MsgBox("Confirma Conciliación Bancaria MULTIPLE (Todos los movimientos marcados)?", vbYesNo + vbQuestion, "CONFIRMACION")
    If vConfirma = vbNo Then Exit Sub
    lTransaccionPrincipal = GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index)
    
    GridEX1.Row = 1
    For i = 1 To Me.GridEX1.RowCount
        If GridEX1.Value(GridEX1.Columns("SEL.").Index) <> 0 Then
            ssql = "FI_MarcaTransacConciliacionMultiple  $,$"
            ssql = VBsprintf(ssql, GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index), lTransaccionPrincipal)
            ExecuteCommandSQL cCONNECT, ssql
        End If
        GridEX1.MoveNext
    Next
    ssql = "FI_Conciliacion_Movimientos2  $,'$',$,$ ,'$', '$'"
    ssql = VBsprintf(ssql, lTransaccionPrincipal, dtpFec_ConciliacionMult.Value, txtTipo_CambioMult.Text, txtTipo_Cambio_OtrosMult.Text, sFlg_Agrupado, sUsarCertificadoReservados)
    
    ExecuteCommandSQL cCONNECT, ssql
    
End If
Call Buscar
GridEX1.Row = iFila

Mensaje kMESSAGE_INF_PROCESS_SATISFACTO
Me.fraConciliacionBancariaMult.Visible = False
Buscar
Exit Sub
errx:
    errores err.Number
End Sub


Private Sub DesMarcarConciliacionMultiple()
On Error GoTo errx
Dim ssql As String

ssql = "FI_DesMarcaTransacConciliacionMultiple '$' "
ssql = VBsprintf(ssql, GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index))
ExecuteCommandSQL cCONNECT, ssql
Mensaje kMESSAGE_INF_PROCESS_SATISFACTO
Buscar
Exit Sub
errx:
    errores err.Number
End Sub

Private Sub ReemplazaCertificadoRetencionIGV()
On Error GoTo errx
Dim ssql As String
Dim vConfirma As Variant

vConfirma = MsgBox("Confirma ANULACION Y REEEMPLAZO DE LOS CERTIFICADOS DE RETENCION IGV DE ESTA TRANSACCION BANCARIA?", vbYesNo + vbQuestion, "CONFIRMACION")
If vConfirma = vbNo Then Exit Sub

vConfirma = MsgBox("ESTE PROCESO ES IRREVERSIBLE, Confirma CAMBIO DE TODOS LOS CERTIFICADOS INVOLUCRADOS ?", vbYesNo + vbQuestion, "CONFIRMACION")
If vConfirma = vbNo Then Exit Sub

ssql = "FI_Reemplaza_Certificados_Retencion '$' ,'$'"
ssql = VBsprintf(ssql, GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index), vusu)
ExecuteCommandSQL cCONNECT, ssql
Mensaje kMESSAGE_INF_PROCESS_SATISFACTO
Buscar

Exit Sub
errx:
    errores err.Number
End Sub


Private Sub txt_Importe_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        FunctButt1X.SetFocus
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
Dim ssql As String
Dim iFila As Long
Dim i As Long
Dim vConfirma As Variant

If dnum_Autorizacion_Pago = 0 Then Exit Sub

vConfirma = MsgBox("Confirma Concepto / Importee ingresado ?", vbYesNo + vbQuestion, "CONFIRMACION")
If vConfirma = vbNo Then Exit Sub

ssql = "FI_Modifica_ConceptoAjusta_Total_Movimientos '$' , '$' ,'$' "
ssql = VBsprintf(ssql, dnum_Autorizacion_Pago, txtConcepto_Cod, txt_Importe)
ExecuteCommandSQL cCONNECT, ssql

Call Buscar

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
