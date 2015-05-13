VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmShowSaldos_Contables 
   Caption         =   "Consulta Saldos Contables"
   ClientHeight    =   8115
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10905
   LinkTopic       =   "Form1"
   ScaleHeight     =   8115
   ScaleWidth      =   10905
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraSaldosIniciales 
      BackColor       =   &H00FFFFC0&
      Caption         =   "Apretura Anual"
      Height          =   1875
      Left            =   3772
      TabIndex        =   11
      Top             =   5250
      Visible         =   0   'False
      Width           =   3360
      Begin VB.TextBox txtSaldoInicial 
         Alignment       =   1  'Right Justify
         Height          =   405
         Left            =   1350
         TabIndex        =   12
         Text            =   "0"
         Top             =   555
         Width           =   1440
      End
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   480
         Left            =   660
         TabIndex        =   13
         Top             =   1155
         Width           =   2085
         _ExtentX        =   3678
         _ExtentY        =   847
         Custom          =   "0~0~ACEPTAR~True~True~&Aceptar~0~0~~~0~True~False~&Aceptar~~1~0~CANCELAR~True~True~&Cancelar~1~0~3~~0~False~False~&Cancelar~"
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1000
         ControlHeigth   =   450
         ControlSeparator=   40
      End
      Begin VB.Label Label1 
         BackColor       =   &H00FFFFC0&
         Caption         =   "Saldo Inicial"
         Height          =   255
         Left            =   165
         TabIndex        =   14
         Top             =   615
         Width           =   975
      End
   End
   Begin VB.Frame FraBuscar 
      Caption         =   "Argumentos de Busqueda"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1590
      Left            =   45
      TabIndex        =   7
      Top             =   45
      Width           =   10800
      Begin VB.TextBox txtImp_Soles 
         Alignment       =   1  'Right Justify
         ForeColor       =   &H00FF0000&
         Height          =   285
         Left            =   3510
         TabIndex        =   18
         Text            =   "0"
         Top             =   1095
         Width           =   1440
      End
      Begin VB.TextBox txtImp_Dolares 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000C000&
         Height          =   285
         Left            =   6090
         TabIndex        =   17
         Text            =   "0"
         Top             =   1095
         Width           =   1440
      End
      Begin VB.TextBox txtImp_Euros 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   8715
         TabIndex        =   16
         Text            =   "0"
         Top             =   1095
         Width           =   1440
      End
      Begin VB.TextBox txtCuenta_Cod 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   960
         MaxLength       =   11
         TabIndex        =   2
         Top             =   720
         Width           =   720
      End
      Begin VB.TextBox txtCuenta_Des 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1800
         MaxLength       =   30
         TabIndex        =   3
         Top             =   720
         Width           =   5970
      End
      Begin VB.TextBox txtBanco_Cod 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   960
         MaxLength       =   11
         TabIndex        =   0
         Top             =   360
         Width           =   720
      End
      Begin VB.TextBox txtBanco_Des 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1800
         MaxLength       =   30
         TabIndex        =   1
         Top             =   360
         Width           =   5970
      End
      Begin MSComCtl2.DTPicker txtFec_Fin 
         Height          =   315
         Left            =   960
         TabIndex        =   6
         Top             =   1095
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         _Version        =   393216
         Format          =   62259201
         CurrentDate     =   37543
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   7935
         TabIndex        =   4
         Top             =   360
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   900
         Custom          =   "0~0~BUSCAR~True~True~&Buscar~0~0~1~~0~False~False~&Buscar~"
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label3 
         Caption         =   "Total Soles"
         Height          =   195
         Left            =   2670
         TabIndex        =   21
         Top             =   1170
         Width           =   855
      End
      Begin VB.Label Label5 
         Caption         =   "Total Dólares"
         Height          =   195
         Left            =   5100
         TabIndex        =   20
         Top             =   1170
         Width           =   1065
      End
      Begin VB.Label Label7 
         Caption         =   "Total Euros"
         Height          =   195
         Left            =   7845
         TabIndex        =   19
         Top             =   1155
         Width           =   1065
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta :"
         Height          =   195
         Left            =   240
         TabIndex        =   10
         Top             =   735
         Width           =   600
      End
      Begin VB.Label Label4 
         Caption         =   "Banco:"
         Height          =   255
         Left            =   240
         TabIndex        =   9
         Top             =   375
         Width           =   495
      End
      Begin VB.Label Label2 
         Caption         =   "Hasta :"
         Height          =   255
         Left            =   240
         TabIndex        =   8
         Top             =   1125
         Width           =   615
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5415
      Left            =   30
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   1665
      Width           =   10800
      _ExtentX        =   19050
      _ExtentY        =   9551
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      HoldSortSettings=   -1  'True
      DefaultGroupMode=   1
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmShowSaldos_Contables.frx":0000
      Column(2)       =   "frmShowSaldos_Contables.frx":00C8
      FormatStylesCount=   9
      FormatStyle(1)  =   "frmShowSaldos_Contables.frx":016C
      FormatStyle(2)  =   "frmShowSaldos_Contables.frx":02A4
      FormatStyle(3)  =   "frmShowSaldos_Contables.frx":0354
      FormatStyle(4)  =   "frmShowSaldos_Contables.frx":0408
      FormatStyle(5)  =   "frmShowSaldos_Contables.frx":04E0
      FormatStyle(6)  =   "frmShowSaldos_Contables.frx":0598
      FormatStyle(7)  =   "frmShowSaldos_Contables.frx":0678
      FormatStyle(8)  =   "frmShowSaldos_Contables.frx":0704
      FormatStyle(9)  =   "frmShowSaldos_Contables.frx":07B4
      ImageCount      =   0
      PrinterProperties=   "frmShowSaldos_Contables.frx":0844
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   1230
      TabIndex        =   15
      Top             =   7305
      Width           =   7440
      _ExtentX        =   13123
      _ExtentY        =   1191
      Custom          =   $"frmShowSaldos_Contables.frx":0A1C
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   650
      ControlSeparator=   40
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   285
      Top             =   7395
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmShowSaldos_Contables"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim iRowAnterior As Long
Dim iColAnterior As Long
Dim bClickColSelec As Boolean
Dim bCargaGRid As Boolean
Dim bPuedeAutorizar  As Boolean
Dim sTipoDocAutorizar As String
Dim strOpcion As String
Public Codigo As String, Descripcion As String, strCod_Anxo_Banco As String, strCod_Transaccion As String
Dim lvSW As Boolean
Dim sCod_TipoDiario As String, sAno As String, sMes As String, lNum_Registro As Long

Private Sub Form_Load()

  lvSW = True
  txtFec_Fin.Value = Date
  
'  FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name) & "/SALIR/BUSCAR"
  FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name) & "/SALIR"
  strOpcion = "C"
  
  iLanguage = CInt(GetSetting("Visuales", "Settings", "Language", "1"))

End Sub

Sub Buscar()

On Error GoTo dprDepurar

Dim sSQL As String

txtImp_Euros.Text = 0
txtImp_Dolares.Text = 0
txtImp_Soles.Text = 0


sSQL = "FI_Muestra_Saldos_Contables_a_Fecha_Especifica  '" & txtBanco_Cod & "','" & txtCuenta_Cod & "','" & txtFec_Fin & "'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)

SeteaGrid1

GridEX1.ContinuousScroll = True

Exit Sub

dprDepurar:

errores err.Number
  
End Sub

Private Sub Form_Unload(Cancel As Integer)
If Not oMDIParent Is Nothing Then oMDIParent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo HandlerError

Select Case ActionName
    Case "FLUJOMENSUAL"
        If GridEX1.RowCount = 0 Then Exit Sub
        Load frmShowFlujoMensual
        frmShowFlujoMensual.sTipo = "CONTABLE"
        frmShowFlujoMensual.sCod_Banco = GridEX1.Value(GridEX1.Columns("COD_BANCO").Index)
        frmShowFlujoMensual.sSec_Cuenta_BAnco = GridEX1.Value(GridEX1.Columns("SEC_CUENTA_BANCO").Index)
        frmShowFlujoMensual.dtpFecha.Value = "01/" & StrZero(Month(txtFec_Fin.Value), 2) & "/" & Year(txtFec_Fin.Value)
        frmShowFlujoMensual.sCod_Moneda = GridEX1.Value(GridEX1.Columns("COD_MONEDA").Index)
        frmShowFlujoMensual.Buscar
        frmShowFlujoMensual.Show vbModal
        Set frmShowFlujoMensual = Nothing
    Case "FLUJOANUAL"
        If GridEX1.RowCount = 0 Then Exit Sub
        Load frmShowFlujoAnual
        frmShowFlujoAnual.sTipo = "CONTABLE"
        frmShowFlujoAnual.sCod_Banco = GridEX1.Value(GridEX1.Columns("COD_BANCO").Index)
        frmShowFlujoAnual.sSec_Cuenta_BAnco = GridEX1.Value(GridEX1.Columns("SEC_CUENTA_BANCO").Index)
        frmShowFlujoAnual.sCod_Moneda = GridEX1.Value(GridEX1.Columns("COD_MONEDA").Index)
        frmShowFlujoAnual.Buscar
        frmShowFlujoAnual.Show vbModal
        Set frmShowFlujoAnual = Nothing
    Case "SALDOSRANGOFECHAS"
        If GridEX1.RowCount = 0 Then Exit Sub
        Load frmShowSaldosRangoFecha
        frmShowSaldosRangoFecha.sTipo = "CONTABLE"
        frmShowSaldosRangoFecha.sCod_Banco = GridEX1.Value(GridEX1.Columns("COD_BANCO").Index)
        frmShowSaldosRangoFecha.sSec_Cuenta_BAnco = GridEX1.Value(GridEX1.Columns("SEC_CUENTA_BANCO").Index)
        frmShowSaldosRangoFecha.sCod_CtaCont = GridEX1.Value(GridEX1.Columns("COD_CTACONT").Index)
        frmShowSaldosRangoFecha.sCod_Moneda = GridEX1.Value(GridEX1.Columns("COD_MONEDA").Index)
        frmShowSaldosRangoFecha.Buscar
        frmShowSaldosRangoFecha.Show vbModal
        Set frmShowSaldosRangoFecha = Nothing
    Case "IMPRIMIR"
        If GridEX1.RowCount = 0 Then Exit Sub
        ImprimirSaldos
    Case "SALDOSINICIALES"
        CargaDatos
    Case "SALIR"
        Unload Me
End Select

Exit Sub
Resume
HandlerError:
  errores err.Number
End Sub


Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Buscar
End Sub


Private Sub GridEX1_RowFormat(RowBuffer As GridEX20.JSRowData)
If GridEX1.Columns.Count > 2 Then
    If RowBuffer.Value(GridEX1.Columns("COD_MONEDA").Index) = "USD" Then ' And RowBuffer.Value(GridEX1.Columns("Saldo_Final").Index) >= 0 Then
        RowBuffer.CellStyle(GridEX1.Columns("COD_MONEDA").Index) = "DOLARES"
        RowBuffer.CellStyle(GridEX1.Columns("SALDO_INICIAL").Index) = "DOLARES"
        RowBuffer.CellStyle(GridEX1.Columns("MOVIM_DEBE").Index) = "DOLARES"
        RowBuffer.CellStyle(GridEX1.Columns("MOVIM_HABER").Index) = "DOLARES"
        RowBuffer.CellStyle(GridEX1.Columns("SALDO_FINAL").Index) = "DOLARES"
    End If
    If RowBuffer.Value(GridEX1.Columns("COD_MONEDA").Index) = "SOL" Then ' And RowBuffer.Value(GridEX1.Columns("Saldo_Final").Index) >= 0 Then
        RowBuffer.CellStyle(GridEX1.Columns("COD_MONEDA").Index) = "SOLES"
        RowBuffer.CellStyle(GridEX1.Columns("SALDO_INICIAL").Index) = "SOLES"
        RowBuffer.CellStyle(GridEX1.Columns("MOVIM_DEBE").Index) = "SOLES"
        RowBuffer.CellStyle(GridEX1.Columns("MOVIM_HABER").Index) = "SOLES"
        RowBuffer.CellStyle(GridEX1.Columns("SALDO_FINAL").Index) = "SOLES"

    End If
    
    If RowBuffer.Value(GridEX1.Columns("Saldo_Final").Index) < 0 Then
        RowBuffer.CellStyle(GridEX1.Columns("SALDO_FINAL").Index) = "NEGATIVO"
    End If
End If
End Sub


Private Sub txtBanco_Cod_KeyPress(KeyAscii As Integer)
  GridEX1.ClearFields
  If KeyAscii = 13 Then
    Call Busca_Opcion("Cod_Banco", "Nom_Banco", " TG_Banco Where Flg_Operativo = '*' and ", txtBanco_Cod, txtBanco_Des, 1, Me)
    txtCuenta_Cod = ""
    txtCuenta_Des = ""
  End If
End Sub

Private Sub txtBanco_Des_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
      Call Busca_Opcion("Cod_Banco", "Nom_Banco", " TG_Banco Where Flg_Operativo = '*' and ", txtBanco_Cod, txtBanco_Des, 2, Me)
  txtCuenta_Cod = ""
  txtCuenta_Des = ""
End If
End Sub

Private Sub txtCuenta_Cod_KeyPress(KeyAscii As Integer)
  GridEX1.ClearFields
  If KeyAscii = 13 Then
    txtCuenta_Cod = Format(txtCuenta_Cod, "000")
    Call Busca_Opcion("Sec_Cuenta_Banco", "Cod_Moneda + ' ' + cod_cuenta", "Tg_Bancos_Cuentas where Cod_Banco ='" & txtBanco_Cod & "' and ", txtCuenta_Cod, txtCuenta_Des, 1, Me)
  End If
End Sub

Private Sub txtCuenta_Cod_LostFocus()
  txtCuenta_Cod = Format(txtCuenta_Cod, "000")
End Sub

Private Sub txtCuenta_Des_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Sec_Cuenta_Banco", "cod_cuenta", "Tg_Bancos_Cuentas where Cod_Banco ='" & txtBanco_Cod & "' and ", txtCuenta_Cod, txtCuenta_Des, 2, Me)
End Sub



Private Sub SeteaGrid1()
GridEX1.Columns("Cod_Banco").Width = 315
GridEX1.Columns("Nom_Banco").Width = 1500
GridEX1.Columns("Sec_Cuenta_Banco").Width = 450
GridEX1.Columns("Cod_Cuenta").Width = 2505
GridEX1.Columns("Cod_Moneda").Width = 495
GridEX1.Columns("Saldo_inicial").Width = 1200
GridEX1.Columns("movim_debe").Width = 1200
GridEX1.Columns("movim_haber").Width = 1230
GridEX1.Columns("saldo_final").Width = 1215
GridEX1.Columns("Cod_Banco").Caption = "Cod_Banco"
GridEX1.Columns("Nom_Banco").Caption = "Nom_Banco"
GridEX1.Columns("Sec_Cuenta_Banco").Caption = "Sec_Cuenta_Banco"
GridEX1.Columns("Cod_Cuenta").Caption = "Cod_Cuenta"
GridEX1.Columns("Cod_Moneda").Caption = "Cod_Moneda"
GridEX1.Columns("Saldo_inicial").Caption = "Saldo Inicio Día"
GridEX1.Columns("movim_debe").Caption = "Movim Debe Día"
GridEX1.Columns("movim_haber").Caption = "Movim Haber Día"
GridEX1.Columns("saldo_final").Caption = "Saldo Final Día"

GridEX1.Columns("Saldo_inicial").Format = "#,###,###.00"
GridEX1.Columns("movim_debe").Format = "#,###,###.00"
GridEX1.Columns("movim_haber").Format = "#,###,###.00"
GridEX1.Columns("saldo_final").Format = "#,###,###.00"

If GridEX1.RowCount > 0 Then
    txtImp_Soles = Format(GridEX1.Value(GridEX1.Columns("TOT_SOLES").Index), "#,###,###.00")
    txtImp_Dolares = Format(GridEX1.Value(GridEX1.Columns("TOT_DOLARES").Index), "#,###,###.00")
    txtImp_Euros = Format(GridEX1.Value(GridEX1.Columns("TOT_EUROS").Index), "#,###,###.00")
End If


End Sub

Private Sub ImprimirSaldos()
On Error GoTo Errox
Dim sSQL As String
Dim oo As Object
Dim Ruta As String

    Ruta = vRuta & "\SaldosContables.xlt"
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    
    oo.Run "Reporte", txtBanco_Cod.Text, txtCuenta_Cod.Text, txtFec_Fin.Value, cCONNECT
    Set oo = Nothing
    
    Exit Sub
Errox:
    errores err.Number
    GridEX1.Redraw = True
End Sub


Private Sub GrabarSaldoInicial()
On Error GoTo Errox
Dim sSQL As String
Dim sAno As String
Dim sPeriodo As String

sAno = Year(txtFec_Fin.Value)
sPeriodo = StrZero(Month(txtFec_Fin), 2)

If sPeriodo <> "01" Then
    Aviso "Período Incorrecto. Fecha debe pertenecer a Mes de Enero. Verificar", 2
    Exit Sub
End If

sSQL = "FI_Registra_Saldo_Inicial_Contable  '$','$','$',$"
sSQL = VBsprintf(sSQL, txtBanco_Cod, txtCuenta_Cod, sAno, txtSaldoInicial.Text)
  
ExecuteCommandSQL cCONNECT, sSQL

Mensaje KMESSAGE_INF_PROCESS_SATISFACTO
Me.fraSaldosIniciales.Visible = False
Buscar
Exit Sub

Errox:
    errores err.Number
    GridEX1.Redraw = True
End Sub

Private Sub CargaDatos()
Dim sPeriodo As String

sPeriodo = StrZero(Month(txtFec_Fin), 2)

If sPeriodo <> "01" Then
    Aviso "Período Incorrecto. Fecha debe pertenecer a Mes de Enero. Verificar", 2
    Exit Sub
End If


If GridEX1.RowCount > 1 Then
    Aviso "Debe Seleccionar solamente un Banco/Cuenta. Verificar", 2
    Exit Sub
End If

If GridEX1.RowCount > 0 Then
    txtSaldoInicial.Text = GridEX1.Value(GridEX1.Columns("SALDO_INICIAL").Index)
End If
fraSaldosIniciales.Visible = True

End Sub

Private Sub txtFec_Fin_CallbackKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer, ByVal CallbackField As String, CallbackDate As Date)
    GridEX1.ClearFields
End Sub

Private Sub txtFec_Fin_Change()
    GridEX1.ClearFields
End Sub

Private Sub txtFec_Fin_KeyDown(KeyCode As Integer, Shift As Integer)
    GridEX1.ClearFields
End Sub

Private Sub txtFec_Fin_KeyPress(KeyAscii As Integer)
GridEX1.ClearFields
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            GrabarSaldoInicial
        Case "CANCELAR"
            Me.fraSaldosIniciales.Visible = False
    End Select
End Sub

