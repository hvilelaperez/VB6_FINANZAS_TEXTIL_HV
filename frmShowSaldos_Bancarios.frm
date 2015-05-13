VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmShowSaldos_Bancarios 
   Caption         =   "Consulta Saldos Bancarios"
   ClientHeight    =   8115
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10905
   LinkTopic       =   "Form1"
   ScaleHeight     =   8115
   ScaleWidth      =   10905
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraSaldosMensuales 
      Caption         =   "Imprimir"
      Height          =   1740
      Left            =   3652
      TabIndex        =   22
      Top             =   3585
      Visible         =   0   'False
      Width           =   3600
      Begin MSComCtl2.DTPicker dtpFecha 
         Height          =   315
         Left            =   1560
         TabIndex        =   23
         Top             =   420
         Width           =   1410
         _ExtentX        =   2487
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "MM / yyyy"
         Format          =   23920643
         CurrentDate     =   37543
      End
      Begin FunctionsButtons.FunctButt FunctButt4 
         Height          =   480
         Left            =   735
         TabIndex        =   25
         Top             =   960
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
      Begin VB.Label Label8 
         Caption         =   "Mes / Año :"
         Height          =   255
         Left            =   675
         TabIndex        =   24
         Top             =   480
         Width           =   1050
      End
   End
   Begin VB.Frame fraSaldosIniciales 
      BackColor       =   &H00C0FFC0&
      Caption         =   "Apretura Anual"
      Height          =   1875
      Left            =   3750
      TabIndex        =   12
      Top             =   5370
      Visible         =   0   'False
      Width           =   3360
      Begin VB.TextBox txtSaldoInicial 
         Alignment       =   1  'Right Justify
         Height          =   405
         Left            =   1350
         TabIndex        =   14
         Text            =   "0"
         Top             =   555
         Width           =   1440
      End
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   480
         Left            =   660
         TabIndex        =   15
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
         BackColor       =   &H00C0FFC0&
         Caption         =   "Saldo Inicial"
         Height          =   255
         Left            =   165
         TabIndex        =   13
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
      Left            =   15
      TabIndex        =   8
      Top             =   15
      Width           =   10815
      Begin VB.TextBox txtImp_Euros 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   8805
         TabIndex        =   21
         Text            =   "0"
         Top             =   1110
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
         Left            =   6180
         TabIndex        =   20
         Text            =   "0"
         Top             =   1110
         Width           =   1440
      End
      Begin VB.TextBox txtImp_Soles 
         Alignment       =   1  'Right Justify
         ForeColor       =   &H00FF0000&
         Height          =   285
         Left            =   3600
         TabIndex        =   19
         Text            =   "0"
         Top             =   1110
         Width           =   1440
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
      Begin VB.TextBox txtBanco_Cod 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   960
         MaxLength       =   11
         TabIndex        =   0
         Top             =   360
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
      Begin VB.TextBox txtCuenta_Cod 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   960
         MaxLength       =   11
         TabIndex        =   2
         Top             =   720
         Width           =   720
      End
      Begin MSComCtl2.DTPicker txtFec_Fin 
         Height          =   315
         Left            =   960
         TabIndex        =   7
         Top             =   1095
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         _Version        =   393216
         Format          =   23920641
         CurrentDate     =   37543
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   7950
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
      Begin VB.Label Label7 
         Caption         =   "Total Euros"
         Height          =   195
         Left            =   7935
         TabIndex        =   18
         Top             =   1170
         Width           =   1065
      End
      Begin VB.Label Label5 
         Caption         =   "Total Dólares"
         Height          =   195
         Left            =   5190
         TabIndex        =   17
         Top             =   1185
         Width           =   1065
      End
      Begin VB.Label Label3 
         Caption         =   "Total Soles"
         Height          =   195
         Left            =   2760
         TabIndex        =   16
         Top             =   1185
         Width           =   855
      End
      Begin VB.Label Label2 
         Caption         =   "Hasta :"
         Height          =   255
         Left            =   255
         TabIndex        =   11
         Top             =   1125
         Width           =   615
      End
      Begin VB.Label Label4 
         Caption         =   "Banco:"
         Height          =   255
         Left            =   240
         TabIndex        =   10
         Top             =   375
         Width           =   495
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta :"
         Height          =   195
         Left            =   240
         TabIndex        =   9
         Top             =   735
         Width           =   600
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5385
      Left            =   15
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   1665
      Width           =   10785
      _ExtentX        =   19024
      _ExtentY        =   9499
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
      Column(1)       =   "frmShowSaldos_Bancarios.frx":0000
      Column(2)       =   "frmShowSaldos_Bancarios.frx":00C8
      FormatStylesCount=   9
      FormatStyle(1)  =   "frmShowSaldos_Bancarios.frx":016C
      FormatStyle(2)  =   "frmShowSaldos_Bancarios.frx":02A4
      FormatStyle(3)  =   "frmShowSaldos_Bancarios.frx":0354
      FormatStyle(4)  =   "frmShowSaldos_Bancarios.frx":0408
      FormatStyle(5)  =   "frmShowSaldos_Bancarios.frx":04E0
      FormatStyle(6)  =   "frmShowSaldos_Bancarios.frx":0598
      FormatStyle(7)  =   "frmShowSaldos_Bancarios.frx":0678
      FormatStyle(8)  =   "frmShowSaldos_Bancarios.frx":0704
      FormatStyle(9)  =   "frmShowSaldos_Bancarios.frx":07B4
      ImageCount      =   0
      PrinterProperties=   "frmShowSaldos_Bancarios.frx":0844
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   -210
      TabIndex        =   6
      Top             =   7245
      Width           =   10560
      _ExtentX        =   18627
      _ExtentY        =   1191
      Custom          =   $"frmShowSaldos_Bancarios.frx":0A1C
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   650
      ControlSeparator=   40
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   60
      Top             =   7425
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmShowSaldos_Bancarios"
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
Dim sOpcion As String
Private Sub Form_Load()
    
  lvSW = True
  txtFec_Fin.Value = Date
  
'  FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name) & "/SALIR/BUSCAR"
  
  strOpcion = "C"
  FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name) & "/SALIR"
    
  iLanguage = CInt(GetSetting("Visuales", "Settings", "Language", "1"))
  dtpFecha.Value = Date
End Sub

Sub Buscar()

On Error GoTo dprDepurar

Dim sSQL As String

txtImp_Euros.Text = 0
txtImp_Dolares.Text = 0
txtImp_Soles.Text = 0

sSQL = "FI_Muestra_Saldos_Bancarios_a_Fecha_Especifica  '" & txtBanco_Cod & "','" & txtCuenta_Cod & "','" & txtFec_Fin & "'"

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
            frmShowFlujoMensual.sTipo = "BANCARIO"
            frmShowFlujoMensual.sCod_Banco = GridEX1.Value(GridEX1.Columns("COD_BANCO").Index)
            frmShowFlujoMensual.sSec_Cuenta_BAnco = GridEX1.Value(GridEX1.Columns("SEC_CUENTA_BANCO").Index)
            frmShowFlujoMensual.sCod_CtaCont = GridEX1.Value(GridEX1.Columns("COD_CTACONT").Index)
            frmShowFlujoMensual.sCod_Moneda = GridEX1.Value(GridEX1.Columns("COD_MONEDA").Index)
            frmShowFlujoMensual.dtpFecha.Value = "01/" & StrZero(Month(txtFec_Fin.Value), 2) & "/" & Year(txtFec_Fin.Value)
            frmShowFlujoMensual.Caption = frmShowFlujoMensual.Caption & "-" & GridEX1.Value(GridEX1.Columns("NOM_BANCO").Index) & " " & GridEX1.Value(GridEX1.Columns("COD_MONEDA").Index) & " " & GridEX1.Value(GridEX1.Columns("COD_CUENTA").Index)
            frmShowFlujoMensual.Buscar
            frmShowFlujoMensual.Show vbModal
            Set frmShowFlujoMensual = Nothing
        Case "FLUJOANUAL"
            If GridEX1.RowCount = 0 Then Exit Sub
            Load frmShowFlujoAnual
            frmShowFlujoAnual.sTipo = "BANCARIO"
            frmShowFlujoAnual.sCod_Banco = GridEX1.Value(GridEX1.Columns("COD_BANCO").Index)
            frmShowFlujoAnual.sSec_Cuenta_BAnco = GridEX1.Value(GridEX1.Columns("SEC_CUENTA_BANCO").Index)
            frmShowFlujoAnual.sCod_CtaCont = GridEX1.Value(GridEX1.Columns("COD_CTACONT").Index)
            frmShowFlujoAnual.sCod_Moneda = GridEX1.Value(GridEX1.Columns("COD_MONEDA").Index)
            frmShowFlujoAnual.Caption = frmShowFlujoMensual.Caption & "-" & GridEX1.Value(GridEX1.Columns("NOM_BANCO").Index) & " " & GridEX1.Value(GridEX1.Columns("COD_MONEDA").Index) & " " & GridEX1.Value(GridEX1.Columns("COD_CUENTA").Index)
            frmShowFlujoAnual.Buscar
            frmShowFlujoAnual.Show vbModal
            Set frmShowFlujoAnual = Nothing
        Case "SALDOSRANGOFECHAS"
            If GridEX1.RowCount = 0 Then Exit Sub
            Load frmShowSaldosRangoFecha
            frmShowSaldosRangoFecha.sTipo = "BANCARIO"
            frmShowSaldosRangoFecha.sCod_Banco = GridEX1.Value(GridEX1.Columns("COD_BANCO").Index)
            frmShowSaldosRangoFecha.sSec_Cuenta_BAnco = GridEX1.Value(GridEX1.Columns("SEC_CUENTA_BANCO").Index)
            frmShowSaldosRangoFecha.sCod_CtaCont = GridEX1.Value(GridEX1.Columns("COD_CTACONT").Index)
            frmShowSaldosRangoFecha.sCod_Moneda = GridEX1.Value(GridEX1.Columns("COD_MONEDA").Index)
            frmShowSaldosRangoFecha.Caption = frmShowFlujoMensual.Caption & "-" & GridEX1.Value(GridEX1.Columns("NOM_BANCO").Index) & " " & GridEX1.Value(GridEX1.Columns("COD_MONEDA").Index) & " " & GridEX1.Value(GridEX1.Columns("COD_CUENTA").Index)
            frmShowSaldosRangoFecha.Buscar
            frmShowSaldosRangoFecha.Show vbModal
            Set frmShowSaldosRangoFecha = Nothing
        Case "IMPRIMIR"
            If GridEX1.RowCount = 0 Then Exit Sub
            ImprimirSaldos
        Case "SALDOSINICIALES"
            CargaDatos
        Case "PORREGULARIZAR"
            ImprimirPorRegularizar
        Case "IMPRSALDOMENSUAL"
            sOpcion = "1"
            fraSaldosMensuales.Visible = True
        Case "IMPCTACTES"
            sOpcion = "2"
            fraSaldosMensuales.Visible = True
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

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            GrabarSaldoInicial
        Case "CANCELAR"
            Me.fraSaldosIniciales.Visible = False
    End Select
End Sub

Private Sub FunctButt4_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            ImprimirSaldosMensuales
        Case "CANCELAR"
            fraSaldosMensuales.Visible = False
    End Select
End Sub

Private Sub GridEX1_DblClick()
    Dim i As Integer
    For i = 1 To GridEX1.Columns.Count
        Debug.Print GridEX1.Name & ".Columns(" & Chr(34) & GridEX1.Columns(i).Key & Chr(34) & ").width = " & CStr(GridEX1.Columns(i).Width)
    Next
    
    For i = 1 To GridEX1.Columns.Count
        Debug.Print GridEX1.Name & ".Columns(" & Chr(34) & GridEX1.Columns(i).Key & Chr(34) & ").CAPTION = " & Chr(34) & CStr(GridEX1.Columns(i).Key) & Chr(34)
    Next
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

    Ruta = vRuta & "\SaldosBancarios.xlt"
    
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

sSQL = "FI_Registra_Saldo_Inicial_Bancario  '$','$','$',$"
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

Private Sub ImprimirPorRegularizar()
On Error GoTo Errox
Dim sSQL As String
Dim oo As Object
Dim Ruta As String, strTitulo As String
Dim mRs As ADODB.Recordset
Dim txtCuenta_Cod As String
Dim txtCuenta_Des As String
Dim txtFec_Ini As String
Dim txtFec_Fin  As String
Dim sSiguiente As String
Dim sPeriodoSiguiente  As String
Dim sAnoSiguiente  As String
Dim sNom_Banco As String

'sSiguiente = DevuelveCampo("SELECT dbo.FI_Saldos_Periodo_Siguiente ('" & GridEX1.Value(GridEX1.Columns("Ano").Index) & "','" & GridEX1.Value(GridEX1.Columns("PERIODO").Index) & "')", cCONNECT)
'sAnoSiguiente = Mid(sSiguiente, 1, 4)
'sPeriodoSiguiente = Mid(sSiguiente, 5, 2)

'txtFec_Ini = "01/" & GridEX1.Value(GridEX1.Columns("periodo").Index) & "/" & GridEX1.Value(GridEX1.Columns("Ano").Index)
'txtFec_Fin = DateAdd("d", -1, sAnoSiguiente & "-" & sPeriodoSiguiente & "-" & "01")

sSQL = "Fi_Muestra_Mov_Bancarios_Resumido '" & "" & "','" & "" & "','" & "" & "','" & "" & "','','','','5','M',0,'','','','',''"

Set mRs = CargarRecordSetDesconectado(sSQL, cCONNECT)

Ruta = vRuta & "\MovimientosxRegularizar.XLT"

Set oo = CreateObject("excel.application")
oo.Workbooks.Open Ruta
oo.Visible = True
oo.DisplayAlerts = False

oo.Run "Reporte", mRs, "MOVIMIENTO POR REGULARIZAR"
Set oo = Nothing

Exit Sub

Errox:
    errores err.Number
    GridEX1.Redraw = True
End Sub


Private Sub ImprimirSaldosMensuales()
On Error GoTo Errox
Dim sSQL As String
Dim oo As Object
Dim Ruta As String

Dim sAno As String
Dim sMes As String

sAno = Year(dtpFecha.Value)
sMes = StrZero(Month(dtpFecha.Value), 2)

    If sOpcion = "1" Then
        Ruta = vRuta & "\SaldosBancariosMensuales.xlt"
    Else
        Ruta = vRuta & "\SalsosMensualesCtasCtes.xlt"
    End If
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    
    oo.Run "Reporte", sAno, sMes, cCONNECT
    Set oo = Nothing
    
    fraSaldosMensuales.Visible = False
    
    Exit Sub
Errox:
    errores err.Number
    GridEX1.Redraw = True
End Sub
