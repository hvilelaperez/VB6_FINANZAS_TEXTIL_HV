VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmShowFlujoMensual 
   Caption         =   "Flujo Mensual"
   ClientHeight    =   8250
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8010
   LinkTopic       =   "Form1"
   ScaleHeight     =   8250
   ScaleWidth      =   8010
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdBuscar 
      Caption         =   "Buscar"
      Height          =   450
      Left            =   4440
      TabIndex        =   4
      Top             =   90
      Width           =   1515
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6330
      Left            =   75
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   630
      Width           =   7860
      _ExtentX        =   13864
      _ExtentY        =   11165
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
      Column(1)       =   "frmShowFlujoMensual.frx":0000
      Column(2)       =   "frmShowFlujoMensual.frx":00C8
      FormatStylesCount=   9
      FormatStyle(1)  =   "frmShowFlujoMensual.frx":016C
      FormatStyle(2)  =   "frmShowFlujoMensual.frx":02A4
      FormatStyle(3)  =   "frmShowFlujoMensual.frx":0354
      FormatStyle(4)  =   "frmShowFlujoMensual.frx":0408
      FormatStyle(5)  =   "frmShowFlujoMensual.frx":04E0
      FormatStyle(6)  =   "frmShowFlujoMensual.frx":0598
      FormatStyle(7)  =   "frmShowFlujoMensual.frx":0678
      FormatStyle(8)  =   "frmShowFlujoMensual.frx":0704
      FormatStyle(9)  =   "frmShowFlujoMensual.frx":07B4
      ImageCount      =   0
      PrinterProperties=   "frmShowFlujoMensual.frx":0844
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   1403
      TabIndex        =   1
      Top             =   7320
      Width           =   5205
      _ExtentX        =   9181
      _ExtentY        =   1191
      Custom          =   $"frmShowFlujoMensual.frx":0A1C
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   650
      ControlSeparator=   40
   End
   Begin MSComCtl2.DTPicker dtpFecha 
      Height          =   315
      Left            =   2730
      TabIndex        =   2
      Top             =   180
      Width           =   1410
      _ExtentX        =   2487
      _ExtentY        =   556
      _Version        =   393216
      CustomFormat    =   "MM / yyyy"
      Format          =   61669379
      CurrentDate     =   37543
   End
   Begin VB.Label Label1 
      Caption         =   "Mes / Año :"
      Height          =   255
      Left            =   1680
      TabIndex        =   3
      Top             =   210
      Width           =   1050
   End
End
Attribute VB_Name = "frmShowFlujoMensual"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public sCod_Banco As String
Public sSec_Cuenta_Banco As String
Public sAno As String
Public sMes As String
Public sCod_Moneda As String

Public sTipo As String
Public sCod_CtaCont As String

Public Sub Buscar()

On Error GoTo dprDepurar

Dim sSQL As String
sAno = Year(dtpFecha.Value)
sMes = StrZero(Month(dtpFecha.Value), 2)

Select Case sTipo
    Case "CONTABLE"
        sSQL = "FI_Flujo_Mensual_Contable '" & sCod_Banco & "','" & sSec_Cuenta_Banco & "','" & sAno & "','" & sMes & "'"
    Case "BANCARIO"
        sSQL = "FI_Flujo_Mensual_Bancario '" & sCod_Banco & "','" & sSec_Cuenta_Banco & "','" & sAno & "','" & sMes & "'"
End Select

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)

SeteaGrid1
GridEX1.ContinuousScroll = True

Exit Sub

dprDepurar:

errores err.Number
  
End Sub




Private Sub cmdBuscar_Click()
    Buscar
End Sub

Private Sub Form_Load()
    dtpFecha = Date
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "MOVIMIENTOS"
            ImprimirMovimientos
        Case "IMPRIMIR"
            Imprimir
        Case "VERMOVIM"
            If GridEX1.RowCount = 0 Then Exit Sub
            Load frmShowMovim
            frmShowMovim.sTipo = sTipo
            frmShowMovim.sCod_Banco = sCod_Banco
            frmShowMovim.sSec_Banco_cuenta = sSec_Cuenta_Banco
            frmShowMovim.sFec_Inicio = GridEX1.Value(GridEX1.Columns("Fecha").Index)
            frmShowMovim.sFec_Final = GridEX1.Value(GridEX1.Columns("Fecha").Index)
            frmShowMovim.sOpcion = "1"
            frmShowMovim.Buscar
            frmShowMovim.Show vbModal
            Set frmShowMovim = Nothing
        Case "IMPALGUNOSEGRESOS"
            ImprimirMovimientosEspeciales
        Case "SALIR"
            Unload Me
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

Private Sub SeteaGrid1()
GridEX1.Columns("Fecha").Width = 1250
GridEX1.Columns("Cod_Banco").Visible = False
GridEX1.Columns("Sec_Cuenta_Banco").Visible = False
GridEX1.Columns("Saldo_Inicial").Width = 1500
GridEX1.Columns("Movim_Debe").Width = 1500
GridEX1.Columns("Movim_Haber").Width = 1500
GridEX1.Columns("Saldo_Final").Width = 1500
GridEX1.Columns("Fecha").Caption = "Fecha"
GridEX1.Columns("Cod_Banco").Caption = "Cod_Banco"
GridEX1.Columns("Sec_Cuenta_Banco").Caption = "Sec_Cuenta_Banco"

GridEX1.Columns("Saldo_inicial").Caption = "Saldo Inicio Día"
GridEX1.Columns("movim_debe").Caption = "Movim Debe Día"
GridEX1.Columns("movim_haber").Caption = "Movim Haber Día"
GridEX1.Columns("saldo_final").Caption = "Saldo Final Día"

GridEX1.Columns("Saldo_inicial").Format = "#,###,###.00"
GridEX1.Columns("movim_debe").Format = "#,###,###.00"
GridEX1.Columns("movim_haber").Format = "#,###,###.00"
GridEX1.Columns("saldo_final").Format = "#,###,###.00"


End Sub



Private Sub ImprimirMovimientos()
On Error GoTo Errox
Dim sSQL As String
Dim oo As Object
Dim Ruta As String, strTitulo As String
Dim mRs As ADODB.Recordset
Dim txtCuenta_Cod As String
Dim txtCuenta_Des As String
Dim txtFec_Ini As String
Dim txtFec_Fin  As String
Dim sNom_Banco As String

If sTipo = "CONTABLE" Then
    txtCuenta_Cod = sCod_CtaCont
    sNom_Banco = DevuelveCampo("select nom_banco from tg_banco where cod_banco ='" & sCod_Banco & "'", cCONNECT)
    txtCuenta_Des = sNom_Banco & " " & DevuelveCampo("SELECT Cod_Moneda + ' ' + rtrim(cod_cuenta) from tg_bancos_cuentas where cod_banco ='" & sCod_Banco & "' AND Sec_Cuenta_Banco = '" & sSec_Cuenta_Banco & "'", cCONNECT)
    
    txtFec_Ini = GridEX1.Value(GridEX1.Columns("Fecha").Index)
    txtFec_Fin = GridEX1.Value(GridEX1.Columns("Fecha").Index)
    
    

    sSQL = "Fi_Muestra_Mov_Bancarios_Resumido '" & sCod_Banco & "','" & sSec_Cuenta_Banco & "','" & txtFec_Ini & "','" & txtFec_Fin & "','','','','1','M',0,'','','','',''"
    
    Set mRs = CargarRecordSetDesconectado(sSQL, cCONNECT)
    
    Ruta = vRuta & "\MovimientosBancarios.XLT"
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    
    oo.Run "Reporte", mRs, "MOVIMIENTOS CONTABLES DEL " & txtCuenta_Des & " DEL " & txtFec_Ini & " HASTA EL " & txtFec_Fin
    Set oo = Nothing

End If


If sTipo = "BANCARIO" And RTrim(sCod_CtaCont) <> "" Then
    txtCuenta_Cod = sCod_CtaCont
    txtCuenta_Des = DevuelveCampo("SELECT Descripcion from cn_plan where cuenta ='" & sCod_CtaCont & "'", cCONNECT)
    
    txtFec_Ini = GridEX1.Value(GridEX1.Columns("Fecha").Index)
    txtFec_Fin = GridEX1.Value(GridEX1.Columns("Fecha").Index)
    
    sSQL = "Fi_Muestra_Analitico_Movimientos '" & txtCuenta_Cod & "','" & txtFec_Ini & "','" & txtFec_Fin & "'"
    
    Set mRs = CargarRecordSetDesconectado(sSQL, cCONNECT)
    
    Ruta = vRuta & "\RptAnaliticoCuentas.XLT"
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    
    oo.Run "Reporte", mRs, "MOVIMIENTO DEL " & txtCuenta_Cod & " " & txtCuenta_Des & " DEL " & txtFec_Ini & " HASTA EL " & txtFec_Fin
    Set oo = Nothing
End If

Exit Sub

Errox:
    errores err.Number
    GridEX1.Redraw = True
End Sub

Private Sub Imprimir()
On Error GoTo Errox
Dim sSQL As String
Dim oo As Object
Dim Ruta As String

    Ruta = vRuta & "\FlujoMensual.xlt"
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    
    oo.Run "Reporte", sTipo, sCod_Banco, sSec_Cuenta_Banco, sAno, sMes, cCONNECT
    Set oo = Nothing
    
    Exit Sub
Errox:
    errores err.Number
    GridEX1.Redraw = True

End Sub

Public Function CargaValores(ByRef ObjTemp As Object) As Boolean
    ObjTemp.optBanco.Value = True
    ObjTemp.txtBanco_Cod.Text = sCod_Banco
    ObjTemp.txtCuenta_Cod.Text = sSec_Cuenta_Banco
    If sTipo = "CONTABLE" Then
        ObjTemp.optFec_Movimiento.Value = True
    Else
        ObjTemp.optFec_Conciliacion.Value = True
    End If
    
    ObjTemp.txtFec_Ini.Value = GridEX1.Value(GridEX1.Columns("Fecha").Index)
    ObjTemp.txtFec_Fin.Value = GridEX1.Value(GridEX1.Columns("Fecha").Index)
    ObjTemp.Buscar
End Function

Private Sub GridEX1_RowFormat(RowBuffer As GridEX20.JSRowData)
    If sCod_Moneda = "USD" Then ' And RowBuffer.Value(GridEX1.Columns("Saldo_Final").Index) >= 0 Then
        RowBuffer.CellStyle(GridEX1.Columns("SALDO_INICIAL").Index) = "DOLARES"
        RowBuffer.CellStyle(GridEX1.Columns("MOVIM_DEBE").Index) = "DOLARES"
        RowBuffer.CellStyle(GridEX1.Columns("MOVIM_HABER").Index) = "DOLARES"
        RowBuffer.CellStyle(GridEX1.Columns("SALDO_FINAL").Index) = "DOLARES"
    End If
    If sCod_Moneda = "SOL" Then ' And RowBuffer.Value(GridEX1.Columns("Saldo_Final").Index) >= 0 Then
        RowBuffer.CellStyle(GridEX1.Columns("SALDO_INICIAL").Index) = "SOLES"
        RowBuffer.CellStyle(GridEX1.Columns("MOVIM_DEBE").Index) = "SOLES"
        RowBuffer.CellStyle(GridEX1.Columns("MOVIM_HABER").Index) = "SOLES"
        RowBuffer.CellStyle(GridEX1.Columns("SALDO_FINAL").Index) = "SOLES"

    End If
    
    If RowBuffer.Value(GridEX1.Columns("Saldo_Final").Index) < 0 Then
        RowBuffer.CellStyle(GridEX1.Columns("SALDO_FINAL").Index) = "NEGATIVO"
    End If

End Sub


Private Sub ImprimirMovimientosEspeciales()
On Error GoTo Errox
Dim sSQL As String
Dim oo As Object
Dim Ruta As String, strTitulo As String
Dim mRs As ADODB.Recordset
Dim txtCuenta_Cod As String
Dim txtCuenta_Des As String
Dim txtFec_Ini As String
Dim txtFec_Fin  As String
Dim sNom_Banco As String

If sTipo = "CONTABLE" Then
    txtCuenta_Cod = sCod_CtaCont
    sNom_Banco = DevuelveCampo("select nom_banco from tg_banco where cod_banco ='" & sCod_Banco & "'", cCONNECT)
    txtCuenta_Des = sNom_Banco & " " & DevuelveCampo("SELECT Cod_Moneda + ' ' + rtrim(cod_cuenta) from tg_bancos_cuentas where cod_banco ='" & sCod_Banco & "' AND Sec_Cuenta_Banco = '" & sSec_Cuenta_Banco & "'", cCONNECT)
    
    txtFec_Ini = GridEX1.Value(GridEX1.Columns("Fecha").Index)
    txtFec_Fin = GridEX1.Value(GridEX1.Columns("Fecha").Index)
    
    

    sSQL = "Fi_Muestra_Mov_Bancarios_Especiales_Resumido '" & sCod_Banco & "','" & sSec_Cuenta_Banco & "','" & txtFec_Ini & "','" & txtFec_Fin & "','','','','1','M',0,'','','','',''"
    
    Set mRs = CargarRecordSetDesconectado(sSQL, cCONNECT)
    
    Ruta = vRuta & "\MovimientosBancarios.XLT"
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    
    oo.Run "Reporte", mRs, "MOVIMIENTOS (ESPECIALES) CONTABLES DEL " & txtCuenta_Des & " DEL " & txtFec_Ini & " HASTA EL " & txtFec_Fin
    Set oo = Nothing

End If


If sTipo = "BANCARIO" And RTrim(sCod_CtaCont) <> "" Then
    txtCuenta_Cod = sCod_CtaCont
    txtCuenta_Des = DevuelveCampo("SELECT Descripcion from cn_plan where cuenta ='" & sCod_CtaCont & "'", cCONNECT)
    
    txtFec_Ini = GridEX1.Value(GridEX1.Columns("Fecha").Index)
    txtFec_Fin = GridEX1.Value(GridEX1.Columns("Fecha").Index)
    
    sSQL = "Fi_Muestra_Analitico_Movimientos_Especiales '" & txtCuenta_Cod & "','" & txtFec_Ini & "','" & txtFec_Fin & "'"
    
    Set mRs = CargarRecordSetDesconectado(sSQL, cCONNECT)
    
    Ruta = vRuta & "\RptAnaliticoCuentas.XLT"
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    
    oo.Run "Reporte", mRs, "MOVIMIENTOS (ESPECIALES) DEL " & txtCuenta_Cod & " " & txtCuenta_Des & " DEL " & txtFec_Ini & " HASTA EL " & txtFec_Fin
    Set oo = Nothing
End If

Exit Sub

Errox:
    errores err.Number
    GridEX1.Redraw = True
End Sub


