VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmShowFlujoAnual 
   Caption         =   "Flujo Anual"
   ClientHeight    =   8025
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8055
   LinkTopic       =   "Form1"
   ScaleHeight     =   8025
   ScaleWidth      =   8055
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdBuscar 
      Caption         =   "Buscar"
      Height          =   450
      Left            =   4365
      TabIndex        =   4
      Top             =   60
      Width           =   1515
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6330
      Left            =   90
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
      Column(1)       =   "frmShowFlujoAnual.frx":0000
      Column(2)       =   "frmShowFlujoAnual.frx":00C8
      FormatStylesCount=   9
      FormatStyle(1)  =   "frmShowFlujoAnual.frx":016C
      FormatStyle(2)  =   "frmShowFlujoAnual.frx":02A4
      FormatStyle(3)  =   "frmShowFlujoAnual.frx":0354
      FormatStyle(4)  =   "frmShowFlujoAnual.frx":0408
      FormatStyle(5)  =   "frmShowFlujoAnual.frx":04E0
      FormatStyle(6)  =   "frmShowFlujoAnual.frx":0598
      FormatStyle(7)  =   "frmShowFlujoAnual.frx":0678
      FormatStyle(8)  =   "frmShowFlujoAnual.frx":0704
      FormatStyle(9)  =   "frmShowFlujoAnual.frx":07B4
      ImageCount      =   0
      PrinterProperties=   "frmShowFlujoAnual.frx":0844
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   1942
      TabIndex        =   1
      Top             =   7185
      Width           =   4170
      _ExtentX        =   7355
      _ExtentY        =   1191
      Custom          =   $"frmShowFlujoAnual.frx":0A1C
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
      Left            =   3045
      TabIndex        =   2
      Top             =   120
      Width           =   930
      _ExtentX        =   1640
      _ExtentY        =   556
      _Version        =   393216
      CustomFormat    =   "yyyy"
      Format          =   62062595
      CurrentDate     =   37543
   End
   Begin VB.Label Label1 
      Caption         =   "Año :"
      Height          =   255
      Left            =   2280
      TabIndex        =   3
      Top             =   180
      Width           =   615
   End
End
Attribute VB_Name = "frmShowFlujoAnual"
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

Select Case sTipo
    Case "CONTABLE"
        sSQL = "FI_Flujo_Anual_Contable '" & sCod_Banco & "','" & sSec_Cuenta_Banco & "','" & sAno & "'"
    Case "BANCARIO"
        sSQL = "FI_Flujo_Anual_Bancario '" & sCod_Banco & "','" & sSec_Cuenta_Banco & "','" & sAno & "'"
End Select

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)
SeteaGrid1
GridEX1.ContinuousScroll = True

Exit Sub

dprDepurar:

errores err.Number
  
End Sub



Private Sub Form_Load()
    dtpFecha = Date
End Sub

Private Sub cmdBuscar_Click()
    Buscar
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "MOVIMIENTOS"
            ImprimirMovimientos
        Case "IMPRIMIR"
            Imprimir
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
GridEX1.Columns("Cod_Banco").Visible = False
GridEX1.Columns("Sec_Cuenta_Banco").Visible = False
GridEX1.Columns("Ano").Width = 525
GridEX1.Columns("Periodo").Width = 645
GridEX1.Columns("Saldo_Inicial").Width = 1500
GridEX1.Columns("Imp_Debe").Width = 1500
GridEX1.Columns("Imp_Haber").Width = 1500
GridEX1.Columns("Saldo_Final").Width = 1500
GridEX1.Columns("Cod_Banco").Caption = "Cod_Banco"
GridEX1.Columns("Sec_Cuenta_Banco").Caption = "Sec_Cuenta_Banco"
GridEX1.Columns("Ano").Caption = "Ano"
GridEX1.Columns("Periodo").Caption = "Periodo"
GridEX1.Columns("Saldo_Inicial").Caption = "Saldo Inicio Mes"
GridEX1.Columns("Imp_Debe").Caption = "Imp. Debe Mes"
GridEX1.Columns("Imp_Haber").Caption = "Imp. Haber Mes"
GridEX1.Columns("Saldo_Final").Caption = "Saldo Final Mes"

GridEX1.Columns("Saldo_Inicial").Format = "#,###,###.00"
GridEX1.Columns("Imp_Debe").Format = "#,###,###.00"
GridEX1.Columns("Imp_Haber").Format = "#,###,###.00"
GridEX1.Columns("Saldo_Final").Format = "#,###,###.00"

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
Dim sSiguiente As String
Dim sPeriodoSiguiente  As String
Dim sAnoSiguiente  As String
Dim sNom_Banco As String

sSiguiente = DevuelveCampo("SELECT dbo.FI_Saldos_Periodo_Siguiente ('" & GridEX1.Value(GridEX1.Columns("Ano").Index) & "','" & GridEX1.Value(GridEX1.Columns("PERIODO").Index) & "')", cCONNECT)
sAnoSiguiente = Mid(sSiguiente, 1, 4)
sPeriodoSiguiente = Mid(sSiguiente, 5, 2)

If sTipo = "CONTABLE" Then
    txtCuenta_Cod = sCod_CtaCont
    sNom_Banco = DevuelveCampo("select nom_banco from tg_banco where cod_banco ='" & sCod_Banco & "'", cCONNECT)
    txtCuenta_Des = sNom_Banco & " " & DevuelveCampo("SELECT Cod_Moneda + ' ' + rtrim(cod_cuenta) from tg_bancos_cuentas where cod_banco ='" & sCod_Banco & "' AND Sec_Cuenta_Banco = '" & sSec_Cuenta_Banco & "'", cCONNECT)
    
    txtFec_Ini = "01/" & GridEX1.Value(GridEX1.Columns("periodo").Index) & "/" & GridEX1.Value(GridEX1.Columns("Ano").Index)
    txtFec_Fin = DateAdd("d", -1, sAnoSiguiente & "-" & sPeriodoSiguiente & "-" & "01")
    
    sSQL = "Fi_Muestra_Mov_Bancarios_Resumido '" & sCod_Banco & "','" & sSec_Cuenta_Banco & "','" & txtFec_Ini & "','" & txtFec_Fin & "','','','','1','M',0,'','','','',''"
    
    Set mRs = CargarRecordSetDesconectado(sSQL, cCONNECT)
    
    Ruta = vRuta & "\MovimientosBancarios.XLT"
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    
    oo.Run "Reporte", mRs, "MOVIMIENTO CONTABLES DEL " & txtCuenta_Des & " DEL " & txtFec_Ini & " HASTA EL " & txtFec_Fin
    Set oo = Nothing

End If

If sTipo = "BANCARIO" And RTrim(sCod_CtaCont) <> "" Then
    txtCuenta_Cod = sCod_CtaCont
    txtCuenta_Des = DevuelveCampo("SELECT Descripcion from cn_plan where cuenta ='" & sCod_CtaCont & "'", cCONNECT)
    
    txtFec_Ini = "01/" & GridEX1.Value(GridEX1.Columns("periodo").Index) & "/" & GridEX1.Value(GridEX1.Columns("Ano").Index)
    txtFec_Fin = DateAdd("d", -1, sAnoSiguiente & "-" & sPeriodoSiguiente & "-" & "01")
    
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

    Ruta = vRuta & "\FlujoAnual.xlt"
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    
    oo.Run "Reporte", sTipo, sCod_Banco, sSec_Cuenta_Banco, sAno, cCONNECT
    Set oo = Nothing
    
    Exit Sub
Errox:
    errores err.Number
    GridEX1.Redraw = True

End Sub

Private Sub GridEX1_RowFormat(RowBuffer As GridEX20.JSRowData)
    If sCod_Moneda = "USD" Then  ' And RowBuffer.Value(GridEX1.Columns("Saldo_Final").Index) >= 0 Then

        RowBuffer.CellStyle(GridEX1.Columns("SALDO_INICIAL").Index) = "DOLARES"
        RowBuffer.CellStyle(GridEX1.Columns("IMP_DEBE").Index) = "DOLARES"
        RowBuffer.CellStyle(GridEX1.Columns("IMP_HABER").Index) = "DOLARES"
        RowBuffer.CellStyle(GridEX1.Columns("SALDO_FINAL").Index) = "DOLARES"
    End If
    If sCod_Moneda = "SOL" Then ' And RowBuffer.Value(GridEX1.Columns("Saldo_Final").Index) >= 0 Then
        RowBuffer.CellStyle(GridEX1.Columns("SALDO_INICIAL").Index) = "SOLES"
        RowBuffer.CellStyle(GridEX1.Columns("IMP_DEBE").Index) = "SOLES"
        RowBuffer.CellStyle(GridEX1.Columns("IMP_HABER").Index) = "SOLES"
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
Dim sSiguiente As String
Dim sPeriodoSiguiente  As String
Dim sAnoSiguiente  As String
Dim sNom_Banco As String

sSiguiente = DevuelveCampo("SELECT dbo.FI_Saldos_Periodo_Siguiente ('" & GridEX1.Value(GridEX1.Columns("Ano").Index) & "','" & GridEX1.Value(GridEX1.Columns("PERIODO").Index) & "')", cCONNECT)
sAnoSiguiente = Mid(sSiguiente, 1, 4)
sPeriodoSiguiente = Mid(sSiguiente, 5, 2)

If sTipo = "CONTABLE" Then
    txtCuenta_Cod = sCod_CtaCont
    sNom_Banco = DevuelveCampo("select nom_banco from tg_banco where cod_banco ='" & sCod_Banco & "'", cCONNECT)
    txtCuenta_Des = sNom_Banco & " " & DevuelveCampo("SELECT Cod_Moneda + ' ' + rtrim(cod_cuenta) from tg_bancos_cuentas where cod_banco ='" & sCod_Banco & "' AND Sec_Cuenta_Banco = '" & sSec_Cuenta_Banco & "'", cCONNECT)
    
    txtFec_Ini = "01/" & GridEX1.Value(GridEX1.Columns("periodo").Index) & "/" & GridEX1.Value(GridEX1.Columns("Ano").Index)
    txtFec_Fin = DateAdd("d", -1, sAnoSiguiente & "-" & sPeriodoSiguiente & "-" & "01")
    
    sSQL = "Fi_Muestra_Mov_Bancarios_Especiales_Resumido '" & sCod_Banco & "','" & sSec_Cuenta_Banco & "','" & txtFec_Ini & "','" & txtFec_Fin & "','','','','1','M',0,'','','','',''"
    
    Set mRs = CargarRecordSetDesconectado(sSQL, cCONNECT)
    
    Ruta = vRuta & "\MovimientosBancarios.XLT"
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    
    oo.Run "Reporte", mRs, "MOVIMIENTOS CONTABLES (ESPECIALES) DEL " & txtCuenta_Des & " DEL " & txtFec_Ini & " HASTA EL " & txtFec_Fin
    Set oo = Nothing

End If

If sTipo = "BANCARIO" And RTrim(sCod_CtaCont) <> "" Then
    txtCuenta_Cod = sCod_CtaCont
    txtCuenta_Des = DevuelveCampo("SELECT Descripcion from cn_plan where cuenta ='" & sCod_CtaCont & "'", cCONNECT)
    
    txtFec_Ini = "01/" & GridEX1.Value(GridEX1.Columns("periodo").Index) & "/" & GridEX1.Value(GridEX1.Columns("Ano").Index)
    txtFec_Fin = DateAdd("d", -1, sAnoSiguiente & "-" & sPeriodoSiguiente & "-" & "01")
    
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

