VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form FrmRptRetenciones 
   Caption         =   "Reporte de Retenciones"
   ClientHeight    =   7995
   ClientLeft      =   180
   ClientTop       =   615
   ClientWidth     =   11865
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7995
   ScaleWidth      =   11865
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   570
      Left            =   3360
      TabIndex        =   4
      Top             =   7320
      Width           =   5175
      _ExtentX        =   9128
      _ExtentY        =   1005
      Custom          =   $"FrmRptRetenciones.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1200
      ControlHeigth   =   550
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   1215
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   11775
      Begin VB.TextBox txtDes_TipAne 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   2925
         TabIndex        =   3
         Top             =   720
         Width           =   3225
      End
      Begin VB.TextBox txtDes_TipAnex 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   3120
         MaxLength       =   11
         TabIndex        =   13
         Top             =   720
         Visible         =   0   'False
         Width           =   1545
      End
      Begin VB.TextBox txtCod_TipAne 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   2400
         MaxLength       =   4
         TabIndex        =   12
         TabStop         =   0   'False
         Text            =   "P"
         Top             =   720
         Width           =   360
      End
      Begin VB.TextBox txtNum_Ruc 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   1080
         MaxLength       =   11
         TabIndex        =   2
         Top             =   720
         Width           =   1185
      End
      Begin VB.Frame Frame3 
         Height          =   735
         Left            =   6480
         TabIndex        =   9
         Top             =   240
         Width           =   4695
         Begin VB.OptionButton optComprobante 
            Caption         =   "&Comprobante"
            Height          =   255
            Left            =   2880
            TabIndex        =   15
            Top             =   240
            Width           =   1335
         End
         Begin VB.OptionButton optDetallado 
            Caption         =   "&Detallado"
            Height          =   255
            Left            =   240
            TabIndex        =   11
            Top             =   240
            Value           =   -1  'True
            Width           =   1095
         End
         Begin VB.OptionButton optResumido 
            Caption         =   "&Resumido"
            Height          =   255
            Left            =   1560
            TabIndex        =   10
            Top             =   240
            Width           =   1095
         End
      End
      Begin MSComCtl2.DTPicker txtFec_Ini 
         Height          =   315
         Left            =   1080
         TabIndex        =   0
         Top             =   240
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         _Version        =   393216
         Format          =   118751233
         CurrentDate     =   37543
      End
      Begin MSComCtl2.DTPicker txtFec_Fin 
         Height          =   315
         Left            =   3360
         TabIndex        =   1
         Top             =   240
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         _Version        =   393216
         Format          =   118751233
         CurrentDate     =   37543
      End
      Begin VB.Label Label27 
         AutoSize        =   -1  'True
         Caption         =   "Ruc :"
         Height          =   195
         Left            =   240
         TabIndex        =   14
         Top             =   765
         Width           =   390
      End
      Begin VB.Label Label2 
         Caption         =   "Desde :"
         Height          =   255
         Left            =   240
         TabIndex        =   8
         Top             =   270
         Width           =   615
      End
      Begin VB.Label Label1 
         Caption         =   "Hasta :"
         Height          =   255
         Left            =   2730
         TabIndex        =   7
         Top             =   270
         Width           =   615
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5940
      Left            =   0
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   1320
      Width           =   11760
      _ExtentX        =   20743
      _ExtentY        =   10478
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
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmRptRetenciones.frx":0127
      Column(2)       =   "FrmRptRetenciones.frx":01EF
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmRptRetenciones.frx":0293
      FormatStyle(2)  =   "FrmRptRetenciones.frx":03CB
      FormatStyle(3)  =   "FrmRptRetenciones.frx":047B
      FormatStyle(4)  =   "FrmRptRetenciones.frx":052F
      FormatStyle(5)  =   "FrmRptRetenciones.frx":0607
      FormatStyle(6)  =   "FrmRptRetenciones.frx":06BF
      FormatStyle(7)  =   "FrmRptRetenciones.frx":079F
      FormatStyle(8)  =   "FrmRptRetenciones.frx":084B
      ImageCount      =   0
      PrinterProperties=   "FrmRptRetenciones.frx":08FB
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   240
      Top             =   6120
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmRptRetenciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String, DESCRIPCION As String, strCod_Anxo As String
Dim strSQL As String, strTipo As String, iLin

Private Sub Form_Load()
  txtFec_Ini = Date
  txtFec_Fin = Date
  strTipo = "D"
End Sub

Private Sub Form_Unload(Cancel As Integer)
If Not oMDIParent Is Nothing Then oMDIParent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "BUSCAR"
  CARGA_GRID
Case "IMPRIMIR"
  Call Reporte
Case "GENERATXT"
    If strTipo = "D" Then Call Genera_Txt
    If strTipo = "C" Then Call Genera_Sunat_Txt
Case "SALIR"
  Unload Me
End Select
End Sub

Sub CARGA_GRID()

Dim oGroup As GridEX20.JSGroup

On Error GoTo errCarga

strSQL = "Fi_Muestra_Retenciones '" & txtFec_Ini & "','" & txtFec_Fin & "','" & txtCod_TipAne & "','" & strCod_Anxo & "','" & strTipo & "'"
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

If optDetallado Then
  GridEX1.ColumnHeaderHeight = 500
  Set oGroup = GridEX1.Groups.Add(GridEX1.Columns("Retencion").Index, jgexSortAscending)
  GridEX1.Columns("Ser_Docum").Visible = False
  GridEX1.Columns("Num_Docum").Visible = False
  GridEX1.Columns("Fecha").Visible = False
  GridEX1.Columns("Ruc").Visible = False
  GridEX1.Columns("Nombre").Visible = False
  GridEX1.Columns("Retencion").Visible = False
  GridEX1.Columns("Flg_Comportamiento_Nota_Credito").Visible = False
  GridEX1.Columns("tipo").Width = 510
  GridEX1.Columns("Ser_Docum_Pago").Width = 795
  GridEX1.Columns("Ser_Docum_Pago").Caption = "Serie"
  GridEX1.Columns("Num_Docum_Pago").Width = 1095
  GridEX1.Columns("Num_Docum_Pago").Caption = "Numero"
  GridEX1.Columns("Fec_Emidoc").Width = 1200
  GridEX1.Columns("Fec_Emidoc").Caption = "Fecha"
  GridEX1.Columns("Moneda").Width = 825
  
  MuestraSubTotales
  
End If

If optComprobante Then
  GridEX1.Columns("Retencion").Visible = False
  GridEX1.Columns("Ser_Docum").Width = 510
  GridEX1.Columns("Ser_Docum").Caption = "Serie"
  GridEX1.Columns("Num_Docum").Width = 1050
  GridEX1.Columns("Num_Docum").Caption = "Nro Comprobante"
  GridEX1.Columns("Ruc").Width = 1290
  GridEX1.Columns("Nombre").Width = 3450
Else
  GridEX1.Columns("Nombre").Width = 4665
End If

  
  GridEX1.Columns("Importe_Pago_Soles").Width = 1290
  GridEX1.Columns("Importe_Pago_Soles").Caption = "Importe S/."
  GridEX1.Columns("Importe_Pago_Soles").Format = "###,###.00"
  GridEX1.Columns("Importe_Retencion_Soles").Width = 1290
  GridEX1.Columns("Importe_Retencion_Soles").Caption = "Retenido S/."
  GridEX1.Columns("Importe_Retencion_Soles").Format = "###,###.00"
  GridEX1.Columns("Importe_Pago_Dolares").Width = 1290
  GridEX1.Columns("Importe_Pago_Dolares").Caption = "Importe $/."
  GridEX1.Columns("Importe_Pago_Dolares").Format = "###,###.00"
  GridEX1.Columns("Importe_Retencion_Dolares").Width = 1290
  GridEX1.Columns("Importe_Retencion_Dolares").Caption = "Retenido $/."
  GridEX1.Columns("Importe_Retencion_Dolares").Format = "###,###.00"

GridEX1.DefaultGroupMode = jgexDGMExpanded

GridEX1.BackColorRowGroup = &H80000005

Exit Sub
Resume
errCarga:
    ErrorHandler err, "Carga Grid"
End Sub

Private Sub MuestraSubTotales()

Dim colTemp As JSColumn


GridEX1.GroupFooterStyle = jgexTotalsGroupFooter
Set colTemp = GridEX1.Columns("Fec_Emidoc")
colTemp.AggregateFunction = jgexAggregateNone
colTemp.TotalRowPrefix = "SUB TOTAL "


GridEX1.GroupFooterStyle = jgexTotalsGroupFooter
Set colTemp = GridEX1.Columns("Importe_Pago_Soles")
colTemp.AggregateFunction = jgexSum
colTemp.TotalRowPrefix = ""

GridEX1.GroupFooterStyle = jgexTotalsGroupFooter
Set colTemp = GridEX1.Columns("Importe_Retencion_Soles")
colTemp.AggregateFunction = jgexSum
colTemp.TotalRowPrefix = ""

GridEX1.GroupFooterStyle = jgexTotalsGroupFooter
Set colTemp = GridEX1.Columns("Importe_Pago_Dolares")
colTemp.AggregateFunction = jgexSum
colTemp.TotalRowPrefix = ""

GridEX1.GroupFooterStyle = jgexTotalsGroupFooter
Set colTemp = GridEX1.Columns("Importe_Retencion_Dolares")
colTemp.AggregateFunction = jgexSum
colTemp.TotalRowPrefix = ""

End Sub


Sub Reporte()
On Error GoTo hand
Dim oo As Object, strSubTitle As String, strTitle As String

If GridEX1.RowCount = 0 Then Exit Sub

Set oo = CreateObject("excel.application")

If optDetallado Then
  oo.workbooks.Open vRuta & "\RptCert_Rent_Detallado.XLT"
ElseIf optResumido Then
  oo.workbooks.Open vRuta & "\RptCert_Rent_Totales.XLT"
Else
  oo.workbooks.Open vRuta & "\RptCert_Rent_Cons.XLT"
End If
  
  oo.Visible = True
  oo.DisplayAlerts = False


If strTipo = "R" Then
  strTitle = "TOTAL POR PROVEEDOR RETENIDOS DEL " & txtFec_Ini & " AL " & txtFec_Fin
Else
  strTitle = " DEL " & txtFec_Ini & " AL " & txtFec_Fin
End If
oo.run "reporte", GridEX1.ADORecordset, strTitle

Set oo = Nothing

Exit Sub
hand:
    ErrorHandler err, "GeneraReportes"
    Set oo = Nothing
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
  Call CARGA_GRID
End Sub

Private Sub optComprobante_Click()
  strTipo = "C"
  GridEX1.ClearFields
End Sub

Private Sub optDetallado_Click()
  strTipo = "D"
  GridEX1.ClearFields
End Sub

Private Sub optResumido_Click()
  strTipo = "R"
  GridEX1.ClearFields
End Sub

Private Sub txtCod_TipAne_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cod_TipAnex", "Des_Tipanex", "CN_TipoAnexoContable where ", txtCod_TipAne, txtDes_TipAnex, 1, Me)
End Sub

Private Sub txtDes_TipAne_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    Call Busca_Opcion_Anexo1("Num_Ruc", "Des_Anexo", txtCod_TipAne, txtNum_Ruc, txtDes_TipAne, txtCod_TipAne, 2, Me)
    SendKeys "{TAB}"
  End If
End Sub

Private Sub txtFec_Ini_Change()
  txtFec_Fin = txtFec_Ini
End Sub

Private Sub txtNum_Ruc_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    Call Busca_Opcion_Anexo1("Num_Ruc", "Des_Anexo", txtCod_TipAne, txtNum_Ruc, txtDes_TipAne, txtCod_TipAne, 1, Me)
    SendKeys "{TAB}"
  End If
End Sub

Private Sub txtNum_Ruc_LostFocus()
  If txtNum_Ruc = "" Then strCod_Anxo = ""
End Sub

Sub Genera_Txt()

On Error GoTo hand

Dim lvLinea As String, Rs As New ADODB.Recordset, strSQL As String, strArchivo As String, Retval


lvLinea = ""

strSQL = "Fi_Muestra_Retenciones_TxT '" & txtFec_Ini & "','" & txtFec_Fin & "','" & txtCod_TipAne & "','" & strCod_Anxo & "','" & strTipo & "'"
Set Rs = CargarRecordSetDesconectado(strSQL, cCONNECT)

With Rs
  If Not (.BOF And .EOF) Then
    .MoveFirst
    strArchivo = !Archivo
    Open strArchivo For Output As #1
    Do While Not .EOF
      lvLinea = !Ruc & "|" & !Nombre & "|" & !Apellido_Paterno & "|" & !Apellido_Materno & "|" & !Nombres & "|" & !Serie_Retencion & "|" & !Nro_Retencion & "|" & !Fecha_Emision & "|" & Space(15 - Len(Trim(Str(!Monto_Pago_Retencion)))) & Trim(Str(!Monto_Pago_Retencion)) & "|" & !Tipo_Doc & "|" & !Ser_Docum_Pago & "|" & !Num_Docum_Pago & "|" & !Fecha_Emision_Comp_Pago & "|" & Space(15 - Len(Trim(Str(!Valor_Comp_Pago)))) & Trim(Str(!Valor_Comp_Pago)) & "|"
      Plin lvLinea
      .MoveNext
    Loop
    Close #1
    Retval = Shell("notepad.exe " & strArchivo, 1)
  End If
End With

Set Rs = Nothing
Exit Sub
Resume
hand:
    ErrorHandler err, "Generatxt"
End Sub

Sub Genera_Sunat_Txt()

On Error GoTo hand

Dim lvLinea As String, Rs As New ADODB.Recordset, strSQL As String, strArchivo As String, Retval

lvLinea = ""
strArchivo = DevuelveCampo("Select RTRIM(Num_Ruc) From TG_Empresa", cCONNECT)
strArchivo = String(11 - Len(strArchivo), "0") & strArchivo & "-20-" & Format(txtFec_Ini.Value, "YYYYMMDD") & "-1"
strArchivo = "C:\" & strArchivo & ".txt"

'strSQL = "cn_emite_registro_retenciones_PLE_V5 '','','S','' , '' ,'" & txtFec_Ini.Value & "', Null ,  '',  '', 'S', Null , Null , 'N' , 'N', 'T'"
strSQL = "Cn_Retenciones_PLE_V5 '" & txtFec_Ini.Value & "','" & txtFec_Fin.Value & "'"
Set Rs = CargarRecordSetDesconectado(strSQL, cCONNECT)

With Rs
  If Not (.BOF And .EOF) Then
    .MoveFirst
    Open strArchivo For Output As #1
    Do While Not .EOF
      lvLinea = !LINEA
      Plin lvLinea
      .MoveNext
    Loop
    Close #1
    Retval = Shell("notepad.exe " & strArchivo, 1)
  End If
End With

Set Rs = Nothing
Exit Sub
Resume
hand:
    ErrorHandler err, "Generatxt"
End Sub

Sub Plin(ByVal Text)
If IsNull(Text) Then
       Text = ""
    End If
    Print #1, Text
    iLin = iLin + 1
End Sub

