VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmRegFinanCtaCte 
   BackColor       =   &H80000004&
   Caption         =   "Consulta Cta Cte Financiamientos"
   ClientHeight    =   8565
   ClientLeft      =   75
   ClientTop       =   360
   ClientWidth     =   14175
   Icon            =   "frmRegFinanCtaCte.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8565
   ScaleWidth      =   14175
   Begin VB.Frame frAnal 
      Height          =   1455
      Left            =   4800
      TabIndex        =   32
      Top             =   4200
      Visible         =   0   'False
      Width           =   3855
      Begin VB.OptionButton optRenovados 
         Caption         =   "&Renovados"
         Height          =   375
         Left            =   2400
         TabIndex        =   35
         Top             =   240
         Width           =   1215
      End
      Begin VB.OptionButton optPagados 
         Caption         =   "&Pagados"
         Height          =   375
         Left            =   1200
         TabIndex        =   34
         Top             =   240
         Width           =   975
      End
      Begin VB.OptionButton optTodosAnaliticoPago 
         Caption         =   "&Todos"
         Height          =   375
         Left            =   240
         TabIndex        =   33
         Top             =   240
         Value           =   -1  'True
         Width           =   855
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   420
         Left            =   600
         TabIndex        =   36
         Top             =   840
         Width           =   2490
         _ExtentX        =   4392
         _ExtentY        =   741
         Custom          =   $"frmRegFinanCtaCte.frx":030A
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1200
         ControlHeigth   =   400
         ControlSeparator=   40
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
      Height          =   2205
      Left            =   0
      TabIndex        =   14
      Top             =   0
      Width           =   14160
      Begin VB.OptionButton optTodosDoc 
         Caption         =   "&Todos"
         Height          =   375
         Left            =   240
         TabIndex        =   4
         Top             =   1440
         Width           =   1215
      End
      Begin VB.Frame Frame2 
         Caption         =   "Muestra Totales"
         Height          =   735
         Left            =   9840
         TabIndex        =   28
         Top             =   1320
         Width           =   3975
         Begin VB.CheckBox chkTotalGeneral 
            Caption         =   "Total General"
            Height          =   255
            Left            =   2520
            TabIndex        =   31
            Top             =   360
            Value           =   1  'Checked
            Width           =   1335
         End
         Begin VB.CheckBox chkSubTotal 
            Caption         =   "Sub total"
            Height          =   255
            Left            =   1320
            TabIndex        =   30
            Top             =   360
            Value           =   1  'Checked
            Width           =   975
         End
         Begin VB.CheckBox chkTotal 
            Caption         =   "Total"
            Height          =   255
            Left            =   240
            TabIndex        =   29
            Top             =   360
            Value           =   1  'Checked
            Width           =   735
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Agrupado Por"
         Height          =   735
         Left            =   9840
         TabIndex        =   25
         Top             =   240
         Width           =   2655
         Begin VB.OptionButton optTipoDoc 
            Caption         =   "Tip&o Doc"
            Height          =   375
            Left            =   1320
            TabIndex        =   27
            Top             =   240
            Width           =   975
         End
         Begin VB.OptionButton optBanco 
            Caption         =   "&Banco"
            Height          =   375
            Left            =   120
            TabIndex        =   26
            Top             =   240
            Value           =   -1  'True
            Width           =   1095
         End
      End
      Begin VB.Frame frPendientes 
         Height          =   735
         Left            =   2160
         TabIndex        =   21
         Top             =   720
         Width           =   4335
         Begin VB.OptionButton optTodos 
            Caption         =   "&Todos"
            Height          =   375
            Left            =   3000
            TabIndex        =   24
            Top             =   240
            Width           =   855
         End
         Begin VB.OptionButton optDisponible 
            Caption         =   "&Disponible"
            Height          =   375
            Left            =   120
            TabIndex        =   23
            Top             =   240
            Value           =   -1  'True
            Width           =   1095
         End
         Begin VB.OptionButton optPorDesem 
            Caption         =   "&Por Desembolsar"
            Height          =   375
            Left            =   1320
            TabIndex        =   22
            Top             =   240
            Width           =   1575
         End
      End
      Begin VB.TextBox txtNum_Docum 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   8370
         TabIndex        =   9
         Top             =   1800
         Width           =   1080
      End
      Begin VB.TextBox txtSer_Docum 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   6840
         MaxLength       =   3
         TabIndex        =   8
         Top             =   1800
         Visible         =   0   'False
         Width           =   540
      End
      Begin VB.TextBox txtCod_TipDoc 
         Height          =   285
         Left            =   3600
         MaxLength       =   4
         TabIndex        =   6
         Top             =   1800
         Width           =   480
      End
      Begin VB.TextBox txtDes_TipDoc 
         Height          =   285
         Left            =   4200
         TabIndex        =   7
         Top             =   1800
         Width           =   1905
      End
      Begin VB.TextBox txtBanco_Cod 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   960
         MaxLength       =   11
         TabIndex        =   0
         Top             =   360
         Width           =   630
      End
      Begin VB.TextBox txtBanco_Des 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1680
         MaxLength       =   30
         TabIndex        =   1
         Top             =   360
         Width           =   5490
      End
      Begin VB.OptionButton optDocEspe 
         Caption         =   "&Documento Especifico"
         Height          =   375
         Left            =   240
         TabIndex        =   5
         Top             =   1755
         Width           =   1935
      End
      Begin VB.OptionButton optCancelados 
         Caption         =   "&Cancelados"
         Height          =   375
         Left            =   240
         TabIndex        =   3
         Top             =   1080
         Width           =   1215
      End
      Begin VB.OptionButton optPendientes 
         Caption         =   "&Pendientes"
         Height          =   375
         Left            =   240
         TabIndex        =   2
         Top             =   720
         Value           =   -1  'True
         Width           =   1095
      End
      Begin MSComCtl2.DTPicker txtFec_Ini 
         Height          =   315
         Left            =   8070
         TabIndex        =   10
         Top             =   840
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   61472769
         CurrentDate     =   37543
      End
      Begin MSComCtl2.DTPicker txtFec_Fin 
         Height          =   315
         Left            =   8070
         TabIndex        =   11
         Top             =   1320
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   61472769
         CurrentDate     =   37543
      End
      Begin VB.Label Label5 
         Caption         =   "Tipo Doc :"
         Height          =   255
         Left            =   2760
         TabIndex        =   20
         Top             =   1815
         Width           =   975
      End
      Begin VB.Label Label3 
         Caption         =   "Número :"
         Height          =   195
         Left            =   7680
         TabIndex        =   19
         Tag             =   "Number"
         Top             =   1845
         Width           =   645
      End
      Begin VB.Label Label12 
         Caption         =   "Serie :"
         Height          =   255
         Left            =   6240
         TabIndex        =   18
         Top             =   1815
         Visible         =   0   'False
         Width           =   495
      End
      Begin VB.Label Label4 
         Caption         =   "Banco:"
         Height          =   255
         Left            =   240
         TabIndex        =   17
         Top             =   375
         Width           =   495
      End
      Begin VB.Label Label2 
         Caption         =   "Hasta :"
         Height          =   255
         Left            =   7320
         TabIndex        =   16
         Top             =   1350
         Width           =   615
      End
      Begin VB.Label Label1 
         Caption         =   "Desde :"
         Height          =   255
         Left            =   7320
         TabIndex        =   15
         Top             =   870
         Width           =   615
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2880
      TabIndex        =   12
      Top             =   7920
      Width           =   8640
      _ExtentX        =   15240
      _ExtentY        =   900
      Custom          =   $"frmRegFinanCtaCte.frx":03A3
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1400
      ControlHeigth   =   490
      ControlSeparator=   40
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5580
      Left            =   60
      TabIndex        =   13
      TabStop         =   0   'False
      Top             =   2280
      Width           =   14040
      _ExtentX        =   24765
      _ExtentY        =   9843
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
      RowHeaders      =   -1  'True
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmRegFinanCtaCte.frx":05A2
      Column(2)       =   "frmRegFinanCtaCte.frx":066A
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmRegFinanCtaCte.frx":070E
      FormatStyle(2)  =   "frmRegFinanCtaCte.frx":0846
      FormatStyle(3)  =   "frmRegFinanCtaCte.frx":08F6
      FormatStyle(4)  =   "frmRegFinanCtaCte.frx":09AA
      FormatStyle(5)  =   "frmRegFinanCtaCte.frx":0A82
      FormatStyle(6)  =   "frmRegFinanCtaCte.frx":0B3A
      FormatStyle(7)  =   "frmRegFinanCtaCte.frx":0C1A
      FormatStyle(8)  =   "frmRegFinanCtaCte.frx":0CC6
      ImageCount      =   0
      PrinterProperties=   "frmRegFinanCtaCte.frx":0D76
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   6435
      Top             =   9105
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmRegFinanCtaCte"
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
Dim strSubTitulo As String
Public codigo As String, Descripcion As String, strCod_Anxo_Banco As String


Private Sub Form_Load()
  txtFec_Ini.Value = Date
  txtFec_Fin.Value = Date

  txtFec_Ini.Value = Null
  txtFec_Fin.Value = Null
  iLanguage = CInt(GetSetting("Visuales", "Settings", "Language", "1"))

End Sub

Sub Buscar()

On Error GoTo dprDepurar

Dim sSQL As String
Dim oGroup As GridEX20.JSGroup
Dim oFormat As JSFormatStyle
Dim fmtCon As JSFmtCondition
Dim strFec_Ini As String, strFec_Fin As String, strStatus As String, strPendiente As String

strPendiente = ""

strSubTitulo = ""

If optPendientes Then
  strStatus = "P"
  If optDisponible Then
    strPendiente = "D"
    strSubTitulo = "PENDIENTES DISPONIBLES"
  ElseIf optPorDesem Then
    strPendiente = "P"
    strSubTitulo = "PENDIENTES POR DESEMBOLSAR"
  End If
ElseIf optCancelados Then
  strStatus = "C"
  strSubTitulo = "CANCELADOS DESDE " & txtFec_Ini & " HASTA " & txtFec_Fin
ElseIf optTodosDoc Then
  strStatus = ""
  strSubTitulo = "PENDIENTE Y CANCELADO DESDE " & txtFec_Ini & " HASTA " & txtFec_Fin
Else
  strStatus = "D"
  If txtNum_Docum = "" Then strSubTitulo = txtDes_TipDoc & " DESDE " & txtFec_Ini & " HASTA " & txtFec_Fin
End If

strFec_Ini = IIf(txtFec_Ini <> "null", "'" & txtFec_Ini & "'", "Null")
strFec_Fin = IIf(txtFec_Fin <> "null", "'" & txtFec_Fin & "'", "Null")

sSQL = "Fi_Muestra_Fi_Docum_CtaCte 'P','" & strCod_Anxo_Banco & "','" & txtCod_TipDoc & "','" & txtSer_Docum _
        & "','" & txtNum_Docum & "'," & strFec_Ini & "," & strFec_Fin & ",'" & strStatus & "','" & strPendiente _
        & "','" & IIf(optBanco, "X", "") & "','" & IIf(chkTotal, "X", "") & "','" & IIf(chkSubTotal, "X", "") & "','" & IIf(chkTotalGeneral, "X", "") & "','N'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)

GridEX1.ColumnHeaderHeight = 500

GridEX1.DefaultGroupMode = jgexDGMExpanded
Set oGroup = GridEX1.Groups.Add(GridEX1.Columns("Banco").Index, jgexSortAscending)

GridEX1.Columns("Banco").Visible = False
GridEX1.Columns("Tipo").Visible = False
GridEX1.Columns("Nro_Doc").Width = 1980
GridEX1.Columns("Tip_Doc_Otros").Width = 2160
GridEX1.Columns("Tip_Doc_Otros").Caption = "Tipo Documento"
GridEX1.Columns("Nro_Doc").Caption = "Numero Documento"
GridEX1.Columns("Fec_EmiDoc").Width = 1050
GridEX1.Columns("Fec_EmiDoc").Caption = "Fecha Registro"
GridEX1.Columns("Fec_VenDoc").Width = 1050
GridEX1.Columns("Fec_VenDoc").Caption = "Fecha Vencimiento"
GridEX1.Columns("Fecha_Pago").Width = 1050
GridEX1.Columns("Fec_Prog_Desembolso").Caption = "Fecha Desembolso"
GridEX1.Columns("Fec_Prog_Desembolso").Width = 1050
GridEX1.Columns("Fecha_Pago").Width = 1050
GridEX1.Columns("Fecha_Pago").Caption = "Fecha Pago"
GridEX1.Columns("Cod_Moneda").Width = 800
GridEX1.Columns("Cod_Moneda").Caption = "Moneda"
GridEX1.Columns("Importe_Base").Caption = "Importe Origen"
GridEX1.Columns("Importe_Base").Format = "###,###.00"
GridEX1.Columns("Importe_Cancelado").Width = 1200
GridEX1.Columns("Importe_Cancelado").Caption = "Importe Cancelado"
GridEX1.Columns("Importe_Cancelado").Format = "###,###.00"
GridEX1.Columns("Saldo").Width = 1200
GridEX1.Columns("Saldo").Format = "###,###.00"
 
GridEX1.ContinuousScroll = True

Set fmtCon = GridEX1.FmtConditions.Add(GridEX1.Columns("tipo").Index, jgexEqual, "1")
fmtCon.FormatStyle.BackColor = &HFFFF80

Set fmtCon = GridEX1.FmtConditions.Add(GridEX1.Columns("tipo").Index, jgexEqual, "2")
fmtCon.FormatStyle.BackColor = &HFF8080

Set fmtCon = GridEX1.FmtConditions.Add(GridEX1.Columns("Nro_Doc").Index, jgexEqual, "zzSUB TOT")
fmtCon.FormatStyle.BackColor = &HC0FFFF


Exit Sub
Resume
dprDepurar:

errores err.Number
  
End Sub

Private Sub Form_Unload(Cancel As Integer)
If Not oMDIParent Is Nothing Then oMDIParent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo HandlerError

    Dim Msg As Variant
    
    Select Case ActionName
    
    Case "BUSCAR"
      Buscar
    Case "VERDETALLE"
    
      If GridEX1.RowCount = 0 Then Exit Sub

      With frmRegFinanDetallePago
        .strSQL = "Fi_Muestra_Docum_Pagos '" & GridEX1.Value(GridEX1.Columns("Num_Corre").Index) & "'"
        .Caption = UCase(GridEX1.Value(GridEX1.Columns("Tip_Doc_Otros").Index) & " Nro " & Trim(GridEX1.Value(GridEX1.Columns("Nro_Doc").Index)) & " Del Banco " & GridEX1.Value(GridEX1.Columns("Banco").Index))
        .Buscar
        .Show 1
      End With
    Case "IMPRIMIR"
      Reporte
    Case "IMPANAL"
      FraBuscar.Enabled = False
      GridEX1.Enabled = False
      FunctButt1.Visible = False
      frAnal.Visible = True
      optTodosAnaliticoPago.SetFocus
    Case "RESUMEN"
      Reporte_Resumen
    Case "SALIR"
      Unload Me
    End Select
Exit Sub
Resume
HandlerError:
  errores err.Number
End Sub

Private Sub Reporte_Pago_Analitico()

On Error GoTo Errox
Dim sSQL As String
Dim oo As Object
Dim Ruta As String, strTitulo As String
Dim strFec_Ini As String, strFec_Fin As String, strStatus As String, strPendiente As String, strAnal As String
Dim Rs As New ADODB.Recordset

strPendiente = ""

If optPendientes Then
  strStatus = "P"
  If optDisponible Then
    strPendiente = "D"
    strSubTitulo = "PENDIENTES DISPONIBLES"
  ElseIf optPorDesem Then
    strPendiente = "P"
    strSubTitulo = "PENDIENTES POR DESEMBOLSAR"
  End If
ElseIf optCancelados Then
  strStatus = "C"
  strSubTitulo = "CANCELADOS DESDE " & txtFec_Ini & " HASTA " & txtFec_Fin
ElseIf optTodosDoc Then
  strStatus = ""
  strSubTitulo = "PENDIENTE Y CANCELADO DESDE " & txtFec_Ini & " HASTA " & txtFec_Fin
Else
  strStatus = "D"
  If txtNum_Docum = "" Then strSubTitulo = txtDes_TipDoc & " DESDE " & txtFec_Ini & " HASTA " & txtFec_Fin
End If

If optPagados Then
  strAnal = "N"
  strSubTitulo = strSubTitulo & " PAGADOS"
ElseIf optRenovados Then
  strAnal = "S"
  strSubTitulo = strSubTitulo & " RENOVADOS"
Else
  strAnal = ""
End If

strFec_Ini = IIf(txtFec_Ini <> "null", "'" & txtFec_Ini & "'", "Null")
strFec_Fin = IIf(txtFec_Fin <> "null", "'" & txtFec_Fin & "'", "Null")

sSQL = "Fi_Muestra_Fi_Docum_CtaCte_Analitico_Pagos 'P','" & strCod_Anxo_Banco & "','" & txtCod_TipDoc & "','" & txtSer_Docum _
        & "','" & txtNum_Docum & "'," & strFec_Ini & "," & strFec_Fin & ",'" & strStatus & "','" & strPendiente _
        & "','" & IIf(optBanco, "X", "") & "','" & IIf(chkTotal, "X", "") & "','" & IIf(chkSubTotal, "X", "") & "','" _
        & IIf(chkTotalGeneral, "X", "") & "','" & strAnal & "'"
        
Screen.MousePointer = vbHourglass

Set Rs = CargarRecordSetDesconectado(sSQL, cCONNECT)

If Not (Rs.BOF Or Rs.EOF) Then
  Ruta = vRuta & "\RptCuentasCorrientes_Finan_Detallado.XLT"
  
  Set oo = CreateObject("excel.application")
  oo.Workbooks.Open Ruta
  oo.Visible = True
  oo.DisplayAlerts = False
  
  oo.Run "Reporte", Rs, strSubTitulo
  Set oo = Nothing
  Screen.MousePointer = vbDefault
Else
  Screen.MousePointer = vbDefault
  MsgBox "No hay registros ha imprimir", vbInformation, "AVISO"
End If


Exit Sub

Errox:
    Screen.MousePointer = vbDefault
    errores err.Number
    GridEX1.Redraw = True
End Sub
Private Sub Reporte()

On Error GoTo Errox
Dim sSQL As String
Dim oo As Object
Dim Ruta As String, strTitulo As String

Ruta = vRuta & "\RptCuentasCorrientes_Finan.XLT"

Set oo = CreateObject("excel.application")
oo.Workbooks.Open Ruta
oo.Visible = True
oo.DisplayAlerts = False

oo.Run "Reporte", GridEX1.ADORecordset, strSubTitulo

Set oo = Nothing

Exit Sub

Errox:
    errores err.Number
    GridEX1.Redraw = True
End Sub

Private Sub Reporte_Resumen()

On Error GoTo Errox
Dim sSQL As String
Dim oo As Object
Dim Ruta As String, strTitulo As String, Rs As New ADODB.Recordset
Dim strFec_Ini As String, strFec_Fin As String, strStatus As String, strPendiente As String

strPendiente = ""

strSubTitulo = ""

If optPendientes Then
  strStatus = "P"
  If optDisponible Then
    strPendiente = "D"
    strSubTitulo = "PENDIENTES DISPONIBLES"
  ElseIf optPorDesem Then
    strPendiente = "P"
    strSubTitulo = "PENDIENTES POR DESEMBOLSAR"
  End If
ElseIf optCancelados Then
  strStatus = "C"
  strSubTitulo = "CANCELADOS DESDE HASTA " & txtFec_Fin
ElseIf optTodosDoc Then
  strStatus = ""
  strSubTitulo = "PENDIENTE Y CANCELADO HASTA " & txtFec_Fin
Else
  strStatus = "D"
  If txtNum_Docum = "" Then strSubTitulo = txtDes_TipDoc & " HASTA " & txtFec_Fin
End If

strFec_Ini = IIf(txtFec_Ini <> "null", "'" & txtFec_Ini & "'", "Null")
strFec_Fin = IIf(txtFec_Fin <> "null", "'" & txtFec_Fin & "'", "Null")

sSQL = "Fi_Muestra_Fi_Docum_CtaCte_Resumen 'P','" & strCod_Anxo_Banco & "','" & txtCod_TipDoc & "','" & txtSer_Docum _
        & "','" & txtNum_Docum & "'," & strFec_Ini & "," & strFec_Fin & ",'" & strStatus & "','" & strPendiente _
        & "','" & IIf(optBanco, "X", "") & "','" & IIf(chkTotal, "X", "") & "','" & IIf(chkSubTotal, "X", "") & "','" & IIf(chkTotalGeneral, "X", "") & "','S'"

Set Rs = CargarRecordSetDesconectado(sSQL, cCONNECT)

If Not (Rs.BOF Or Rs.EOF) Then

  Ruta = vRuta & "\RptCuentasCorrientes_Finan_Col.XLT"
  
  Set oo = CreateObject("excel.application")
  oo.Workbooks.Open Ruta
  oo.Visible = True
  oo.DisplayAlerts = False
  
  oo.Run "Reporte", Rs, strSubTitulo
  
  Set oo = Nothing
  
Else

  Screen.MousePointer = vbDefault
  MsgBox "No hay registros ha imprimir", vbInformation, "AVISO"
  
End If


Exit Sub

Errox:
    errores err.Number
    GridEX1.Redraw = True
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case Is = "ACEPTAR"
  Reporte_Pago_Analitico
  Call FunctButt2_ActionClick(0, 0, "CANCELAR")
Case Is = "CANCELAR"
  FraBuscar.Enabled = True
  GridEX1.Enabled = True
  FunctButt1.Visible = True
  frAnal.Visible = False
End Select
End Sub

Private Sub optCancelados_Click()
  frPendientes.Visible = False
End Sub

Private Sub optDocEspe_Click()
  frPendientes.Visible = False
End Sub

Private Sub optPendientes_Click()
  frPendientes.Visible = True
End Sub

Private Sub optTodosDoc_Click()
  frPendientes.Visible = False
End Sub

Private Sub txtBanco_Cod_Change()
  If txtBanco_Cod = "" Then strCod_Anxo_Banco = ""
End Sub

Private Sub txtBanco_Cod_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion_Anexo_Banco("Num_Ruc", "", "", txtBanco_Cod, txtBanco_Des, 1, Me)
End Sub

Private Sub txtBanco_Des_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion_Anexo_Banco("Num_Ruc", "", "", txtBanco_Cod, txtBanco_Des, 1, Me)
End Sub

Private Sub txtCod_TipDoc_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cod_TipDoc_Otros", "Des_TipDoc_Otros", "FI_TipDocum_Otros where ", txtCod_TipDoc, txtDes_TipDoc, 1, Me)
End Sub

Private Sub txtDes_TipDoc_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cod_TipDoc_Otros", "Des_TipDoc_Otros", "FI_TipDocum_Otros where ", txtCod_TipDoc, txtDes_TipDoc, 2, Me)
End Sub

Private Sub txtFec_Ini_Change()
  GridEX1.ClearFields
  txtFec_Fin.Value = txtFec_Ini.Value
End Sub

Private Sub txtNum_Docum_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Ser_Docum_Otros", "Num_Docum_Otros", "fi_docum where Cod_TipDoc_Otros = '" & txtCod_TipDoc & "' and cod_tipanex = 'P' and Cod_Anxo like '%" & strCod_Anxo_Banco & "%' and ", txtSer_Docum, txtNum_Docum, 2, Me)
End Sub

Private Sub txtNum_Docum_LostFocus()
  'txtNum_Docum = Format(txtNum_Docum, "00000000")
End Sub

Private Sub txtSer_Docum_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtSer_Docum_LostFocus()
  'txtSer_Docum = Format(txtSer_Docum, "000")
End Sub
