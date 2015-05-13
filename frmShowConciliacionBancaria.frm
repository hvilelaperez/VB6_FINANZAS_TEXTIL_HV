VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "gridex20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmShowConciliacionBancaria 
   Caption         =   "Conciliación Bancaria"
   ClientHeight    =   8385
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10830
   LinkTopic       =   "Form1"
   ScaleHeight     =   8385
   ScaleWidth      =   10830
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraCambiarStatus 
      Caption         =   "Elija Nuevo Estado"
      Height          =   2925
      Left            =   3713
      TabIndex        =   14
      Top             =   4650
      Visible         =   0   'False
      Width           =   3405
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   510
         Left            =   510
         TabIndex        =   9
         Top             =   2100
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmShowConciliacionBancaria.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin GridEX20.GridEX GridEX2 
         Height          =   1830
         Left            =   105
         TabIndex        =   8
         Top             =   225
         Width           =   3150
         _ExtentX        =   5556
         _ExtentY        =   3228
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         BackColorBkg    =   -2147483624
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmShowConciliacionBancaria.frx":0096
         FormatStyle(2)  =   "frmShowConciliacionBancaria.frx":01CE
         FormatStyle(3)  =   "frmShowConciliacionBancaria.frx":027E
         FormatStyle(4)  =   "frmShowConciliacionBancaria.frx":0332
         FormatStyle(5)  =   "frmShowConciliacionBancaria.frx":040A
         FormatStyle(6)  =   "frmShowConciliacionBancaria.frx":04C2
         FormatStyle(7)  =   "frmShowConciliacionBancaria.frx":05A2
         ImageCount      =   0
         PrinterProperties=   "frmShowConciliacionBancaria.frx":05C2
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Argumentos de Búsqueda"
      Height          =   1395
      Left            =   45
      TabIndex        =   10
      Top             =   0
      Width           =   10725
      Begin VB.CommandButton cmdBuscar 
         Caption         =   "Buscar"
         Height          =   450
         Left            =   8505
         TabIndex        =   5
         Top             =   300
         Width           =   1515
      End
      Begin VB.TextBox txtBanco_Des 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1845
         MaxLength       =   30
         TabIndex        =   1
         Top             =   210
         Width           =   5295
      End
      Begin VB.TextBox txtBanco_Cod 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1005
         MaxLength       =   11
         TabIndex        =   0
         Top             =   210
         Width           =   720
      End
      Begin VB.TextBox txtCuenta_Des 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1845
         MaxLength       =   30
         TabIndex        =   3
         Top             =   570
         Width           =   5295
      End
      Begin VB.TextBox txtCuenta_Cod 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1005
         MaxLength       =   11
         TabIndex        =   2
         Top             =   570
         Width           =   720
      End
      Begin MSComCtl2.DTPicker dtpFecha 
         Height          =   315
         Left            =   1005
         TabIndex        =   4
         Top             =   945
         Width           =   1410
         _ExtentX        =   2487
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "MM / yyyy"
         Format          =   38600707
         CurrentDate     =   37543
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Banco :"
         Height          =   195
         Left            =   120
         TabIndex        =   13
         Top             =   255
         Width           =   555
      End
      Begin VB.Label Label1 
         Caption         =   "Mes / Año :"
         Height          =   255
         Left            =   120
         TabIndex        =   12
         Top             =   1005
         Width           =   1050
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta :"
         Height          =   195
         Left            =   105
         TabIndex        =   11
         Top             =   615
         Width           =   600
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6045
      Left            =   45
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   1440
      Width           =   10710
      _ExtentX        =   18891
      _ExtentY        =   10663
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
      Column(1)       =   "frmShowConciliacionBancaria.frx":079A
      Column(2)       =   "frmShowConciliacionBancaria.frx":0862
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmShowConciliacionBancaria.frx":0906
      FormatStyle(2)  =   "frmShowConciliacionBancaria.frx":0A3E
      FormatStyle(3)  =   "frmShowConciliacionBancaria.frx":0AEE
      FormatStyle(4)  =   "frmShowConciliacionBancaria.frx":0BA2
      FormatStyle(5)  =   "frmShowConciliacionBancaria.frx":0C7A
      FormatStyle(6)  =   "frmShowConciliacionBancaria.frx":0D32
      FormatStyle(7)  =   "frmShowConciliacionBancaria.frx":0E12
      FormatStyle(8)  =   "frmShowConciliacionBancaria.frx":0EBE
      ImageCount      =   0
      PrinterProperties=   "frmShowConciliacionBancaria.frx":0F6E
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   23
      TabIndex        =   7
      Top             =   7605
      Width           =   10785
      _ExtentX        =   19024
      _ExtentY        =   1191
      Custom          =   $"frmShowConciliacionBancaria.frx":1146
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1500
      ControlHeigth   =   650
      ControlSeparator=   40
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   7875
      Top             =   7800
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmShowConciliacionBancaria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim vControl As Long
Public Codigo As String
Public DESCRIPCION As String
Public TipoAdd As String

Private Sub cmdBuscar_Click()
    Buscar
End Sub

Private Sub Form_Load()
    dtpFecha = Date
'    FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name) & "/SALIR"
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "GENERAR"
            Generar
        Case "CAMBIARESTADO"
            Cargar_Estados
            Me.fraCambiarStatus.Visible = True
        Case "IMPRIMIR"
            Imprimir
        Case "IMPRIMCB"
            ImprimirConcCTOB
        Case "CIERRE"
            CerrarPeriodo
        Case "ACUMSALDOS"
            AcumuladorSaldos
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub Imprimir()
Dim oo As Object
Dim sAno As String
Dim sMes As String

sAno = Year(dtpFecha.Value)
sMes = StrZero(Month(dtpFecha.Value), 2)


On Error GoTo ErrorImpresion
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptConcilBancaria.xlt"
    oo.Visible = True
    oo.Run "reporte", Trim(txtBanco_Cod), Trim(txtCuenta_Cod), sAno, sMes, cCONNECT
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion" & err.Description, vbCritical, "Impresion"
End Sub

Private Sub ImprimirConcCTOB()
Dim oo As Object
Dim sAno As String
Dim sMes As String

sAno = Year(dtpFecha.Value)
sMes = StrZero(Month(dtpFecha.Value), 2)


On Error GoTo ErrorImpresion
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptConcilBancariaCTOB.xlt"
    oo.Visible = True
    oo.Run "reporte", Trim(txtBanco_Cod), Trim(txtCuenta_Cod), sAno, sMes, cCONNECT
    Set oo = Nothing
    Exit Sub
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion" & err.Description, vbCritical, "Impresion"
End Sub

Private Sub CambiarEstado()
On Error GoTo errx
Dim sSQl As String
Dim sFlg_Status As String

sFlg_Status = GridEX2.Value(GridEX2.Columns("FLG_STATUS_CONCILIACION").Index)

sSQl = "CN_Conciliacion_Cambiar_Status $,'$'"
sSQl = VBsprintf(sSQl, vControl, sFlg_Status)

ExecuteCommandSQL cCONNECT, sSQl
Mensaje kMESSAGE_INF_PROCESS_SATISFACTO
Me.fraCambiarStatus.Visible = False
Buscar

Exit Sub
errx:
    errores err.Number
End Sub

Sub Cargar_Estados()
On Error GoTo ErrCargaGrid
Dim vBookmark As Variant
Dim flg_Status  As String
Dim strSQL As String

    flg_Status = GridEX1.Value(GridEX1.Columns("flg_status").Index)
    vControl = GridEX1.Value(GridEX1.Columns("Control").Index)
    
    strSQL = "select * from CN_Status_Conciliacion where flg_Status_conciliacion NOT IN ('" & flg_Status & "')"
    vBookmark = GridEX2.Row
    GridEX2.ClearFields
    
    Set GridEX2.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    GridEX2.Columns("FLG_STATUS_CONCILIACION").Caption = "Codigo"
    GridEX2.Columns("DES_STATUS_CONCILIACION").Caption = "Descripcion"
    GridEX2.Columns("FLG_STATUS_CONCILIACION").Width = 1150
    GridEX2.Columns("DES_STATUS_CONCILIACION").Width = 2350
    GridEX2.Row = vBookmark
    GridEX2.ContinuousScroll = True
    
    GridEX2.FrozenColumns = 1
    
    
    Call GridEX2.Find(GridEX2.Columns("FLG_STATUS_CONCILIACION").Index, jgexEqual, RTrim(flg_Status))

    
Exit Sub
ErrCargaGrid:
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            CambiarEstado
        Case "CANCELAR"
            Me.fraCambiarStatus.Visible = False
    End Select
End Sub

Public Sub Buscar()
On Error GoTo dprDepurar

Dim sSQl As String
Dim sAno As String
Dim sMes As String

sAno = Year(dtpFecha.Value)
sMes = StrZero(Month(dtpFecha.Value), 2)

sSQl = "CN_Conciliacion_Muestra_Historico_Cheques '" & txtBanco_Cod & "','" & txtCuenta_Cod & "','" & sAno & "','" & sMes & "'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQl, cCONNECT)
SeteaGrid1
GridEX1.ContinuousScroll = True

Exit Sub

dprDepurar:

errores err.Number
  
End Sub


Private Sub SeteaGrid1()
GridEX1.Columns("Control").Width = 480
GridEX1.Columns("Num_Transaccion").Width = 570
GridEX1.Columns("Secuencia").Width = 390
GridEX1.Columns("Ser_Cheque").Width = 360
GridEX1.Columns("Num_Cheque").Width = 1545
GridEX1.Columns("Importe").Width = 1035
GridEX1.Columns("Glosa").Width = 2970
GridEX1.Columns("Glosa_Emision_Cheque").Width = 1905
GridEX1.Columns("flg_status").Width = 375
GridEX1.Columns("Des_Status_Conciliacion").Width = 1500
GridEX1.Columns("Num_Ruc").Width = 1290
GridEX1.Columns("Fec_Conciliacion").Width = 1290
GridEX1.Columns("Fec_Operacion").Width = 1200
GridEX1.Columns("Cod_TipAnex").Width = 120
GridEX1.Columns("Cod_Anxo").Width = 120
GridEX1.Columns("Des_Anexo").Width = 1785
GridEX1.Columns("Flg_Debe_Haber").Width = 255
GridEX1.Columns("Control").Caption = "Control"
GridEX1.Columns("Num_Transaccion").Caption = "Num_Transaccion"
GridEX1.Columns("Secuencia").Caption = "Secuencia"
GridEX1.Columns("Ser_Cheque").Caption = "Ser_Cheque"
GridEX1.Columns("Num_Cheque").Caption = "Num_Cheque"
GridEX1.Columns("Importe").Caption = "Importe"
GridEX1.Columns("Glosa").Caption = "Glosa"
GridEX1.Columns("Glosa_Emision_Cheque").Caption = "Glosa_Emision_Cheque"
GridEX1.Columns("flg_status").Caption = "flg_status"
GridEX1.Columns("Des_Status_Conciliacion").Caption = "Des_Status_Conciliacion"
GridEX1.Columns("Num_Ruc").Caption = "Num_Ruc"
GridEX1.Columns("Fec_Conciliacion").Caption = "Fec_Conciliacion"
GridEX1.Columns("Fec_Operacion").Caption = "Fec_Operacion"
GridEX1.Columns("Cod_TipAnex").Caption = "Cod_TipAnex"
GridEX1.Columns("Cod_Anxo").Caption = "Cod_Anxo"
GridEX1.Columns("Des_Anexo").Caption = "Des_Anexo"
GridEX1.Columns("Flg_Debe_Haber").Caption = "Flg_Debe_Haber"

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

Private Sub txtBanco_Cod_KeyPress(KeyAscii As Integer)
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
  If KeyAscii = 13 Then
    txtCuenta_Cod = Format(txtCuenta_Cod, "000")
    Call Busca_Opcion_Cuenta("Sec_Cuenta_Banco", "cod_cuenta", "Tg_Bancos_Cuentas where Cod_Banco ='" & txtBanco_Cod.Text & "' and ", txtCuenta_Cod, txtCuenta_Des, 1, Me)
  End If
End Sub

Private Sub txtCuenta_Cod_LostFocus()
  txtCuenta_Cod = Format(txtCuenta_Cod, "000")
End Sub

Private Sub txtCuenta_Des_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion_Cuenta("Sec_Cuenta_Banco", "cod_cuenta", "Tg_Bancos_Cuentas where Cod_Banco ='" & txtBanco_Cod & "' and ", txtCuenta_Cod, txtCuenta_Des, 2, Me)
End Sub



Private Sub CerrarPeriodo()
On Error GoTo errx
Dim sSQl As String
Dim vResp As Variant
Dim sAno As String
Dim sPeriodo As String

sAno = Year(dtpFecha.Value)
sPeriodo = StrZero(Month(dtpFecha.Value), 2)

vResp = MsgBox("Confirma el Cierre del Período ? ", vbYesNo + vbQuestion, "Confirmar Proceso")
If vResp = vbNo Then Exit Sub

sSQl = "FI_Cerrar_Periodo_Bancario_Banco_CtaCte  '$','$', '$','$'"
sSQl = VBsprintf(sSQl, txtBanco_Cod, _
        txtCuenta_Cod, _
        sAno, sPeriodo)

ExecuteCommandSQL cCONNECT, sSQl
Mensaje kMESSAGE_INF_PROCESS_SATISFACTO
Buscar


Exit Sub
errx:
    errores err.Number
End Sub

Private Sub Generar()
On Error GoTo errx
Dim sSQl As String
Dim vResp As Variant
Dim sAno As String
Dim sPeriodo As String

sAno = Year(dtpFecha.Value)
sPeriodo = StrZero(Month(dtpFecha.Value), 2)

vResp = MsgBox("Confirma Generación de Histórico de Cheques ? ", vbYesNo + vbQuestion, "Confirmar Proceso")
If vResp = vbNo Then Exit Sub

sSQl = "CN_Conciliacion_Generacion_Historico_Cheques  '$','$', '$','$'"
sSQl = VBsprintf(sSQl, txtBanco_Cod, _
        txtCuenta_Cod, _
        sAno, sPeriodo)

ExecuteCommandSQL cCONNECT, sSQl
Mensaje kMESSAGE_INF_PROCESS_SATISFACTO
Buscar


Exit Sub
errx:
    errores err.Number
End Sub

Private Sub AcumuladorSaldos()
On Error GoTo errx
Dim sSQl As String
Dim vResp As Variant
Dim sAno As String
Dim sPeriodo As String

sAno = Year(dtpFecha.Value)
sPeriodo = StrZero(Month(dtpFecha.Value), 2)

vResp = MsgBox("Confirma Recálculo de Acumulador de Saldos ? ", vbYesNo + vbQuestion, "Confirmar Proceso")
If vResp = vbNo Then Exit Sub

sSQl = "FI_Recalcula_Acumulado_Diario_Bancario  '$','$'"
sSQl = VBsprintf(sSQl, sAno, sPeriodo)

ExecuteCommandSQL cCONNECT, sSQl

sSQl = "FI_Recalcula_Acumulado_Diario_Contable  '$','$'"
sSQl = VBsprintf(sSQl, sAno, sPeriodo)

ExecuteCommandSQL cCONNECT, sSQl


Mensaje kMESSAGE_INF_PROCESS_SATISFACTO

Buscar


Exit Sub
errx:
    errores err.Number
End Sub


