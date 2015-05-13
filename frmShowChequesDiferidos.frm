VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmShowChequesDiferidos 
   Caption         =   "Cheques Diferidos"
   ClientHeight    =   8565
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11415
   LinkTopic       =   "Form1"
   ScaleHeight     =   8565
   ScaleWidth      =   11415
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraProcesaDiferido 
      Caption         =   "Procesar Diferido"
      Height          =   2265
      Left            =   3547
      TabIndex        =   12
      Top             =   4710
      Visible         =   0   'False
      Width           =   4320
      Begin VB.TextBox txtTipo_Cambio_Otros 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2865
         TabIndex        =   14
         Text            =   "0"
         Top             =   1005
         Width           =   1185
      End
      Begin VB.TextBox txtTipo_Cambio 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2865
         TabIndex        =   13
         Text            =   "0"
         Top             =   630
         Width           =   1185
      End
      Begin MSComCtl2.DTPicker dtpFec_CobroPrevista 
         Height          =   315
         Left            =   945
         TabIndex        =   15
         Top             =   285
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         _Version        =   393216
         Format          =   61603841
         CurrentDate     =   37543
      End
      Begin FunctionsButtons.FunctButt FuncConciliacion 
         Height          =   510
         Left            =   960
         TabIndex        =   16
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
         Caption         =   "Desde :"
         Height          =   255
         Left            =   195
         TabIndex        =   19
         Top             =   315
         Width           =   615
      End
      Begin VB.Label Label11 
         Caption         =   "Tipo de Cambio Otra Moneda a $"
         Height          =   225
         Left            =   180
         TabIndex        =   18
         Tag             =   "Anexo Type"
         Top             =   1065
         Width           =   2610
      End
      Begin VB.Label Label13 
         Caption         =   "Tipo de Cambio $ a S/.:"
         Height          =   225
         Left            =   180
         TabIndex        =   17
         Tag             =   "Anexo Type"
         Top             =   690
         Width           =   1800
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Argumentos de Búsqueda"
      Height          =   1080
      Left            =   105
      TabIndex        =   2
      Top             =   60
      Width           =   11325
      Begin VB.OptionButton optFec_CobroPrevista 
         Caption         =   "Fecha Cobro Prevista"
         Height          =   195
         Left            =   150
         TabIndex        =   7
         Top             =   720
         Value           =   -1  'True
         Width           =   1905
      End
      Begin VB.OptionButton optFec_Emision 
         Caption         =   "Fecha Emisión"
         Height          =   195
         Left            =   150
         TabIndex        =   6
         Top             =   330
         Width           =   1380
      End
      Begin MSComCtl2.DTPicker txtFec_Ini 
         Height          =   315
         Left            =   2085
         TabIndex        =   3
         Top             =   270
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         _Version        =   393216
         Format          =   61603841
         CurrentDate     =   37543
      End
      Begin MSComCtl2.DTPicker txtFec_Fin 
         Height          =   315
         Left            =   4260
         TabIndex        =   4
         Top             =   270
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         _Version        =   393216
         Format          =   61603841
         CurrentDate     =   37543
      End
      Begin MSComCtl2.DTPicker txtFec_PrevistaIni 
         Height          =   315
         Left            =   2085
         TabIndex        =   8
         Top             =   690
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         _Version        =   393216
         Format          =   61603841
         CurrentDate     =   37543
      End
      Begin MSComCtl2.DTPicker txtFec_PrevistaFin 
         Height          =   315
         Left            =   4260
         TabIndex        =   9
         Top             =   690
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         _Version        =   393216
         Format          =   61603841
         CurrentDate     =   37543
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   9480
         TabIndex        =   11
         Top             =   345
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
      Begin VB.Label Label1 
         Caption         =   "Hasta :"
         Height          =   255
         Left            =   3630
         TabIndex        =   10
         Top             =   720
         Width           =   615
      End
      Begin VB.Label Label2 
         Caption         =   "Hasta :"
         Height          =   255
         Left            =   3630
         TabIndex        =   5
         Top             =   300
         Width           =   615
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   720
      Left            =   3772
      TabIndex        =   0
      Top             =   7575
      Width           =   3870
      _ExtentX        =   6826
      _ExtentY        =   1270
      Custom          =   $"frmShowChequesDiferidos.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1200
      ControlHeigth   =   700
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6180
      Left            =   120
      TabIndex        =   1
      Top             =   1230
      Width           =   11295
      _ExtentX        =   19923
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
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmShowChequesDiferidos.frx":00F1
      Column(2)       =   "frmShowChequesDiferidos.frx":01B9
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmShowChequesDiferidos.frx":025D
      FormatStyle(2)  =   "frmShowChequesDiferidos.frx":0395
      FormatStyle(3)  =   "frmShowChequesDiferidos.frx":0445
      FormatStyle(4)  =   "frmShowChequesDiferidos.frx":04F9
      FormatStyle(5)  =   "frmShowChequesDiferidos.frx":05D1
      FormatStyle(6)  =   "frmShowChequesDiferidos.frx":0689
      FormatStyle(7)  =   "frmShowChequesDiferidos.frx":0769
      FormatStyle(8)  =   "frmShowChequesDiferidos.frx":0815
      ImageCount      =   0
      PrinterProperties=   "frmShowChequesDiferidos.frx":08C5
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   315
      Top             =   7905
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmShowChequesDiferidos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub dtpFec_CobroPrevista_CallbackKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer, ByVal CallbackField As String, CallbackDate As Date)
    If KeyCode = vbKeyReturn Then
        txtTipo_Cambio.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_venta ('" & dtpFec_CobroPrevista.Value & "','')", cCONNECT)
        txtTipo_Cambio_Otros.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_venta ('" & dtpFec_CobroPrevista.Value & "','EUR')", cCONNECT)
    End If
End Sub

Private Sub dtpFec_CobroPrevista_Change()
        txtTipo_Cambio.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_venta ('" & dtpFec_CobroPrevista.Value & "','')", cCONNECT)
        txtTipo_Cambio_Otros.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_venta ('" & dtpFec_CobroPrevista.Value & "','EUR')", cCONNECT)
End Sub

Private Sub dtpFec_CobroPrevista_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtTipo_Cambio.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_venta ('" & dtpFec_CobroPrevista.Value & "','')", cCONNECT)
        txtTipo_Cambio_Otros.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_venta ('" & dtpFec_CobroPrevista.Value & "','EUR')", cCONNECT)
    End If

End Sub

Private Sub dtpFec_CobroPrevista_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        txtTipo_Cambio.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_venta ('" & dtpFec_CobroPrevista.Value & "','')", cCONNECT)
        txtTipo_Cambio_Otros.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_venta ('" & dtpFec_CobroPrevista.Value & "','EUR')", cCONNECT)
    End If
End Sub

Private Sub Form_Load()
    txtFec_Ini.Value = Date
    txtFec_Fin.Value = Date
    dtpFec_CobroPrevista.Value = Date
    txtTipo_Cambio.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_venta ('" & dtpFec_CobroPrevista.Value & "','')", cCONNECT)
    txtTipo_Cambio_Otros.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_venta ('" & dtpFec_CobroPrevista.Value & "','EUR')", cCONNECT)
    
    txtFec_PrevistaIni.Value = Date
    txtFec_PrevistaFin.Value = Date
End Sub

Private Sub FuncConciliacion_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            ProcesarDiferido
        Case "CANCELAR"
            Me.fraProcesaDiferido.Visible = False
    End Select
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Buscar
End Sub


Sub Buscar()

On Error GoTo dprDepurar

Dim sSQL As String

If optFec_Emision Then
    sSQL = "FI_Muestra_Cheques_Diferidos '1', '" & txtFec_Ini.Value & "','" & txtFec_Fin.Value & "'"
Else
    sSQL = "FI_Muestra_Cheques_Diferidos '2', '" & txtFec_PrevistaIni.Value & "','" & txtFec_PrevistaFin.Value & "'"
End If

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)

GridEX1.Columns("Fec_CobroPrevista").Width = 1200
GridEX1.Columns("Fec_operacion").Width = 1200
GridEX1.Columns("Sec_Operacion").Width = 500
GridEX1.Columns("Sec_Operacion").Caption = "Secu."
GridEX1.Columns("Anexo").Width = 600
GridEX1.Columns("Anexo_Contable").Width = 2970
GridEX1.Columns("cod_Moneda").Width = 650
GridEX1.Columns("Glosa_Emision_Cheque").Width = 2100
GridEX1.Columns("Glosa_Emision_Cheque").Caption = "Beneficiario"
GridEX1.Columns("Importe").Width = 1100
GridEX1.Columns("num_transaccion").Width = 800
GridEX1.Columns("num_transaccion").Caption = "Transacc"
GridEX1.Columns("cod_Moneda").Caption = "Moneda"
GridEX1.Columns("Glosa_Adicional").Width = 1800

GridEX1.ContinuousScroll = True

Exit Sub

dprDepurar:

errores Err.Number
  
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "PROCESARDIFERIDO"
            Me.fraProcesaDiferido.Visible = True
        Case "REVERTIRDIFERIDO"
            RevertirDiferido
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub ProcesarDiferido()
On Error GoTo errx
Dim sSQL As String

sSQL = "FI_Procesa_ChequesDiferidos_Movimientos1 $,$,$"
sSQL = VBsprintf(sSQL, GridEX1.Value(GridEX1.Columns("num_transaccion").Index), txtTipo_Cambio.Text, txtTipo_Cambio_Otros.Text)
ExecuteCommandSQL cCONNECT, sSQL

MsgBox "Proceso Culminó satisfactoriamente", vbOKOnly, "Mensaje"

Me.fraProcesaDiferido.Visible = False

Buscar

errx:
Exit Sub
    errores Err.Number
End Sub

Private Sub RevertirDiferido()
On Error GoTo errx
Dim sSQL As String

sSQL = "FI_Revierte_ChequesDiferidos_Movimientos1 $"
sSQL = VBsprintf(sSQL, GridEX1.Value(GridEX1.Columns("num_transaccion").Index))
ExecuteCommandSQL cCONNECT, sSQL

MsgBox "Proceso Culminó satisfactoriamente", vbOKOnly, "Mensaje"

Buscar
errx:
Exit Sub
    errores Err.Number
End Sub

