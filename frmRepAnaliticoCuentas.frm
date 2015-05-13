VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmRepAnaliticoCuentas 
   BackColor       =   &H80000000&
   Caption         =   "Reporte Analitico de Cuentas (Finanzas)"
   ClientHeight    =   8865
   ClientLeft      =   645
   ClientTop       =   1770
   ClientWidth     =   14205
   Icon            =   "frmRepAnaliticoCuentas.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   8865
   ScaleWidth      =   14205
   Begin VB.Frame FraBuscar 
      Caption         =   "Argumentos de Registro"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   885
      Left            =   0
      TabIndex        =   2
      Top             =   120
      Width           =   14160
      Begin VB.TextBox txtCuenta_Cod 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   960
         MaxLength       =   11
         TabIndex        =   10
         Top             =   353
         Width           =   1080
      End
      Begin VB.TextBox txtCuenta_Des 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2175
         MaxLength       =   30
         TabIndex        =   9
         Top             =   353
         Width           =   2970
      End
      Begin MSComCtl2.DTPicker txtFec_Ini 
         Height          =   315
         Left            =   6630
         TabIndex        =   3
         Top             =   338
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         _Version        =   393216
         Format          =   23920641
         CurrentDate     =   37543
      End
      Begin MSComCtl2.DTPicker txtFec_Fin 
         Height          =   315
         Left            =   9150
         TabIndex        =   4
         Top             =   338
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         _Version        =   393216
         Format          =   23920641
         CurrentDate     =   37543
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   12360
         TabIndex        =   7
         Top             =   240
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
      Begin VB.Label Label26 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta :"
         Height          =   195
         Left            =   240
         TabIndex        =   8
         Top             =   398
         Width           =   600
      End
      Begin VB.Label Label2 
         Caption         =   "Hasta :"
         Height          =   255
         Left            =   8400
         TabIndex        =   6
         Top             =   368
         Width           =   615
      End
      Begin VB.Label Label1 
         Caption         =   "Desde :"
         Height          =   255
         Left            =   5880
         TabIndex        =   5
         Top             =   368
         Width           =   615
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   5857
      TabIndex        =   1
      Top             =   8040
      Width           =   2490
      _ExtentX        =   4392
      _ExtentY        =   1191
      Custom          =   "0~0~IMPRIMIR~True~True~&Imprimir~0~0~~~0~True~False~&Imprimir~~1~0~SALIR~True~True~&Salir~1~0~3~~0~False~False~&Salir~"
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1200
      ControlHeigth   =   650
      ControlSeparator=   40
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6900
      Left            =   60
      TabIndex        =   0
      Top             =   1080
      Width           =   14040
      _ExtentX        =   24765
      _ExtentY        =   12171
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
      Column(1)       =   "frmRepAnaliticoCuentas.frx":030A
      Column(2)       =   "frmRepAnaliticoCuentas.frx":03D2
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmRepAnaliticoCuentas.frx":0476
      FormatStyle(2)  =   "frmRepAnaliticoCuentas.frx":05AE
      FormatStyle(3)  =   "frmRepAnaliticoCuentas.frx":065E
      FormatStyle(4)  =   "frmRepAnaliticoCuentas.frx":0712
      FormatStyle(5)  =   "frmRepAnaliticoCuentas.frx":07EA
      FormatStyle(6)  =   "frmRepAnaliticoCuentas.frx":08A2
      FormatStyle(7)  =   "frmRepAnaliticoCuentas.frx":0982
      FormatStyle(8)  =   "frmRepAnaliticoCuentas.frx":0A2E
      ImageCount      =   0
      PrinterProperties=   "frmRepAnaliticoCuentas.frx":0ADE
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   6435
      Top             =   9105
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmRepAnaliticoCuentas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public codigo As String, Descripcion As String

Private Sub Form_Load()

  txtFec_Ini.Value = Date
  txtFec_Fin.Value = Date
  iLanguage = CInt(GetSetting("Visuales", "Settings", "Language", "1"))

End Sub

Sub Buscar()

On Error GoTo dprDepurar

Dim sSQL As String
Dim oGroup As GridEX20.JSGroup
Dim oFormat As JSFormatStyle

sSQL = "Fi_Muestra_Analitico_Movimientos '" & txtCuenta_Cod & "','" & txtFec_Ini & "','" & txtFec_Fin & "'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)

GridEX1.ColumnHeaderHeight = 500

GridEX1.Columns("Cuenta_Comprobante").Width = 1020
GridEX1.Columns("Cuenta_Comprobante").Caption = "Nro Comprobante"
GridEX1.Columns("Fecha").Width = 1110
GridEX1.Columns("Operacion").Width = 4575
GridEX1.Columns("TIPO").Width = 450
GridEX1.Columns("NUMERO").Width = 1005
GridEX1.Columns("Abono_Soles").Width = 1125
GridEX1.Columns("Abono_Soles").Caption = "Cargo Soles"
GridEX1.Columns("Cargo_Soles").Width = 1035
GridEX1.Columns("Cargo_Soles").Caption = "Abono Soles"
GridEX1.Columns("Abono_Dolares").Width = 1185
GridEX1.Columns("Abono_Dolares").Caption = "Cargo Dolares"
GridEX1.Columns("Cargo_Dolares").Width = 1200
GridEX1.Columns("Cargo_Dolares").Caption = "Abono Dolares"
GridEX1.Columns("Cod_Moneda").Visible = False
GridEX1.Columns("Cuenta").Visible = False
GridEX1.Columns("Nom_Banco").Visible = False
GridEX1.Columns("Periodo").Visible = False
GridEX1.Columns("Des_Moneda").Visible = False

GridEX1.ContinuousScroll = True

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
Case "IMPRIMIR"
  If GridEX1.RowCount = 0 Then Exit Sub
  Reporte

    
Case "SALIR"
  Unload Me

End Select

Exit Sub
Resume
HandlerError:
  errores err.Number
End Sub

Private Sub Reporte()

On Error GoTo Errox
Dim sSQL As String
Dim oo As Object
Dim Ruta As String, strTitulo As String

Ruta = vRuta & "\RptAnaliticoCuentas.XLT"


Set oo = CreateObject("excel.application")
oo.Workbooks.Open Ruta
oo.Visible = True
oo.DisplayAlerts = False

oo.Run "Reporte", GridEX1.ADORecordset, "MOVIMIENTO DEL " & txtCuenta_Cod & " " & txtCuenta_Des & " DEL " & txtFec_Ini & " HASTA EL " & txtFec_Fin
Set oo = Nothing

Exit Sub

Errox:
    errores err.Number
    GridEX1.Redraw = True
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
  Buscar
End Sub

Private Sub txtCuenta_Cod_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cuenta", "Descripcion", "Cn_Plan where ", txtCuenta_Cod, txtCuenta_Des, 1, Me)
End Sub

Private Sub txtCuenta_Des_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cuenta", "Descripcion", "Cn_Plan where ", txtCuenta_Cod, txtCuenta_Des, 2, Me)
End Sub

Private Sub txtFec_Ini_Change()
  GridEX1.ClearFields
  txtFec_Fin.Value = txtFec_Ini.Value
End Sub

