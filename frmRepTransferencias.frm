VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmRepTransferencias 
   BackColor       =   &H80000000&
   Caption         =   "Transferencias Bancarias"
   ClientHeight    =   8865
   ClientLeft      =   360
   ClientTop       =   1275
   ClientWidth     =   14205
   Icon            =   "frmRepTransferencias.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8865
   ScaleWidth      =   14205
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
      Height          =   1245
      Left            =   0
      TabIndex        =   7
      Top             =   120
      Width           =   14160
      Begin VB.TextBox txtBanco_Des 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   6720
         MaxLength       =   30
         TabIndex        =   3
         Top             =   480
         Width           =   4170
      End
      Begin VB.TextBox txtBanco_Cod 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   6000
         MaxLength       =   11
         TabIndex        =   2
         Top             =   480
         Width           =   630
      End
      Begin MSComCtl2.DTPicker txtFec_Ini 
         Height          =   315
         Left            =   870
         TabIndex        =   0
         Top             =   465
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         _Version        =   393216
         Format          =   23527425
         CurrentDate     =   37543
      End
      Begin MSComCtl2.DTPicker txtFec_Fin 
         Height          =   315
         Left            =   3150
         TabIndex        =   1
         Top             =   465
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         _Version        =   393216
         Format          =   23527425
         CurrentDate     =   37543
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   12600
         TabIndex        =   4
         Top             =   360
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   900
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label4 
         Caption         =   "Banco:"
         Height          =   255
         Left            =   5280
         TabIndex        =   10
         Top             =   495
         Width           =   495
      End
      Begin VB.Label Label2 
         Caption         =   "Hasta :"
         Height          =   255
         Left            =   2520
         TabIndex        =   9
         Top             =   495
         Width           =   615
      End
      Begin VB.Label Label1 
         Caption         =   "Desde :"
         Height          =   255
         Left            =   240
         TabIndex        =   8
         Top             =   495
         Width           =   615
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   6000
      TabIndex        =   5
      Top             =   8160
      Width           =   2490
      _ExtentX        =   4392
      _ExtentY        =   1191
      Custom          =   $"frmRepTransferencias.frx":030A
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1200
      ControlHeigth   =   650
      ControlSeparator=   40
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6660
      Left            =   60
      TabIndex        =   6
      Top             =   1440
      Width           =   14040
      _ExtentX        =   24765
      _ExtentY        =   11748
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
      Column(1)       =   "frmRepTransferencias.frx":039D
      Column(2)       =   "frmRepTransferencias.frx":0465
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmRepTransferencias.frx":0509
      FormatStyle(2)  =   "frmRepTransferencias.frx":0641
      FormatStyle(3)  =   "frmRepTransferencias.frx":06F1
      FormatStyle(4)  =   "frmRepTransferencias.frx":07A5
      FormatStyle(5)  =   "frmRepTransferencias.frx":087D
      FormatStyle(6)  =   "frmRepTransferencias.frx":0935
      FormatStyle(7)  =   "frmRepTransferencias.frx":0A15
      FormatStyle(8)  =   "frmRepTransferencias.frx":0AC1
      ImageCount      =   0
      PrinterProperties=   "frmRepTransferencias.frx":0B71
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   6435
      Top             =   9105
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmRepTransferencias"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public codigo As String, Descripcion As String, strCod_Anxo As String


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

sSQL = "Fi_Muestra_Transferencias '" & txtFec_Ini & "','" & txtFec_Fin & "','" & txtBanco_Cod & "'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)

GridEX1.ColumnHeaderHeight = 500

'GridEX1.Columns("Cuenta_Comprobante").Width = 1020
'GridEX1.Columns("Cuenta_Comprobante").Caption = "Nro Comprobante"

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

Ruta = vRuta & "\RptTransferenciasBancarios.XLT"

Set oo = CreateObject("excel.application")
oo.Workbooks.Open Ruta
oo.Visible = True
oo.DisplayAlerts = False

If Month(txtFec_Ini) <> Month(txtFec_Fin) Then
  strTitulo = "TRANSFERENCIAS BANCARIAS DESDE EL " & txtFec_Ini & " HASTA EL " & txtFec_Fin
Else
  strTitulo = "TRANSFERENCIAS BANCARIAS MES DE " & UCase(Format(txtFec_Ini, "MMMM YYYY"))
End If

oo.Run "Reporte", GridEX1.ADORecordset, strTitulo
Set oo = Nothing

Exit Sub

Errox:
    errores err.Number
    GridEX1.Redraw = True
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
  Buscar
End Sub

Private Sub txtBanco_Cod_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cod_Banco", "Nom_Banco", " TG_Banco Where Flg_Operativo = '*' and ", txtBanco_Cod, txtBanco_Des, 1, Me)
End Sub

Private Sub txtBanco_Des_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cod_Banco", "Nom_Banco", " TG_Banco Where Flg_Operativo = '*' and ", txtBanco_Cod, txtBanco_Des, 2, Me)
End Sub

Private Sub txtFec_Ini_Change()
  GridEX1.ClearFields
  txtFec_Fin.Value = txtFec_Ini.Value
End Sub

