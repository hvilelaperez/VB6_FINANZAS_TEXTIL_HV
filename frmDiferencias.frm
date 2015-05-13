VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmDiferencias 
   Caption         =   "Compara Diferencias Analítico Contable Vs Movimientos"
   ClientHeight    =   7560
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9105
   LinkTopic       =   "Form1"
   ScaleHeight     =   7560
   ScaleWidth      =   9105
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSalir 
      Caption         =   "Salir"
      Height          =   450
      Left            =   7605
      TabIndex        =   1
      Top             =   6705
      Width           =   1440
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6465
      Left            =   60
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   45
      Width           =   8955
      _ExtentX        =   15796
      _ExtentY        =   11404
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
      Column(1)       =   "frmDiferencias.frx":0000
      Column(2)       =   "frmDiferencias.frx":00C8
      FormatStylesCount=   9
      FormatStyle(1)  =   "frmDiferencias.frx":016C
      FormatStyle(2)  =   "frmDiferencias.frx":02A4
      FormatStyle(3)  =   "frmDiferencias.frx":0354
      FormatStyle(4)  =   "frmDiferencias.frx":0408
      FormatStyle(5)  =   "frmDiferencias.frx":04E0
      FormatStyle(6)  =   "frmDiferencias.frx":0598
      FormatStyle(7)  =   "frmDiferencias.frx":0678
      FormatStyle(8)  =   "frmDiferencias.frx":0704
      FormatStyle(9)  =   "frmDiferencias.frx":07B4
      ImageCount      =   0
      PrinterProperties=   "frmDiferencias.frx":0844
   End
End
Attribute VB_Name = "frmDiferencias"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public sCod_CtaCont As String
Public sFec_Ini As String
Public sFec_Fin As String

Public sTipo As String

Public Sub Buscar()

On Error GoTo dprDepurar

Dim sSQL As String

sSQL = "CN_Muestra_Diferencias_InfoContable_Movim  '" & sCod_CtaCont & "','" & sFec_Ini & "','" & sFec_Fin & "'"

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


Private Sub cmdSalir_Click()
    Unload Me
End Sub

Private Sub GridEX1_DblClick()
    Dim I As Integer
    For I = 1 To GridEX1.Columns.Count
        Debug.Print GridEX1.Name & ".Columns(" & Chr(34) & GridEX1.Columns(I).Key & Chr(34) & ").width = " & CStr(GridEX1.Columns(I).Width)
    Next
    
    For I = 1 To GridEX1.Columns.Count
        Debug.Print GridEX1.Name & ".Columns(" & Chr(34) & GridEX1.Columns(I).Key & Chr(34) & ").CAPTION = " & Chr(34) & CStr(GridEX1.Columns(I).Key) & Chr(34)
    Next
End Sub

Private Sub SeteaGrid1()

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
    
    'oo.Run "Reporte", sTipo, sCod_Banco, sSec_Cuenta_BAnco, sAno, cCONNECT
    Set oo = Nothing
    
    Exit Sub
Errox:
    errores err.Number
    GridEX1.Redraw = True

End Sub


