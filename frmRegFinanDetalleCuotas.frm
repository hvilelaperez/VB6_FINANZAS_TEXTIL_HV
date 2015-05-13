VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmRegFinanDetalleCuotas 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   4770
   ClientLeft      =   240
   ClientTop       =   1500
   ClientWidth     =   10125
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   4770
   ScaleWidth      =   10125
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1320
      TabIndex        =   1
      Top             =   4080
      Width           =   7530
      _ExtentX        =   13282
      _ExtentY        =   900
      Custom          =   $"frmRegFinanDetalleCuotas.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   3855
      Left            =   120
      TabIndex        =   0
      Top             =   45
      Width           =   9930
      _ExtentX        =   17515
      _ExtentY        =   6800
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmRegFinanDetalleCuotas.frx":01CF
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmRegFinanDetalleCuotas.frx":0521
      Column(2)       =   "frmRegFinanDetalleCuotas.frx":05E9
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmRegFinanDetalleCuotas.frx":068D
      FormatStyle(2)  =   "frmRegFinanDetalleCuotas.frx":07C5
      FormatStyle(3)  =   "frmRegFinanDetalleCuotas.frx":0875
      FormatStyle(4)  =   "frmRegFinanDetalleCuotas.frx":0929
      FormatStyle(5)  =   "frmRegFinanDetalleCuotas.frx":0A01
      FormatStyle(6)  =   "frmRegFinanDetalleCuotas.frx":0AB9
      FormatStyle(7)  =   "frmRegFinanDetalleCuotas.frx":0B99
      FormatStyle(8)  =   "frmRegFinanDetalleCuotas.frx":1051
      ImageCount      =   1
      ImagePicture(1) =   "frmRegFinanDetalleCuotas.frx":149D
      PrinterProperties=   "frmRegFinanDetalleCuotas.frx":17EF
   End
End
Attribute VB_Name = "frmRegFinanDetalleCuotas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public strSQL As String, Num_Corre As String


Public Function Buscar() As Boolean

On Error GoTo errores

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX1.Columns("Num_Cuota").Width = 465
GridEX1.Columns("Num_Cuota").Caption = "Nro"
GridEX1.Columns("Fec_VenDoc").Width = 1260
GridEX1.Columns("Fec_VenDoc").Caption = "Fec Vecimiento"
GridEX1.Columns("Imp_Base").Width = 1125
GridEX1.Columns("Imp_Base").Caption = "Importe Base"
GridEX1.Columns("Imp_Base").Format = "###,###.00"
GridEX1.Columns("Imp_Intereses").Width = 1125
GridEX1.Columns("Imp_Intereses").Caption = "Imp Intereses"
GridEX1.Columns("Imp_Intereses").Format = "###,###.00"
GridEX1.Columns("Imp_Comision").Width = 1125
GridEX1.Columns("Imp_Comision").Caption = "Imp Comision"
GridEX1.Columns("Imp_Comision").Format = "###,###.00"
GridEX1.Columns("Imp_Cuota").Width = 1125
GridEX1.Columns("Imp_Cuota").Caption = "Importe Cuota"
GridEX1.Columns("Imp_Cuota").Format = "###,###.00"
GridEX1.Columns("Imp_Cancelado").Width = 1125
GridEX1.Columns("Imp_Cancelado").Caption = "Imp Cancelado"
GridEX1.Columns("Imp_Cancelado").Format = "###,###.00"
GridEX1.Columns("Saldo").Width = 1125
GridEX1.Columns("Saldo").Format = "###,###.00"
GridEX1.Columns("Fec_Cancelado").Width = 1260
GridEX1.Columns("Fec_Cancelado").Caption = "Fec Cancelado"
GridEX1.Columns("Flg_Status_Pago").Width = 500
GridEX1.Columns("Flg_Status_Pago").Caption = "Estado"
GridEX1.Columns("Fec_UltPago").Width = 1260
GridEX1.Columns("Fec_UltPago").Caption = "Fec UltPago"
GridEX1.Columns("Num_Carta").Width = 1200
GridEX1.Columns("Num_Carta").Caption = "Nro Carta"

Exit Function
Resume
errores:
    errores err.Number
End Function

Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

Dim lvSql As String

On Error GoTo DrpDepurar

Select Case ActionName
Case Is = "ADICIONAR"
  Load frmRegFinanDetalleCuotasMant
  With frmRegFinanDetalleCuotasMant
    .Caption = "Adicion " + Me.Caption
    .strNum_Corre = Num_Corre
    .txtNro_Cuotas = 0
    .IntNro_Cuota = 0
    .StrOption = "I"
    .Show 1
  End With
  Buscar
  Call GridEX1.Find(GridEX1.Columns("Num_Cuota").Index, jgexEqual, frmRegFinanDetalleCuotasMant.IntNro_Cuota)

Case Is = "MODIFICAR"

  If GridEX1.RowCount = 0 Then Exit Sub

  Load frmRegFinanDetalleCuotasMant
  With frmRegFinanDetalleCuotasMant
    .Caption = "Modifica " + Me.Caption
    .strNum_Corre = Num_Corre
    .IntNro_Cuota = GridEX1.Value(GridEX1.Columns("Num_Cuota").Index)
    .StrOption = "U"
    .txtNro_Cuotas = GridEX1.Value(GridEX1.Columns("Num_Cuota").Index)
    .txtNro_Cuotas.Enabled = False
    .txtFec_Ven.Text = GridEX1.Value(GridEX1.Columns("Fec_VenDoc").Index)
    .txtImporte_Base = GridEX1.Value(GridEX1.Columns("Imp_Base").Index)
    .txtPorc_Interes = GridEX1.Value(GridEX1.Columns("Imp_Intereses").Index)
    .txtImporte_Comision = GridEX1.Value(GridEX1.Columns("Imp_Comision").Index)
    .txtImporte_Cuota = GridEX1.Value(GridEX1.Columns("Imp_Cuota").Index)
    .Show 1
    Buscar
    Call GridEX1.Find(GridEX1.Columns("Num_Cuota").Index, jgexEqual, frmRegFinanDetalleCuotasMant.IntNro_Cuota)
  End With
Case Is = "ELIMINAR"
  If GridEX1.RowCount = 0 Then Exit Sub
  If MsgBox("Esta Seguro de Eliminar este Registro", vbYesNo, "ADVERTENCIA") = vbYes Then
    lvSql = "Fi_Up_Man_Docum_Cuotas '" & "D" & "','" & Num_Corre & "'," & GridEX1.Value(GridEX1.Columns("Num_Cuota").Index)
    ExecuteCommandSQL cCONNECT, lvSql
    Buscar
  End If
Case Is = "ALLDELETE"
  If GridEX1.RowCount = 0 Then Exit Sub
  If MsgBox("Esta Seguro de Eliminar este Registro", vbYesNo, "ADVERTENCIA") = vbYes Then
    lvSql = "Fi_Up_Man_Docum_Cuotas '" & "A" & "','" & Num_Corre & "'," & GridEX1.Value(GridEX1.Columns("Num_Cuota").Index)
    ExecuteCommandSQL cCONNECT, lvSql
    Buscar
  End If
Case Is = "IMPRIMIR"
  Reporte
Case Is = "SALIR"
  Unload Me
End Select

Exit Sub

DrpDepurar:

errores err.Number

End Sub


Private Sub Reporte()

On Error GoTo Errox
Dim sSQL As String
Dim oo As Object
Dim Ruta As String

If GridEX1.RowCount = 0 Then Exit Sub

Ruta = vRuta & "\RptFinanciamientosDetPago.XLT"

Set oo = CreateObject("excel.application")
oo.Workbooks.Open Ruta
oo.Visible = True
oo.DisplayAlerts = False

oo.Run "Reporte", GridEX1.ADORecordset, "DETALLE DE CUOTAS " & Me.Caption
Set oo = Nothing

Exit Sub

Errox:
    errores err.Number
    GridEX1.Redraw = True
End Sub

