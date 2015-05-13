VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmRegFinanDetalleAso 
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
      Left            =   2400
      TabIndex        =   1
      Top             =   4080
      Width           =   4995
      _ExtentX        =   8811
      _ExtentY        =   900
      Custom          =   $"frmRegFinanDetalleAso.frx":0000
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
      ImagePicture1   =   "frmRegFinanDetalleAso.frx":012C
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmRegFinanDetalleAso.frx":047E
      Column(2)       =   "frmRegFinanDetalleAso.frx":0546
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmRegFinanDetalleAso.frx":05EA
      FormatStyle(2)  =   "frmRegFinanDetalleAso.frx":0722
      FormatStyle(3)  =   "frmRegFinanDetalleAso.frx":07D2
      FormatStyle(4)  =   "frmRegFinanDetalleAso.frx":0886
      FormatStyle(5)  =   "frmRegFinanDetalleAso.frx":095E
      FormatStyle(6)  =   "frmRegFinanDetalleAso.frx":0A16
      FormatStyle(7)  =   "frmRegFinanDetalleAso.frx":0AF6
      FormatStyle(8)  =   "frmRegFinanDetalleAso.frx":0FAE
      ImageCount      =   1
      ImagePicture(1) =   "frmRegFinanDetalleAso.frx":13FA
      PrinterProperties=   "frmRegFinanDetalleAso.frx":174C
   End
End
Attribute VB_Name = "frmRegFinanDetalleAso"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public strSQL As String, Num_Corre As String


Public Function Buscar() As Boolean

On Error GoTo errores

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX1.Columns("Importe").Format = "###,###.00"
GridEX1.Columns("Num_Corre_Asociado").Visible = False
GridEX1.Columns("Num_Cuota_Asosiado").Visible = False


Exit Function
Resume
errores:
    errores Err.Number
End Function

Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

Dim lvSql As String

On Error GoTo DrpDepurar

Select Case ActionName
Case Is = "ADICIONAR"
  Load frmRegFinanDetalleAsoMant
  With frmRegFinanDetalleAsoMant
    .Caption = "Adicion " + Me.Caption
    .strNum_Corre = Num_Corre
    .StrOption = "I"
    .Show 1
  End With
  Buscar
  Call GridEX1.Find(GridEX1.Columns("Num_Corre_Asociado").Index, jgexEqual, frmRegFinanDetalleAsoMant.strNum_Corre_Asociado)

'Case Is = "MODIFICAR"
'
'  If GridEX1.RowCount = 0 Then Exit Sub
'
'  Load frmRegFinanDetallePOMant
'  With frmRegFinanDetallePOMant
'    .Caption = "Modifica " + Me.Caption
'    .strNum_Corre = Num_Corre
'    .IntNro_Cuota = GridEX1.Value(GridEX1.Columns("Num_Cuota").Index)
'    .StrOption = "U"
'    .txtNro_Cuotas = GridEX1.Value(GridEX1.Columns("Num_Cuota").Index)
'    .txtNro_Cuotas.Enabled = False
'    .txtFec_Ven.Text = GridEX1.Value(GridEX1.Columns("Fec_VenDoc").Index)
'    .txtImporte_Base = GridEX1.Value(GridEX1.Columns("Imp_Base").Index)
'    .txtPorc_Interes = GridEX1.Value(GridEX1.Columns("Imp_Intereses").Index)
'    .txtImporte_Comision = GridEX1.Value(GridEX1.Columns("Imp_Comision").Index)
'    .txtImporte_Cuota = GridEX1.Value(GridEX1.Columns("Imp_Cuota").Index)
'    .Show 1
'    Buscar
'    Call GridEX1.Find(GridEX1.Columns("Num_Cuota").Index, jgexEqual, frmRegFinanDetalleCuotasMant.IntNro_Cuota)
'  End With

Case Is = "ELIMINAR"
  If GridEX1.RowCount = 0 Then Exit Sub
  If MsgBox("Esta Seguro de Eliminar este Registro", vbYesNo, "ADVERTENCIA") = vbYes Then
    lvSql = "Fi_Up_Man_Docum_Asociados '" & "D" & "','" & Num_Corre & "','" & GridEX1.Value(GridEX1.Columns("Num_Corre_Asociado").Index) & "'," & GridEX1.Value(GridEX1.Columns("Num_Cuota_Asosiado").Index)
    ExecuteCommandSQL cCONNECT, lvSql
    Buscar
  End If
Case Is = "SALIR"
  Unload Me
End Select

Exit Sub
Resume
DrpDepurar:

errores Err.Number

End Sub

