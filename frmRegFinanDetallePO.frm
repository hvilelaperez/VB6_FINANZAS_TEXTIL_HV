VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmRegFinanDetallePO 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   4680
   ClientLeft      =   240
   ClientTop       =   1500
   ClientWidth     =   10125
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   4680
   ScaleWidth      =   10125
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1297
      TabIndex        =   1
      Top             =   4050
      Width           =   7530
      _ExtentX        =   13282
      _ExtentY        =   900
      Custom          =   $"frmRegFinanDetallePO.frx":0000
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
      ImagePicture1   =   "frmRegFinanDetallePO.frx":01BD
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmRegFinanDetallePO.frx":050F
      Column(2)       =   "frmRegFinanDetallePO.frx":05D7
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmRegFinanDetallePO.frx":067B
      FormatStyle(2)  =   "frmRegFinanDetallePO.frx":07B3
      FormatStyle(3)  =   "frmRegFinanDetallePO.frx":0863
      FormatStyle(4)  =   "frmRegFinanDetallePO.frx":0917
      FormatStyle(5)  =   "frmRegFinanDetallePO.frx":09EF
      FormatStyle(6)  =   "frmRegFinanDetallePO.frx":0AA7
      FormatStyle(7)  =   "frmRegFinanDetallePO.frx":0B87
      FormatStyle(8)  =   "frmRegFinanDetallePO.frx":103F
      ImageCount      =   1
      ImagePicture(1) =   "frmRegFinanDetallePO.frx":148B
      PrinterProperties=   "frmRegFinanDetallePO.frx":17DD
   End
End
Attribute VB_Name = "frmRegFinanDetallePO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Strsql As String, Num_Corre As String
Public sCod_TipAnex As String
Public sCod_Anxo As String

Public Function Buscar() As Boolean
On Error GoTo errores

Set GridEx1.ADORecordset = CargarRecordSetDesconectado(Strsql, cCONNECT)

GridEx1.Columns("Secuencia").Width = 900
GridEx1.Columns("Num_Carta").Width = 930
GridEx1.Columns("Nro_Factura").Width = 1020
GridEx1.Columns("Cod_PurOrd").Width = 2000
GridEx1.Columns("Moneda").Width = 750
GridEx1.Columns("Importe").Width = 960
GridEx1.Columns("Cod_GrupoPro").Width = 1230
GridEx1.Columns("Cod_Cliente").Width = 1500

GridEx1.Columns("Importe").Format = "###,###.00"
GridEx1.Columns("Cod_PurOrd").Caption = "P.O."
GridEx1.Columns("Cod_GrupoPro").Caption = "Grupo"
GridEx1.Columns("Cod_Cliente").Visible = False

sCod_TipAnex = DevuelveCampo("SELECT COD_TIPANEX_COMERCIAL FROM FI_DOCUM WHERE NUM_CORRE = '" & Num_Corre & "'", cCONNECT)
sCod_Anxo = DevuelveCampo("SELECT COD_ANXO_COMERCIAL FROM FI_DOCUM WHERE NUM_CORRE = '" & Num_Corre & "'", cCONNECT)


Exit Function
Resume
errores:
    errores err.Number
End Function

Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim lvSql As String
On Error GoTo DrpDepurar

Select Case ActionName
Case Is = "ADDFACTURA"
  Load frmRegFinanDetallePOMant
  With frmRegFinanDetallePOMant
    .Caption = "Adicion " + Me.Caption
    .strNum_Corre = Num_Corre
    .StrOption = "I"
    .sSecuencia = 0
    .txtPO.Enabled = False
    .Show 1
  End With
  Buscar
  Call GridEx1.Find(GridEx1.Columns("Nro_Factura").Index, jgexEqual, frmRegFinanDetallePOMant.strNum_Factura)
Case "ADDPO"
    'If GridEX1.RowCount = 0 Then Exit Sub
    frmRegFinanDetalleGrupo.sNum_Corre = Num_Corre
    frmRegFinanDetalleGrupo.Show vbModal
    Buscar
Case Is = "MODIFICARX"

  If GridEx1.RowCount = 0 Then Exit Sub
    
  Load frmRegFinanDetallePOMant
  With frmRegFinanDetallePOMant
    .Caption = "Modifica " + Me.Caption
    .strNum_Corre = Num_Corre
    .sSecuencia = GridEx1.Value(GridEx1.Columns("Secuencia").Index)
    '.IntNro_Cuota = GridEX1.Value(GridEX1.Columns("Num_Cuota").Index)
    .StrOption = "U"
    '.txtNro_Cuotas = GridEX1.Value(GridEX1.Columns("Num_Cuota").Index)
    '.txtNro_Cuotas.Enabled = False
    '.txtFec_Ven.Text = GridEX1.Value(GridEX1.Columns("Fec_VenDoc").Index)
    '.txtImporte_Base = GridEX1.Value(GridEX1.Columns("Imp_Base").Index)
    '.txtPorc_Interes = GridEX1.Value(GridEX1.Columns("Imp_Intereses").Index)
    '.txtImporte_Comision = GridEX1.Value(GridEX1.Columns("Imp_Comision").Index)
    '.txtImporte_Cuota = GridEX1.Value(GridEX1.Columns("Imp_Cuota").Index)
    .sCod_Cliente = GridEx1.Value(GridEx1.Columns("Cod_Cliente").Index)
    .txtNro_Carta = GridEx1.Value(GridEx1.Columns("Num_Carta").Index)
    .txtNum_Factura = GridEx1.Value(GridEx1.Columns("Nro_Factura").Index)
    .txtPO = GridEx1.Value(GridEx1.Columns("Cod_PurOrd").Index)
    .txtImporte = GridEx1.Value(GridEx1.Columns("importe").Index)
    
    .txtNum_Factura.Enabled = False
    .txtPO.Enabled = False
    .Show 1
    Buscar
    Call GridEx1.Find(GridEx1.Columns("Secuencia").Index, jgexEqual, frmRegFinanDetalleCuotasMant.IntNro_Cuota)
  End With
Case Is = "ELIMINAR"

  If GridEx1.RowCount = 0 Then Exit Sub
  If MsgBox("Esta Seguro de Eliminar este Registro", vbYesNo, "ADVERTENCIA") = vbYes Then
    lvSql = "Fi_Up_Man_Docum_Cartas '" & "D" & "','" & Num_Corre & "','" & _
    GridEx1.Value(GridEx1.Columns("Nro_Factura").Index) & "', '', 0, '" & _
    GridEx1.Value(GridEx1.Columns("cod_purord").Index) & "','" & _
    GridEx1.Value(GridEx1.Columns("Secuencia").Index) & "','" & GridEx1.Value(GridEx1.Columns("COD_CLIENTE").Index) & "','" & GridEx1.Value(GridEx1.Columns("NUM_CORRE_PAGOS").Index) & "'"
    ExecuteCommandSQL cCONNECT, lvSql
    Buscar
  End If
  
Case Is = "DOCXPAGAR"
    ObtieneDocumCtaCte
Case Is = "SALIR"
  Unload Me
End Select

Exit Sub

DrpDepurar:

errores err.Number

End Sub


Private Function ObtieneDocumCtaCte() As Boolean
        Load frmShowCN_DocumCtaCte
        frmShowCN_DocumCtaCte.sNum_Corre_Financiamiento = Num_Corre
        Set frmShowCN_DocumCtaCte.oParent = Me
        frmShowCN_DocumCtaCte.sCod_TipAnex = sCod_TipAnex
        frmShowCN_DocumCtaCte.sCod_Anxo = sCod_Anxo
        frmShowCN_DocumCtaCte.sNum_Ruc = ""
        frmShowCN_DocumCtaCte.sDoc_Sunat = "01"
        frmShowCN_DocumCtaCte.sFlg_Status_Pago = "P"
        frmShowCN_DocumCtaCte.sNum_Docum_search = ""
        frmShowCN_DocumCtaCte.Buscar
        frmShowCN_DocumCtaCte.Show vbModal
        If frmShowCN_DocumCtaCte.bOk Then
            'frmShowCN_DocumCtaCte.sNum_Corre
        End If
        Set frmShowCN_DocumCtaCte = Nothing
End Function

