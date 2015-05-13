VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmRegTipDoc 
   Caption         =   "Registro de Tipo Documento"
   ClientHeight    =   8550
   ClientLeft      =   1500
   ClientTop       =   1425
   ClientWidth     =   7995
   Icon            =   "frmRegTipDoc.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8550
   ScaleWidth      =   7995
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   1320
      TabIndex        =   1
      Top             =   7800
      Width           =   5205
      _ExtentX        =   9181
      _ExtentY        =   1191
      Custom          =   $"frmRegTipDoc.frx":000C
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   650
      ControlSeparator=   40
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   7620
      Left            =   60
      TabIndex        =   0
      Top             =   120
      Width           =   7800
      _ExtentX        =   13758
      _ExtentY        =   13441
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
      Column(1)       =   "frmRegTipDoc.frx":0186
      Column(2)       =   "frmRegTipDoc.frx":024E
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmRegTipDoc.frx":02F2
      FormatStyle(2)  =   "frmRegTipDoc.frx":042A
      FormatStyle(3)  =   "frmRegTipDoc.frx":04DA
      FormatStyle(4)  =   "frmRegTipDoc.frx":058E
      FormatStyle(5)  =   "frmRegTipDoc.frx":0666
      FormatStyle(6)  =   "frmRegTipDoc.frx":071E
      FormatStyle(7)  =   "frmRegTipDoc.frx":07FE
      FormatStyle(8)  =   "frmRegTipDoc.frx":08AA
      ImageCount      =   0
      PrinterProperties=   "frmRegTipDoc.frx":095A
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   6435
      Top             =   9105
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmRegTipDoc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String

Private Sub Form_Load()

'  FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name) & "/SALIR/BUSCAR"

  iLanguage = CInt(GetSetting("Visuales", "Settings", "Language", "1"))
  
  Buscar

End Sub

Sub Buscar()

On Error GoTo dprDepurar

Dim sSQL As String
Dim oGroup As GridEX20.JSGroup
Dim oFormat As JSFormatStyle


sSQL = "Cn_Up_Man_TiposDocum 'V'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)

GridEX1.Columns("Cod_TipDoc").Width = 750
GridEX1.Columns("Cod_TipDoc").Caption = "Codigo"
GridEX1.Columns("Des_TipDoc").Width = 4410
GridEX1.Columns("Des_TipDoc").Caption = "Descripcion"

GridEX1.ContinuousScroll = True

Exit Sub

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
      
    Case "ADICIONAR"
      With frmRegTipDocMant
        .StrOption = "I"
        .Caption = "Adiciona Tipo de Documentos "
        .Show 1
        If .strCod_TipDoc <> "" Then
          Buscar
          Call GridEX1.Find(GridEX1.Columns("Cod_TipDoc").Index, jgexEqual, .strCod_TipDoc)
        End If
      End With
      
    Case "MODIFICAR"

      If GridEX1.RowCount = 0 Then Exit Sub

      With frmRegTipDocMant
        .StrOption = "U"
        .Caption = "Actualiza Tipo de Documento "
        .txtCod_Doc = GridEX1.Value(GridEX1.Columns("Cod_TipDoc").Index)
        .txtCod_Doc.Enabled = False
        .txtDescripcion = Trim(GridEX1.Value(GridEX1.Columns("Des_TipDoc").Index))
        .chkRecursosHumanos = IIf(GridEX1.Value(GridEX1.Columns("Flg_RH").Index) = "*", 1, 0)
        .chkGrabable = IIf(GridEX1.Value(GridEX1.Columns("Flg_Gravable").Index) = "*", 1, 0)
        .chkNoGrabable = IIf(GridEX1.Value(GridEX1.Columns("Flg_NoGravable").Index) = "*", 1, 0)
        .chkImportacion = IIf(GridEX1.Value(GridEX1.Columns("Flg_Importacion").Index) = "*", 1, 0)
        .chkBoletaVenta = IIf(GridEX1.Value(GridEX1.Columns("Flg_BoletaVenta").Index) = "*", 1, 0)
        .chkAnticipo = IIf(GridEX1.Value(GridEX1.Columns("Flg_Anticipos").Index) = "S", 1, 0)
        .chkLetraxPagar = IIf(GridEX1.Value(GridEX1.Columns("Flg_LetrasxPagar").Index) = "*", 1, 0)
        .chkRetencionIgv = IIf(GridEX1.Value(GridEX1.Columns("Flg_Retencion_Igv").Index) = "*", 1, 0)
        .chkDetraccion = IIf(GridEX1.Value(GridEX1.Columns("Flg_Detraccion").Index) = "*", 1, 0)
        .chkCreditoFiscal = IIf(GridEX1.Value(GridEX1.Columns("Flg_Credito_Fiscal").Index) = "*", 1, 0)
        .chkRegistroCompras = IIf(GridEX1.Value(GridEX1.Columns("Flg_Registro_Compras").Index) = "*", 1, 0)
        .chkDocCanjeVentas = IIf(GridEX1.Value(GridEX1.Columns("Flg_DocCanje_Ventas").Index) = "*", 1, 0)
        .chkDocVentas = IIf(GridEX1.Value(GridEX1.Columns("Flg_Doc_Ventas").Index) = "*", 1, 0)
        .chkComportamientoNC = IIf(GridEX1.Value(GridEX1.Columns("Flg_Comportamiento_Nota_Credito").Index) = "*", 1, 0)
        
        .Show 1
         Buscar
         Call GridEX1.Find(GridEX1.Columns("Cod_TipDoc").Index, jgexEqual, .strCod_TipDoc)
      End With
      
    Case "ELIMINAR"
        If GridEX1.RowCount = 0 Then Exit Sub
        If MsgBox("Esta Seguro de Eliminar esta Registro", vbYesNo, "IMPORTANTE") = vbYes Then
           ExecuteCommandSQL cCONNECT, "Cn_Up_Man_TiposDocum 'D','" & GridEX1.Value(GridEX1.Columns("Cod_TipDoc").Index) & "'"
           Buscar
        End If
    Case "IMPRIMIR"
        Call Reporte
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
Dim oo As Object
Dim Ruta As String
    
Ruta = vRuta & "\RptTiposDocumentos.XLT"
strSQL = "Cn_Up_Man_TiposDocum 'V'"

Set oo = CreateObject("excel.application")
oo.Workbooks.Open Ruta
oo.Visible = True
oo.DisplayAlerts = False

oo.Run "rEPORTE", strSQL, cCONNECT
Set oo = Nothing
    
    Exit Sub
Errox:
    errores err.Number
    GridEX1.Redraw = True
End Sub


