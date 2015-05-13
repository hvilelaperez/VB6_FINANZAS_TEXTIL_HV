VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmRegFinanDetallePago 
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
   Begin VB.Frame fraAsiento 
      Caption         =   "Seleccione Asiento"
      Height          =   2130
      Left            =   3120
      TabIndex        =   2
      Top             =   960
      Visible         =   0   'False
      Width           =   3915
      Begin VB.ListBox lstAsientos 
         Height          =   1035
         ItemData        =   "frmRegFinanDetallePago.frx":0000
         Left            =   150
         List            =   "frmRegFinanDetallePago.frx":0002
         TabIndex        =   3
         Top             =   285
         Width           =   3600
      End
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   510
         Left            =   720
         TabIndex        =   4
         Top             =   1425
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmRegFinanDetallePago.frx":0004
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   3000
      TabIndex        =   1
      Top             =   4080
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   900
      Custom          =   $"frmRegFinanDetallePago.frx":009A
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
      ImagePicture1   =   "frmRegFinanDetallePago.frx":0172
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmRegFinanDetallePago.frx":04C4
      Column(2)       =   "frmRegFinanDetallePago.frx":058C
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmRegFinanDetallePago.frx":0630
      FormatStyle(2)  =   "frmRegFinanDetallePago.frx":0768
      FormatStyle(3)  =   "frmRegFinanDetallePago.frx":0818
      FormatStyle(4)  =   "frmRegFinanDetallePago.frx":08CC
      FormatStyle(5)  =   "frmRegFinanDetallePago.frx":09A4
      FormatStyle(6)  =   "frmRegFinanDetallePago.frx":0A5C
      FormatStyle(7)  =   "frmRegFinanDetallePago.frx":0B3C
      FormatStyle(8)  =   "frmRegFinanDetallePago.frx":0FF4
      ImageCount      =   1
      ImagePicture(1) =   "frmRegFinanDetallePago.frx":1440
      PrinterProperties=   "frmRegFinanDetallePago.frx":1792
   End
End
Attribute VB_Name = "frmRegFinanDetallePago"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public strSQL As String
Dim sCod_TipoDiario As String, sAno As String, sMes As String, lNum_Registro As Long


Public Function Buscar() As Boolean

On Error GoTo errores

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX1.Columns("Num_Cuota").Width = 480
GridEX1.Columns("Num_Cuota").Caption = "Nro"
GridEX1.Columns("Fec_Pago").Width = 1050
GridEX1.Columns("Fec_Pago").Caption = "Fec Pago"
GridEX1.Columns("Cod_Cuenta").Width = 2205
GridEX1.Columns("Cod_Cuenta").Caption = "Nro Cuenta"
GridEX1.Columns("Cod_Moneda").Width = 780
GridEX1.Columns("Cod_Moneda").Caption = "Moneda"
GridEX1.Columns("Importe").Width = 1200
GridEX1.Columns("Importe").Caption = "Importe"
GridEX1.Columns("Importe").Format = "###,###.00"
GridEX1.Columns("Ser_Cheque").Width = 1260
GridEX1.Columns("Ser_Cheque").Caption = "Serie Cheque"
GridEX1.Columns("Num_Cheque").Width = 1530
GridEX1.Columns("Num_Cheque").Caption = "Numero Cheque"
GridEX1.Columns("Glosa").Width = 2265

Exit Function
Resume
errores:
    errores err.Number
End Function

Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

Dim lvSql As String

Select Case ActionName

Case Is = "IMPRIMIR"
  Reporte
Case "VOUCHER"
    If GridEX1.RowCount = 0 Then Exit Sub
    MuestraVoucher
Case Is = "SALIR"
  Unload Me
End Select

End Sub
Private Sub MuestraVoucher()
On Error GoTo errx
Dim sSQL As String
Dim rsAsientos As ADODB.Recordset

sSQL = "FI_Muestra_Data_Asientos $"
sSQL = VBsprintf(sSQL, GridEX1.Value(GridEX1.Columns("num_Transaccion").Index))

lstAsientos.Clear
Set rsAsientos = GetDataSet(cCONNECT, sSQL)
If Not rsAsientos Is Nothing Then
    If RTrim(rsAsientos!Cod_TipoDiario) <> "" Then
        lstAsientos.AddItem "Voucher Original" & Space(200) & "1"
    End If
    
    If RTrim(rsAsientos!Cod_tipoDiario_Diferido) <> "" Then
        lstAsientos.AddItem "Voucher Diferido" & Space(200) & "2"
    End If
    
    If RTrim(rsAsientos!Cod_tipoDiario_Extorno) <> "" Then
        lstAsientos.AddItem "Voucher Extorno" & Space(200) & "3"
    End If
    rsAsientos.Close
End If
Set rsAsientos = Nothing

If lstAsientos.ListCount = 1 Then
    lstAsientos.ListIndex = 0
    MuestraVoucher2
Else
    Me.fraAsiento.Visible = True
End If

Exit Sub
errx:
    errores err.Number
End Sub

Private Sub MuestraVoucher2()
On Error GoTo errx
Dim sSQL As String
Dim rsAsientos As ADODB.Recordset


sSQL = "FI_Muestra_Data_Asientos $"
sSQL = VBsprintf(sSQL, GridEX1.Value(GridEX1.Columns("num_Transaccion").Index))

Set rsAsientos = GetDataSet(cCONNECT, sSQL)

If lstAsientos.ListIndex <> -1 Then
    If Right(lstAsientos.List(lstAsientos.ListIndex), 1) = "1" Then
        sCod_TipoDiario = rsAsientos!Cod_TipoDiario
        sAno = rsAsientos!Ano_Contable
        sMes = rsAsientos!Mes_Contable
        lNum_Registro = rsAsientos!Num_Registro
                
    End If
    
    If Right(lstAsientos.List(lstAsientos.ListIndex), 1) = "2" Then
        sCod_TipoDiario = rsAsientos!Cod_tipoDiario_Diferido
        sAno = rsAsientos!Ano_contable_Diferido
        sMes = rsAsientos!Mes_Contable_Diferido
        lNum_Registro = rsAsientos!num_Registro_Diferido
        
        
    End If
    
    If Right(lstAsientos.List(lstAsientos.ListIndex), 1) = "3" Then
        sCod_TipoDiario = rsAsientos!Cod_tipoDiario_Extorno
        sAno = rsAsientos!Ano_contable_Extorno
        sMes = rsAsientos!Mes_Contable_Extorno
        lNum_Registro = rsAsientos!num_Registro_Extorno
                
    End If
    rsAsientos.Close
Else
    sCod_TipoDiario = ""
    sAno = ""
    sMes = ""
    lNum_Registro = 0
End If
Set rsAsientos = Nothing

    Load frmShowVoucher
    frmShowVoucher.sCod_TipoDiario = sCod_TipoDiario
    frmShowVoucher.sAno = sAno
    frmShowVoucher.sMes = sMes
    frmShowVoucher.lNum_Registro = lNum_Registro
    frmShowVoucher.lNum_Transaccion = GridEX1.Value(GridEX1.Columns("num_Transaccion").Index)
    'frmShowVoucher.dImporte = GridEX1.Value(GridEX1.Columns("Importe").Index)
    'frmShowVoucher.sFlg_Status = GridEX1.Value(GridEX1.Columns("Stat_DocCancel").Index)
    frmShowVoucher.Buscar
    frmShowVoucher.Show vbModal
    Set frmShowVoucher = Nothing
    
    Me.fraAsiento.Visible = False


Exit Sub
errx:
    errores err.Number

End Sub



Private Sub Reporte()

On Error GoTo Errox
Dim sSQL As String
Dim oo As Object
Dim Ruta As String

Ruta = vRuta & "\RptFinanciamientosPAgo.XLT"

Set oo = CreateObject("excel.application")
oo.Workbooks.Open Ruta
oo.Visible = True
oo.DisplayAlerts = False

oo.Run "Reporte", GridEX1.ADORecordset, "DETALLE DE PAGOS " & Me.Caption
Set oo = Nothing

Exit Sub

Errox:
    errores err.Number
    GridEX1.Redraw = True
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
  Select Case ActionName
      Case "ACEPTAR"
          MuestraVoucher2
      Case "CANCELAR"
          Me.fraAsiento.Visible = False
  End Select
End Sub
