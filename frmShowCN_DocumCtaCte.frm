VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmShowCN_DocumCtaCte 
   Caption         =   "Cuenta Corriente Documentos Pendientes"
   ClientHeight    =   7650
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10530
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7650
   ScaleWidth      =   10530
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt acbOkCancel 
      Height          =   480
      Left            =   4170
      TabIndex        =   0
      Top             =   6945
      Width           =   2130
      _ExtentX        =   3757
      _ExtentY        =   847
      Custom          =   "7~0~ACEPTAR~True~True~&Aceptar~0~0~4~~0~True~False~&Aceptar~~1~0~CANCELAR~True~True~&Cancelar~0~0~3~~0~False~True~&Cancelar~"
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   450
      ControlSeparator=   80
   End
   Begin GridEX20.GridEX GridEx1 
      Height          =   6765
      Left            =   45
      TabIndex        =   1
      Top             =   30
      Width           =   10425
      _ExtentX        =   18389
      _ExtentY        =   11933
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      RecordNavigator =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      BackColorBkg    =   -2147483624
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmShowCN_DocumCtaCte.frx":0000
      Column(2)       =   "frmShowCN_DocumCtaCte.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmShowCN_DocumCtaCte.frx":016C
      FormatStyle(2)  =   "frmShowCN_DocumCtaCte.frx":02A4
      FormatStyle(3)  =   "frmShowCN_DocumCtaCte.frx":0354
      FormatStyle(4)  =   "frmShowCN_DocumCtaCte.frx":0408
      FormatStyle(5)  =   "frmShowCN_DocumCtaCte.frx":04E0
      FormatStyle(6)  =   "frmShowCN_DocumCtaCte.frx":0598
      ImageCount      =   0
      PrinterProperties=   "frmShowCN_DocumCtaCte.frx":0678
   End
End
Attribute VB_Name = "frmShowCN_DocumCtaCte"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public sNum_Ruc As String
Public sCod_TipAnex As String
Public sCod_Anxo As String
Public oParent As Object
Public sDoc_Sunat As String
Public sNum_Corre As String
Public dImp_Total As Double
Public dImp_Pendiente As Double
Public sCod_Moneda As String
Public sNom_Moneda As String
Public sFlg_TipMondoc As String
Public sSer_Docum As String
Public sNum_Docum As String
Public sDes_TipDoc As String
Public sAno_RegistroDocum As String
Public sPeriodo_RegistroDocum As String
Public sNum_RegistroDocum As String
Public sFec_Documento As String
Public sFec_Registro As String
Public bOk As Boolean
Public sFlg_Status_Pago As String
Public sNum_Docum_search As String
Public sNum_Corre_Financiamiento As String

Public Function Buscar() As Boolean
On Error GoTo errores
Dim ssql As String
Dim vBookmark As Variant

ssql = "CN_MUESTRA_CTA_CTE '$' ,'$' , '$' , '$','$','$','$'"
ssql = VBsprintf(ssql, sCod_TipAnex, sCod_Anxo, sNum_Ruc, sDoc_Sunat, sNum_Corre, sFlg_Status_Pago, "")

vBookmark = GridEx1.Row
GridEx1.ClearFields

Set GridEx1.ADORecordset = CargarRecordSetDesconectado(ssql, cCONNECT)

GridEx1.Row = vBookmark

GridEx1.ContinuousScroll = True

GridEx1.Columns("COD_TIPDOC").Visible = False
GridEx1.Columns("DES_TIPDOC").Width = 765
GridEx1.Columns("SER_DOCUM").Width = 420
GridEx1.Columns("NUM_DOCUM").Width = 1200
GridEx1.Columns("ANO_REGISTRO").Width = 510
GridEx1.Columns("MES_REGISTRO").Width = 360
GridEx1.Columns("NUM_REGISTRO").Width = 525
GridEx1.Columns("COD_MONEDA").Visible = False
GridEx1.Columns("NOM_MONEDA").Width = 1500
GridEx1.Columns("SOL_IMPTOT").Width = 1110
GridEx1.Columns("DOL_IMPTOT").Width = 1065
GridEx1.Columns("OTR_IMPTOT").Width = 1185
GridEx1.Columns("IMPORTE_TOTAL").Width = 1050
GridEx1.Columns("IMPORTE_PENDIENTE").Width = 1140
GridEx1.Columns("FLG_TIPMONDOC").Visible = False
GridEx1.Columns("NUM_CORRE").Visible = False
GridEx1.Columns("FEC_REGISTRO").Visible = False
GridEx1.Columns("FEC_DOCUMENTO").Visible = False

GridEx1.FrozenColumns = 2
Exit Function

errores:
    errores err.Number
End Function

Private Sub acbOkCancel_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            sNum_Corre = GridEx1.Value(GridEx1.Columns("NUM_CORRE").Index)
            dImp_Total = GridEx1.Value(GridEx1.Columns("IMPORTE_TOTAL").Index)
            dImp_Pendiente = GridEx1.Value(GridEx1.Columns("IMPORTE_PENDIENTE").Index)
            sCod_Moneda = GridEx1.Value(GridEx1.Columns("COD_MONEDA").Index)
            sNom_Moneda = GridEx1.Value(GridEx1.Columns("NOM_MONEDA").Index)
            sFlg_TipMondoc = GridEx1.Value(GridEx1.Columns("FLG_TIPMONDOC").Index)
            sDes_TipDoc = GridEx1.Value(GridEx1.Columns("DES_TIPDOC").Index)
            sSer_Docum = GridEx1.Value(GridEx1.Columns("SER_DOCUM").Index)
            sNum_Docum = GridEx1.Value(GridEx1.Columns("NUM_DOCUM").Index)
            sAno_RegistroDocum = GridEx1.Value(GridEx1.Columns("ANO_REGISTRO").Index)
            sPeriodo_RegistroDocum = GridEx1.Value(GridEx1.Columns("MES_REGISTRO").Index)
            sNum_RegistroDocum = GridEx1.Value(GridEx1.Columns("NUM_REGISTRO").Index)
            sFec_Documento = GridEx1.Value(GridEx1.Columns("FEC_DOCUMENTO").Index)
            sFec_Registro = GridEx1.Value(GridEx1.Columns("FEC_REGISTRO").Index)
            bOk = True
            Unload Me
        Case "CANCELAR"
            Unload Me
    End Select
End Sub

Private Sub GridEX1_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        acbOkCancel_ActionClick 0, 0, "ACEPTAR"
    End If
End Sub
Private Sub GridEX1_DblClick()
    If GridEx1.RowCount = 0 Then Exit Sub
        
    AsociarDocum sNum_Corre_Financiamiento, GridEx1.Value(GridEx1.Columns("num_corre").Index), GridEx1.Value(GridEx1.Columns("importe_pendiente").Index)
        
    
End Sub

Public Function AsociarDocum(sNum_Corre_Financiamientos As String, sNum_Corre As String, dImporte As Double) As Boolean
On Error GoTo errores

ExecuteSQL cCONNECT, "Fi_Up_Man_Docum_Cartas 'I','" & sNum_Corre_Financiamiento & "','','','" & dImporte & "','','0','','" & sNum_Corre & "'"

oParent.Buscar

Exit Function

errores:
    errores err.Number
End Function


