VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmAutorizarCheques 
   Caption         =   "Autorización de Cheques"
   ClientHeight    =   4860
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   13050
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4860
   ScaleWidth      =   13050
   StartUpPosition =   2  'CenterScreen
   Begin GridEX20.GridEX GridEX1 
      Height          =   3915
      Left            =   30
      TabIndex        =   0
      Top             =   30
      Width           =   12960
      _ExtentX        =   22860
      _ExtentY        =   6906
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      HoldSortSettings=   -1  'True
      DefaultGroupMode=   1
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmAutorizarCheques.frx":0000
      Column(2)       =   "frmAutorizarCheques.frx":00C8
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmAutorizarCheques.frx":016C
      FormatStyle(2)  =   "frmAutorizarCheques.frx":02A4
      FormatStyle(3)  =   "frmAutorizarCheques.frx":0354
      FormatStyle(4)  =   "frmAutorizarCheques.frx":0408
      FormatStyle(5)  =   "frmAutorizarCheques.frx":04E0
      FormatStyle(6)  =   "frmAutorizarCheques.frx":0598
      FormatStyle(7)  =   "frmAutorizarCheques.frx":0678
      FormatStyle(8)  =   "frmAutorizarCheques.frx":0724
      ImageCount      =   0
      PrinterProperties=   "frmAutorizarCheques.frx":07D4
   End
   Begin FunctionsButtons.FunctButt FunctButt4 
      Height          =   510
      Left            =   4658
      TabIndex        =   1
      Top             =   4140
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   900
      Custom          =   $"frmAutorizarCheques.frx":09AC
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmAutorizarCheques"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub FunctButt4_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "AUTORIZAR"
            AutorizarCheques
        Case "ELIMINARAUTORIZACION"
            ElminarAutorizacion
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub AutorizarCheques()
On Error GoTo errx
Dim ssql As String
Dim i As Long
Dim vResp As Variant

vResp = MsgBox("Confirma Autorización de Cheques ? ", vbYesNo + vbQuestion)
If vResp = vbNo Then Exit Sub

GridEX1.Row = 1
For i = 1 To Me.GridEX1.RowCount
    If GridEX1.Value(GridEX1.Columns("SEL.").Index) <> 0 Then
        ssql = "FI_Autorizar_Cheque_Diverso $"
        ssql = VBsprintf(ssql, GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index))
        ExecuteSQL cCONNECT, ssql
    End If
    GridEX1.MoveNext
Next
Mensaje kMESSAGE_INF_PROCESS_SATISFACTO
Buscar

Exit Sub
errx:
    errores Err.Number
End Sub


Private Sub ElminarAutorizacion()
On Error GoTo errx
Dim ssql As String
Dim i As Long
Dim vResp As Variant

vResp = MsgBox("Confirma Eliminación de Autorización ? ", vbYesNo + vbQuestion)
If vResp = vbNo Then Exit Sub

GridEX1.Row = 1
For i = 1 To Me.GridEX1.RowCount
    If GridEX1.Value(GridEX1.Columns("SEL.").Index) <> 0 Then
        ssql = "FI_Revertir_Autorizacion_Cheque_Diverso $"
        ssql = VBsprintf(ssql, GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index))
        ExecuteSQL cCONNECT, ssql
    End If
    GridEX1.MoveNext
Next
Mensaje kMESSAGE_INF_PROCESS_SATISFACTO
Buscar
Exit Sub
errx:
    errores Err.Number
End Sub

Public Sub Buscar()
On Error GoTo errx
Dim strSQL As String

strSQL = "Fi_Muestra_Cheques_Diversos_Por_Autorizar "
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX1.Columns("NUM_TRANSACCION").Visible = False
GridEX1.Columns("Fec_Operacion").Width = 1000
GridEX1.Columns("Cod_Banco").Visible = False
GridEX1.Columns("nom_banco").Width = 2500
GridEX1.Columns("Sec_Cuenta_Banco").Visible = False
GridEX1.Columns("cod_cuenta").Width = 2000
GridEX1.Columns("cod_moneda").Width = 800
GridEX1.Columns("cod_cuenta_Interbancario").Visible = False
GridEX1.Columns("Sec_Chequera").Visible = False
GridEX1.Columns("Importe").Width = 1000
GridEX1.Columns("Importe").Format = "###,###.00"
GridEX1.Columns("Des_Anexo").Width = 3000
GridEX1.Columns("observaciones").Width = 3000
GridEX1.Columns("cod_tipanex").Width = 500
GridEX1.Columns("cod_anxo").Width = 800

GridEX1.Columns("SEL.").ColumnType = jgexCheckBox
GridEX1.Columns("SEL.").Visible = True
GridEX1.Columns("SEL.").EditType = jgexEditCheckBox
GridEX1.Columns("SEL.").Width = 500



Exit Sub
errx:
    errores Err.Number
End Sub

Private Sub GridEX1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
    If GridEX1.Columns("SEL.").Index <> ColIndex Then
        Cancel = True
    Else
        Cancel = False
    End If
End Sub

