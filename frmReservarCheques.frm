VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmReservarCheques 
   Caption         =   "Cheques Reservados"
   ClientHeight    =   5040
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5625
   LinkTopic       =   "Form1"
   ScaleHeight     =   5040
   ScaleWidth      =   5625
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraReservar 
      Caption         =   "Reservar Cheque"
      Height          =   1695
      Left            =   180
      TabIndex        =   2
      Top             =   2700
      Visible         =   0   'False
      Width           =   4950
      Begin VB.TextBox txtGlosa 
         Height          =   300
         Left            =   720
         MaxLength       =   100
         TabIndex        =   4
         Top             =   420
         Width           =   3990
      End
      Begin FunctionsButtons.FunctButt FuncConciliacion 
         Height          =   510
         Left            =   1260
         TabIndex        =   5
         Top             =   900
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   "0~0~ACEPTAR~True~True~&Aceptar~0~0~1~~0~False~False~&Aceptar~~1~0~CANCELAR~True~True~&Cancelar~0~0~2~~0~False~False~&Cancelar~"
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label1 
         Caption         =   "Glosa"
         Height          =   315
         Left            =   165
         TabIndex        =   3
         Top             =   465
         Width           =   675
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   3915
      Left            =   75
      TabIndex        =   0
      Top             =   90
      Width           =   5430
      _ExtentX        =   9578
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
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmReservarCheques.frx":0000
      Column(2)       =   "frmReservarCheques.frx":00C8
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmReservarCheques.frx":016C
      FormatStyle(2)  =   "frmReservarCheques.frx":02A4
      FormatStyle(3)  =   "frmReservarCheques.frx":0354
      FormatStyle(4)  =   "frmReservarCheques.frx":0408
      FormatStyle(5)  =   "frmReservarCheques.frx":04E0
      FormatStyle(6)  =   "frmReservarCheques.frx":0598
      FormatStyle(7)  =   "frmReservarCheques.frx":0678
      FormatStyle(8)  =   "frmReservarCheques.frx":0724
      ImageCount      =   0
      PrinterProperties=   "frmReservarCheques.frx":07D4
   End
   Begin FunctionsButtons.FunctButt FunctButt4 
      Height          =   510
      Left            =   945
      TabIndex        =   1
      Top             =   4260
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   900
      Custom          =   $"frmReservarCheques.frx":09AC
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmReservarCheques"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public sCod_Banco As String
Public sSec_Cuenta_BAnco As String
Public sSec_Chequera As String

Sub Buscar()
On Error GoTo ErrBuscar
Dim strSQL As String

strSQL = "Fi_Muestra_Cheques_Reservados '" & sCod_Banco & "','" & sSec_Cuenta_BAnco & "','" & sSec_Chequera & "'"
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

Exit Sub
ErrBuscar:
    MsgBox err.Description, vbCritical, "Busqueda"
End Sub

Private Sub FuncConciliacion_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            Reservar
        Case "CANCELAR"
            Me.fraReservar.Visible = False
    End Select
End Sub

Private Sub FunctButt4_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "RESERVAR"
            Me.fraReservar.Visible = True
        Case "ELIMINARRESERVA"
            EliminarReserva
        Case "SALIR"
            Unload Me
    End Select
End Sub


Private Sub Reservar()
On Error GoTo err
Dim sSql As String
Dim vResp As String
vResp = MsgBox("Confirma Reserva de Nro de Cheque", vbYesNo + vbQuestion)

If vResp = vbNo Then Exit Sub

sSql = "Fi_MAN_Cheques_Reservados '$','$','$','$','$',$,'$'"
sSql = VBsprintf(sSql, "I", sCod_Banco, sSec_Cuenta_BAnco, sSec_Chequera, "", 0, txtGlosa.Text)
  
ExecuteCommandSQL cCONNECT, sSql
Mensaje KMESSAGE_INF_PROCESS_SATISFACTO
Me.fraReservar.Visible = False
Buscar

Exit Sub
err:
    errores err.Number
End Sub


Private Sub EliminarReserva()
On Error GoTo err
Dim sSql As String
Dim vResp As String
vResp = MsgBox("Confirma Eliminación de Reserva de Nro de Cheque? . Debera eliminar Manualmente el cheque cuya reserva esta por eliminar.", vbYesNo + vbQuestion)

If vResp = vbNo Then Exit Sub

sSql = "Fi_MAN_Cheques_Reservados '$','$','$','$','$',$,'$'"
sSql = VBsprintf(sSql, "D", sCod_Banco, sSec_Cuenta_BAnco, sSec_Chequera, GridEX1.Value(GridEX1.Columns("SERIE").Index), GridEX1.Value(GridEX1.Columns("NUM_CHEQUE").Index), "")
  
ExecuteCommandSQL cCONNECT, sSql
Mensaje KMESSAGE_INF_PROCESS_SATISFACTO
Buscar

Exit Sub
err:
    errores err.Number
End Sub

