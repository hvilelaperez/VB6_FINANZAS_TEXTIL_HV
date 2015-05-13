VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form frmShowRetencionesReservadas 
   Caption         =   "Retenciones IGV Reservadas"
   ClientHeight    =   6540
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8265
   LinkTopic       =   "Form1"
   ScaleHeight     =   6540
   ScaleWidth      =   8265
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraReservaGenerado 
      Caption         =   "Ingrese el Número del Certificado a Reservar"
      Height          =   1965
      Left            =   1920
      TabIndex        =   10
      Top             =   1560
      Visible         =   0   'False
      Width           =   5160
      Begin VB.TextBox txtRes_Glosa 
         Height          =   300
         Left            =   795
         MaxLength       =   100
         TabIndex        =   16
         Top             =   720
         Width           =   4110
      End
      Begin VB.TextBox txtRes_Numero 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   3000
         MaxLength       =   8
         TabIndex        =   12
         Top             =   345
         Width           =   1890
      End
      Begin VB.TextBox txtRes_Serie 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   780
         MaxLength       =   4
         TabIndex        =   11
         Top             =   345
         Width           =   720
      End
      Begin FunctionsButtons.FunctButt funcReservaCertifGener 
         Height          =   480
         Left            =   1560
         TabIndex        =   13
         Top             =   1320
         Width           =   2085
         _ExtentX        =   3678
         _ExtentY        =   847
         Custom          =   $"frmShowRetencionesReservadas.frx":0000
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1000
         ControlHeigth   =   450
         ControlSeparator=   40
      End
      Begin VB.Label Label4 
         Caption         =   "Glosa"
         Height          =   315
         Left            =   150
         TabIndex        =   17
         Top             =   750
         Width           =   675
      End
      Begin VB.Label Label3 
         Caption         =   "Numero :"
         Height          =   255
         Left            =   2220
         TabIndex        =   15
         Top             =   360
         Width           =   855
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Serie :"
         Height          =   195
         Left            =   150
         TabIndex        =   14
         Top             =   360
         Width           =   450
      End
   End
   Begin VB.Frame fraAnulacion 
      Caption         =   "Anular Certificado de Retención "
      Height          =   1695
      Left            =   1320
      TabIndex        =   6
      Top             =   495
      Visible         =   0   'False
      Width           =   4950
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   1260
         TabIndex        =   7
         Top             =   900
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmShowRetencionesReservadas.frx":0099
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin MSComCtl2.DTPicker txtFec_Anulacion 
         Height          =   315
         Left            =   2070
         TabIndex        =   8
         Top             =   405
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         _Version        =   393216
         Format          =   163119105
         CurrentDate     =   37543
      End
      Begin VB.Label Label2 
         Caption         =   "Fecha de Anulación"
         Height          =   390
         Left            =   1125
         TabIndex        =   9
         Top             =   360
         Width           =   975
      End
   End
   Begin VB.Frame fraReservar 
      Caption         =   "Reservar Cheque"
      Height          =   1695
      Left            =   1320
      TabIndex        =   0
      Top             =   2400
      Visible         =   0   'False
      Width           =   4950
      Begin VB.TextBox txtGlosa 
         Height          =   300
         Left            =   720
         MaxLength       =   100
         TabIndex        =   1
         Top             =   420
         Width           =   3990
      End
      Begin FunctionsButtons.FunctButt FuncConciliacion 
         Height          =   510
         Left            =   1260
         TabIndex        =   2
         Top             =   900
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmShowRetencionesReservadas.frx":012F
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
      Height          =   5235
      Left            =   30
      TabIndex        =   4
      Top             =   30
      Width           =   8160
      _ExtentX        =   14393
      _ExtentY        =   9234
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
      Column(1)       =   "frmShowRetencionesReservadas.frx":01C5
      Column(2)       =   "frmShowRetencionesReservadas.frx":028D
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmShowRetencionesReservadas.frx":0331
      FormatStyle(2)  =   "frmShowRetencionesReservadas.frx":0469
      FormatStyle(3)  =   "frmShowRetencionesReservadas.frx":0519
      FormatStyle(4)  =   "frmShowRetencionesReservadas.frx":05CD
      FormatStyle(5)  =   "frmShowRetencionesReservadas.frx":06A5
      FormatStyle(6)  =   "frmShowRetencionesReservadas.frx":075D
      FormatStyle(7)  =   "frmShowRetencionesReservadas.frx":083D
      FormatStyle(8)  =   "frmShowRetencionesReservadas.frx":08E9
      ImageCount      =   0
      PrinterProperties=   "frmShowRetencionesReservadas.frx":0999
   End
   Begin FunctionsButtons.FunctButt FunctButt4 
      Height          =   690
      Left            =   960
      TabIndex        =   5
      Top             =   5520
      Width           =   6255
      _ExtentX        =   11033
      _ExtentY        =   1217
      Custom          =   $"frmShowRetencionesReservadas.frx":0B71
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   670
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmShowRetencionesReservadas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public sCod_Banco As String
Public sSec_Cuenta_BAnco As String
Public sSec_Chequera As String
Public sCod_TipDoc As String

Sub Buscar()
On Error GoTo ErrBuscar
Dim strSQL As String

strSQL = "Fi_Muestra_Certificados_Reservados'" & sCod_TipDoc & "'"
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX1.Columns("Cod_TipDoc").Width = 1200
GridEX1.Columns("Ser_Docum").Width = 1200
GridEX1.Columns("Num_Docum").Width = 1500
GridEX1.Columns("Glosa").Width = 4000

Exit Sub
ErrBuscar:
    MsgBox err.Description, vbCritical, "Busqueda"
End Sub

Private Sub Form_Load()
txtFec_Anulacion.Value = Date
End Sub

Private Sub FuncConciliacion_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            Reservar
        Case "CANCELAR"
            Me.fraReservar.Visible = False
    End Select
End Sub

Private Sub funcReservaCertifGener_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            Call GrabarReservaGenerada
        Case "CANCELAR"
            Me.fraReservaGenerado.Visible = False
    End Select
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            AnularCertificado
        Case "CANCELAR"
            Me.fraAnulacion.Visible = False
    End Select
End Sub

Private Sub FunctButt4_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "RESERVAR"
            Me.fraReservar.Visible = True
        Case "ELIMINARRESERVA"
            EliminarReserva
        Case "ANULAR"
            Me.fraAnulacion.Visible = True
        Case "RESERVARGEN"
            Me.fraReservaGenerado.Visible = True
            txtRes_Serie.Text = ""
            txtRes_Numero.Text = ""
            txtRes_Glosa.Text = ""
            txtRes_Serie.SetFocus
        Case "SALIR"
            Unload Me
    End Select
End Sub


Private Sub Reservar()
On Error GoTo err
Dim sSQL As String
Dim vResp As String
vResp = MsgBox("Confirma Reserva de Certificado de Retencion IGV ?", vbYesNo + vbQuestion)

If vResp = vbNo Then Exit Sub

sSQL = "Fi_MAN_Certificados_Reservados '$','$','$','$','$'"
sSQL = VBsprintf(sSQL, "I", sCod_TipDoc, "", "", txtGlosa.Text)
  
ExecuteCommandSQL cCONNECT, sSQL
Mensaje KMESSAGE_INF_PROCESS_SATISFACTO
Me.fraReservar.Visible = False
Buscar

Exit Sub
err:
    errores err.Number
End Sub
Private Sub GrabarReservaGenerada()
On Error GoTo err
Dim sSQL As String
Dim vResp As String
vResp = MsgBox("Confirma Reserva de Certificado de Retencion IGV ?", vbYesNo + vbQuestion)

If vResp = vbNo Then Exit Sub

sSQL = "Fi_MAN_Certificados_Reservados_Generados '$','$','$','$','$'"
sSQL = VBsprintf(sSQL, "I", sCod_TipDoc, txtRes_Serie.Text, txtRes_Numero.Text, txtRes_Glosa.Text)
  
ExecuteCommandSQL cCONNECT, sSQL
Mensaje KMESSAGE_INF_PROCESS_SATISFACTO
Me.fraReservaGenerado.Visible = False
Call Buscar

Exit Sub
err:
    errores err.Number
End Sub


Private Sub EliminarReserva()
On Error GoTo err
Dim sSQL As String
Dim vResp As String
Dim sSerie As String
Dim sNumerO As String

sSerie = GridEX1.Value(GridEX1.Columns("SER_DOCUM").Index)
sNumerO = GridEX1.Value(GridEX1.Columns("NUM_DOCUM").Index)

vResp = MsgBox("Confirma Eliminación de Reserva de Nro de Cheque? . Debera eliminar Manualmente el cheque cuya reserva esta por eliminar.", vbYesNo + vbQuestion)

If vResp = vbNo Then Exit Sub

sSQL = "Fi_MAN_Certificados_Reservados  '$','$','$','$','$'"
sSQL = VBsprintf(sSQL, "D", sCod_TipDoc, sSerie, sNumerO, , "")
  
ExecuteCommandSQL cCONNECT, sSQL
Mensaje KMESSAGE_INF_PROCESS_SATISFACTO
Buscar

Exit Sub
err:
    errores err.Number
End Sub


Private Sub AnularCertificado()
On Error GoTo err
Dim sSQL As String
Dim vResp As String
Dim sSerie As String
Dim sNumerO As String

sSerie = GridEX1.Value(GridEX1.Columns("SER_DOCUM").Index)
sNumerO = GridEX1.Value(GridEX1.Columns("NUM_DOCUM").Index)

vResp = MsgBox("Confirma ANULACION DE CERTIFICADO DE RETENCION ? . Debera eliminar Manualmente el cheque cuya reserva esta por eliminar.", vbYesNo + vbQuestion)

If vResp = vbNo Then Exit Sub

sSQL = "Fi_MAN_Certificados_Reservados  '$','$','$','$','$','$','$'"
sSQL = VBsprintf(sSQL, "A", sCod_TipDoc, sSerie, sNumerO, "", txtFec_Anulacion.Value, vusu)
  
ExecuteCommandSQL cCONNECT, sSQL
Mensaje KMESSAGE_INF_PROCESS_SATISFACTO
Buscar
Me.fraAnulacion.Visible = False

Exit Sub
err:
    errores err.Number
End Sub

Private Sub txtRes_Numero_GotFocus()
    SelectionText txtRes_Numero
End Sub

Private Sub txtRes_Numero_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtRes_Numero = StrZero(txtRes_Numero, 8)
        txtRes_Glosa.SetFocus
    End If
End Sub

Private Sub txtRes_Serie_GotFocus()
    SelectionText txtRes_Serie
End Sub

Private Sub txtRes_Serie_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If Left(UCase(txtRes_Serie), 1) = "R" Then
           txtRes_Serie = UCase(Left(txtRes_Serie, 1) + Format(mid(txtRes_Serie, 2, 20), "000"))
        Else
           txtRes_Serie = Format(txtRes_Serie, "000")
        End If
        'txtRes_Serie = StrZero(txtRes_Serie, 3)
        txtRes_Numero.SetFocus
    End If
End Sub
