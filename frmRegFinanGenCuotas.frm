VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{144A86C7-1AF0-44BA-9AA8-AF3AAF6043B8}#1.0#0"; "NumBox.ocx"
Begin VB.Form frmRegFinanGenCuotas 
   Caption         =   "Genera Cuotas"
   ClientHeight    =   3990
   ClientLeft      =   2295
   ClientTop       =   1635
   ClientWidth     =   4215
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   3990
   ScaleWidth      =   4215
   Begin VB.Frame Frame1 
      Height          =   3255
      Left            =   120
      TabIndex        =   8
      Top             =   0
      Width           =   3975
      Begin VB.TextBox txtNro_Cuota_Inicial 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   2400
         TabIndex        =   6
         Text            =   "1"
         Top             =   2760
         Width           =   1425
      End
      Begin VB.TextBox txtImporte_Cuota 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   2400
         TabIndex        =   15
         Text            =   "0"
         Top             =   1680
         Width           =   1425
      End
      Begin VB.TextBox txtNro_Dias_Cuota 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   2400
         TabIndex        =   4
         Text            =   "0"
         Top             =   2040
         Width           =   1425
      End
      Begin VB.TextBox txtImporte_Comision 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   2400
         TabIndex        =   3
         Text            =   "0"
         Top             =   1320
         Width           =   1425
      End
      Begin VB.TextBox txtNro_Cuotas 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   2400
         TabIndex        =   1
         Text            =   "0"
         Top             =   600
         Width           =   1425
      End
      Begin VB.TextBox txtImporte_Base 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   2400
         TabIndex        =   0
         Text            =   "0"
         Top             =   240
         Width           =   1425
      End
      Begin VB.TextBox txtPorc_Interes 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   2400
         TabIndex        =   2
         Text            =   "0"
         Top             =   960
         Width           =   1425
      End
      Begin NumBoxProject.NumBox txtFec_Inicio 
         Height          =   285
         Left            =   2400
         TabIndex        =   5
         Top             =   2400
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   503
         TypeVal         =   3
         Mask            =   "99/99/9999"
         Formato         =   "dd/MM/yyyy"
         AllowedMask     =   -1
         MaskLen         =   10
         Aling           =   2
         Text            =   ""
         CanEmpty        =   -1
         ShowError       =   0
         Locked          =   0   'False
         Enabled         =   -1  'True
         BackColor       =   -2147483633
         ForeColor       =   -2147483630
         DecimalNumber   =   0
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Nro Cuota Inicial :"
         Height          =   195
         Left            =   240
         TabIndex        =   17
         Top             =   2805
         Width           =   1260
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Importe Cuota :"
         Height          =   195
         Left            =   240
         TabIndex        =   16
         Top             =   1725
         Width           =   1080
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Nro Dias Cuota :"
         Height          =   195
         Left            =   240
         TabIndex        =   14
         Top             =   2085
         Width           =   1170
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Fecha Primera Cuota :"
         Height          =   195
         Left            =   240
         TabIndex        =   13
         Top             =   2415
         Width           =   1575
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Importe Comision Cuota :"
         Height          =   195
         Left            =   240
         TabIndex        =   12
         Top             =   1335
         Width           =   1755
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Nro Cuotas :"
         Height          =   195
         Left            =   240
         TabIndex        =   11
         Top             =   645
         Width           =   885
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Importe Base :"
         Height          =   195
         Left            =   240
         TabIndex        =   10
         Top             =   285
         Width           =   1020
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "% Interes Cuota :"
         Height          =   195
         Left            =   240
         TabIndex        =   9
         Top             =   975
         Width           =   1200
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   960
      TabIndex        =   7
      Top             =   3360
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmRegFinanGenCuotas.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmRegFinanGenCuotas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public strNum_Corre As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

On Error GoTo dprDepurar

Dim strSQL As String

Select Case ActionName

Case Is = "ACEPTAR"
  If MsgBox("Esta seguro de Generar las Cuotas ", vbYesNo, "AVISO") = vbYes Then
      strSQL = "Fi_Genera_Docum_Cuotas '" & strNum_Corre & "'," & txtImporte_Base & "," & txtNro_Cuotas & "," _
                & txtPorc_Interes & "," & txtImporte_Comision & "," & txtImporte_Cuota & "," & txtNro_Dias_Cuota & ",'" & txtFec_Inicio.Text & "'"
      ExecuteCommandSQL cCONNECT, strSQL
    Unload Me
  End If
Case Is = "CANCELAR"
  Unload Me
End Select

Exit Sub

Resume

dprDepurar:

errores Err.Number

End Sub

Private Sub txtFec_Inicio_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtImporte_Base_Change()
  If txtImporte_Base = "" Then txtImporte_Base = 0
  Actualiza_Cuota
End Sub
Private Sub txtImporte_Base_GotFocus()
  SendKeys "{HOME}+{END}"
End Sub

Private Sub txtImporte_Base_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  SoloNumeros txtImporte_Base, KeyAscii, True, 2, 9
End Sub

Private Sub txtImporte_Comision_Change()
  If txtImporte_Comision = "" Then txtImporte_Comision = 0
  Actualiza_Cuota
End Sub

Private Sub txtImporte_Comision_GotFocus()
  SendKeys "{HOME}+{END}"
End Sub

Private Sub txtImporte_Comision_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  SoloNumeros txtImporte_Comision, KeyAscii, True, 4, 6
End Sub

Private Sub txtImporte_Cuota_Change()
  If txtImporte_Cuota = "" Then txtImporte_Cuota = 0
End Sub

Private Sub txtImporte_Cuota_GotFocus()
  SendKeys "{HOME}+{END}"
End Sub

Private Sub txtImporte_Cuota_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  SoloNumeros txtImporte_Cuota, KeyAscii, True, 4, 6
End Sub

Private Sub txtNro_Cuota_Inicial_Change()
  If txtNro_Cuota_Inicial = "" Then txtNro_Cuota_Inicial = 1
End Sub
Private Sub txtNro_Cuota_Inicial_GotFocus()
  SendKeys "{HOME}+{END}"
End Sub

Private Sub txtNro_Cuota_Inicial_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  SoloNumeros txtNro_Cuota_Inicial, KeyAscii, False, 0, 12
End Sub

Private Sub txtNro_Cuotas_Change()
  If txtNro_Cuotas = "" Then txtNro_Cuotas = 0
  Actualiza_Cuota
End Sub

Private Sub txtNro_Cuotas_GotFocus()
  SendKeys "{HOME}+{END}"
End Sub

Private Sub txtNro_Cuotas_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  SoloNumeros txtNro_Cuotas, KeyAscii, False, 0, 3
End Sub


Private Sub txtNro_Dias_Cuota_Change()
  If txtNro_Dias_Cuota = "" Then txtNro_Dias_Cuota = 0
End Sub

Private Sub txtNro_Dias_Cuota_GotFocus()
  SendKeys "{HOME}+{END}"
End Sub

Private Sub txtNro_Dias_Cuota_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  SoloNumeros txtNro_Dias_Cuota, KeyAscii, False, 0, 3
End Sub

Private Sub txtPorc_Interes_Change()
  If txtPorc_Interes = "" Then txtPorc_Interes = 0
  Actualiza_Cuota
End Sub

Private Sub txtPorc_Interes_GotFocus()
  SendKeys "{HOME}+{END}"
End Sub

Private Sub txtPorc_Interes_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  SoloNumeros txtPorc_Interes, KeyAscii, True, 4, 6
End Sub

Sub Actualiza_Cuota()
  txtImporte_Cuota = CDbl(txtImporte_Base) + CDbl(txtImporte_Comision) + CDbl(txtPorc_Interes)
End Sub

