VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{144A86C7-1AF0-44BA-9AA8-AF3AAF6043B8}#1.0#0"; "NumBox.ocx"
Begin VB.Form frmRegFinanDetalleCuotasMant 
   ClientHeight    =   3390
   ClientLeft      =   1335
   ClientTop       =   1680
   ClientWidth     =   4515
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   3390
   ScaleWidth      =   4515
   Begin VB.Frame Frame1 
      Height          =   2655
      Left            =   120
      TabIndex        =   7
      Top             =   0
      Width           =   4335
      Begin VB.TextBox txtImporte_Cuota 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   2970
         TabIndex        =   4
         Text            =   "0"
         Top             =   1680
         Width           =   1305
      End
      Begin VB.TextBox txtImporte_Comision 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   2970
         TabIndex        =   3
         Text            =   "0"
         Top             =   1320
         Width           =   1305
      End
      Begin VB.TextBox txtNro_Cuotas 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   2970
         TabIndex        =   0
         Text            =   "0"
         Top             =   240
         Width           =   1305
      End
      Begin VB.TextBox txtImporte_Base 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   2970
         TabIndex        =   1
         Text            =   "0"
         Top             =   600
         Width           =   1305
      End
      Begin VB.TextBox txtPorc_Interes 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   2970
         TabIndex        =   2
         Text            =   "0"
         Top             =   960
         Width           =   1305
      End
      Begin NumBoxProject.NumBox txtFec_Ven 
         Height          =   285
         Left            =   2970
         TabIndex        =   5
         Top             =   2040
         Width           =   1305
         _ExtentX        =   2302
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
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Importe Cuota :"
         Height          =   195
         Left            =   240
         TabIndex        =   13
         Top             =   1725
         Width           =   1080
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Fecha Vencimiento :"
         Height          =   195
         Left            =   240
         TabIndex        =   12
         Top             =   2055
         Width           =   1455
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Importe Comision :"
         Height          =   195
         Left            =   240
         TabIndex        =   11
         Top             =   1335
         Width           =   1290
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Nro Cuota :"
         Height          =   195
         Left            =   240
         TabIndex        =   10
         Top             =   285
         Width           =   810
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Importe Base :"
         Height          =   195
         Left            =   240
         TabIndex        =   9
         Top             =   645
         Width           =   1020
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Importe Interes :"
         Height          =   195
         Left            =   240
         TabIndex        =   8
         Top             =   975
         Width           =   1140
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   960
      TabIndex        =   6
      Top             =   2760
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmRegFinanDetalleCuotasMant.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmRegFinanDetalleCuotasMant"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public strNum_Corre As String, IntNro_Cuota As Integer, StrOption As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

On Error GoTo dprDepurar

Dim strSQL As String

Select Case ActionName

Case Is = "ACEPTAR"
  If MsgBox("Esta seguro de Guardar esta cuota ", vbYesNo, "AVISO") = vbYes Then
      Grabar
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
Sub Grabar()
 
Dim Rs As New ADODB.Recordset, strSQL As String

strSQL = "Fi_Up_Man_Docum_Cuotas '" & StrOption & "','" & strNum_Corre & "'," & txtNro_Cuotas & "," & txtImporte_Base & "," _
          & txtPorc_Interes & "," & txtImporte_Comision & "," & txtImporte_Cuota & ",'" & txtFec_Ven.Text & "'"
        
Set Rs = CargarRecordSetDesconectado(strSQL, cCONNECT)

If Not Rs.EOF And Not Rs.BOF Then IntNro_Cuota = Rs!Num_Cuota
       
End Sub


Private Sub txtFec_Ven_KeyPress(KeyAscii As Integer)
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
  SoloNumeros txtImporte_Base, KeyAscii, True, 2, 18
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
  SoloNumeros txtImporte_Comision, KeyAscii, True, 4, 9
End Sub

Private Sub txtNro_Cuotas_Change()
  If txtNro_Cuotas = "" Then txtNro_Cuotas = 0
End Sub

Private Sub txtNro_Cuotas_GotFocus()
  SendKeys "{HOME}+{END}"
End Sub

Private Sub txtNro_Cuotas_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  SoloNumeros txtNro_Cuotas, KeyAscii, False, 0, 9
End Sub

Private Sub txtImporte_Cuota_Change()
  If txtImporte_Cuota = "" Then txtImporte_Cuota = 0
End Sub

Private Sub txtImporte_Cuota_GotFocus()
  SendKeys "{HOME}+{END}"
End Sub

Private Sub txtImporte_Cuota_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  SoloNumeros txtImporte_Cuota, KeyAscii, False, 2, 18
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
  SoloNumeros txtPorc_Interes, KeyAscii, True, 4, 9
End Sub

Sub Actualiza_Cuota()
  txtImporte_Cuota = CDbl(txtImporte_Base) + CDbl(txtImporte_Comision) + CDbl(txtPorc_Interes)
End Sub
