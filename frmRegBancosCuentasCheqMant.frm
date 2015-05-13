VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmRegBancosCuentasCheqMant 
   ClientHeight    =   3450
   ClientLeft      =   1575
   ClientTop       =   1845
   ClientWidth     =   3855
   LinkTopic       =   "Form1"
   ScaleHeight     =   3450
   ScaleWidth      =   3855
   Begin VB.Frame Frame1 
      Height          =   2535
      Left            =   120
      TabIndex        =   5
      Top             =   0
      Width           =   3615
      Begin VB.TextBox txtUlt_Numero 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1770
         TabIndex        =   3
         Text            =   "0"
         Top             =   1920
         Width           =   1155
      End
      Begin VB.CheckBox chkDiferido 
         Alignment       =   1  'Right Justify
         Caption         =   "Diferido"
         Height          =   375
         Left            =   240
         TabIndex        =   0
         Top             =   360
         Width           =   1695
      End
      Begin VB.CheckBox chkActivo 
         Alignment       =   1  'Right Justify
         Caption         =   "Activo"
         Height          =   375
         Left            =   240
         TabIndex        =   1
         Top             =   840
         Width           =   1695
      End
      Begin VB.TextBox txtSerie 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   1770
         MaxLength       =   4
         TabIndex        =   2
         Top             =   1440
         Width           =   600
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Ult Numero :"
         Height          =   195
         Left            =   240
         TabIndex        =   7
         Top             =   1965
         Width           =   885
      End
      Begin VB.Label Label11 
         Caption         =   "Serie :"
         Height          =   255
         Left            =   240
         TabIndex        =   6
         Top             =   1455
         Width           =   735
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   600
      TabIndex        =   4
      Top             =   2760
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
End
Attribute VB_Name = "frmRegBancosCuentasCheqMant"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public strBanco_Cod As String, StrOption As String, strSec_Cuenta_Banco As String, strSec_Chequera As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

On Error GoTo dprDepurar

Dim strSQL As String

Select Case ActionName

Case Is = "ACEPTAR"
  If MsgBox("Esta seguro de Guardar esta Chequera ", vbYesNo, "AVISO") = vbYes Then
      Grabar
    Unload Me
  End If
Case Is = "CANCELAR"
  Unload Me
End Select

Exit Sub

Resume

dprDepurar:

errores err.Number

End Sub
Sub Grabar()
 
Dim Rs As New ADODB.Recordset, strSQL As String

strSQL = "Fi_Up_Man_Bancos_Cuentas_Chequeras '" & StrOption & "','" & strBanco_Cod & "','" & strSec_Cuenta_Banco & "','" & strSec_Chequera & "','" & IIf(chkDiferido, "S", "N") & "','" & IIf(chkActivo, "S", "N") & "','" & txtSerie & "'," & txtUlt_Numero
        
Set Rs = CargarRecordSetDesconectado(strSQL, cCONNECT)

If Not Rs.EOF And Not Rs.BOF Then strSec_Chequera = Rs!Sec_Chequera
       
End Sub

Private Sub txtSerie_Change()
  If txtSerie = "" Then txtSerie = 0
End Sub

Private Sub txtSerie_GotFocus()
  SendKeys "{HOME}+{END}"
End Sub

Private Sub txtSerie_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  SoloNumeros txtSerie, KeyAscii, False, 0, 3
End Sub

Private Sub txtSerie_LostFocus()
  txtSerie = Format(txtSerie, "000")
End Sub

Private Sub txtUlt_Numero_Change()
  If txtUlt_Numero = "" Then txtUlt_Numero = 0
End Sub

Private Sub txtUlt_Numero_GotFocus()
  SendKeys "{HOME}+{END}"
End Sub

Private Sub txtUlt_Numero_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  SoloNumeros txtUlt_Numero, KeyAscii, False, 0, 10
End Sub

