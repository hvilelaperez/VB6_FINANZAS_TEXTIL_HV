VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmRegBancosCuentasMant 
   ClientHeight    =   3270
   ClientLeft      =   1305
   ClientTop       =   1365
   ClientWidth     =   7770
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   3270
   ScaleWidth      =   7770
   Begin VB.Frame Frame1 
      Height          =   2655
      Left            =   120
      TabIndex        =   7
      Top             =   0
      Width           =   7455
      Begin VB.TextBox txtCuentaCont_Des 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   3135
         MaxLength       =   30
         TabIndex        =   5
         Top             =   2160
         Width           =   2970
      End
      Begin VB.TextBox txtCuentaCont_Cod 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1920
         MaxLength       =   11
         TabIndex        =   4
         Top             =   2160
         Width           =   1080
      End
      Begin VB.TextBox txtCuenta_Interbancaria 
         Height          =   285
         Left            =   1920
         MaxLength       =   80
         TabIndex        =   1
         Top             =   1200
         Width           =   5025
      End
      Begin VB.TextBox txtDes_Moneda 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   2640
         TabIndex        =   3
         Top             =   1695
         Width           =   4305
      End
      Begin VB.TextBox txtCod_Moneda 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   1920
         MaxLength       =   4
         TabIndex        =   2
         Top             =   1680
         Width           =   600
      End
      Begin VB.TextBox txtBanco 
         BackColor       =   &H80000014&
         Enabled         =   0   'False
         Height          =   285
         Left            =   1920
         TabIndex        =   9
         Top             =   240
         Width           =   3330
      End
      Begin VB.TextBox txtNro_Cuenta 
         Height          =   285
         Left            =   1920
         MaxLength       =   80
         TabIndex        =   0
         Top             =   720
         Width           =   5025
      End
      Begin VB.Label Label26 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta Contable :"
         Height          =   195
         Left            =   240
         TabIndex        =   13
         Top             =   2205
         Width           =   1275
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta Interbancaria:"
         Height          =   195
         Left            =   240
         TabIndex        =   12
         Top             =   1245
         Width           =   1530
      End
      Begin VB.Label Label11 
         Caption         =   "Moneda :"
         Height          =   255
         Left            =   240
         TabIndex        =   11
         Top             =   1695
         Width           =   735
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Banco :"
         Height          =   195
         Left            =   240
         TabIndex        =   10
         Top             =   285
         Width           =   555
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Nro Cuenta  :"
         Height          =   195
         Left            =   240
         TabIndex        =   8
         Top             =   765
         Width           =   945
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2400
      TabIndex        =   6
      Top             =   2760
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmRegBancosCuentasMant.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmRegBancosCuentasMant"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public strBanco_Cod As String, StrOption As String, strSec_Cuenta_Banco As String
Public codigo As String, Descripcion As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

On Error GoTo dprDepurar

Dim strSQL As String

Select Case ActionName

Case Is = "ACEPTAR"
  If MsgBox("Esta seguro de Guardar este Banco ", vbYesNo, "AVISO") = vbYes Then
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

strSQL = "Fi_Up_Man_Tg_Bancos_Cuentas '" & StrOption & "','" & strBanco_Cod & "','" & strSec_Cuenta_Banco & "','" & txtNro_Cuenta & "','" & txtCuenta_Interbancaria & "','" & txtCod_Moneda & "','" & txtCuentaCont_Cod & "'"
        
Set Rs = CargarRecordSetDesconectado(strSQL, cCONNECT)

If Not Rs.EOF And Not Rs.BOF Then strSec_Cuenta_Banco = Rs!Sec_Cuenta_Banco
       
End Sub

Private Sub txtBanco_Cod_GotFocus()
  SendKeys "{HOME}+{END}"
End Sub

Private Sub txtBanco_Cod_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  SoloNumeros txtBanco_Cod, KeyAscii, False, 0, 2
End Sub

Private Sub txtBanco_Cod_LostFocus()
  txtBanco_Cod = Format(txtBanco_Cod, "00")
End Sub

Private Sub txtBanco_Des_GotFocus()
  SendKeys "{HOME}+{END}"
End Sub

Private Sub txtBanco_Des_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtCod_Moneda_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cod_Moneda", "Nom_Moneda", "TG_Moneda where ", txtCod_Moneda, txtDes_Moneda, 1, Me)
End Sub

Private Sub txtCuenta_Interbancaria_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtCuentaCont_Cod_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cuenta", "Descripcion", "Cn_Plan where ", txtCuentaCont_Cod, txtCuentaCont_Des, 1, Me)
End Sub

Private Sub txtCuentaCont_Des_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cuenta", "Descripcion", "Cn_Plan where ", txtCuentaCont_Cod, txtCuentaCont_Des, 2, Me)
End Sub

Private Sub txtDes_Moneda_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cod_Moneda", "Nom_Moneda", "TG_Moneda where ", txtCod_Moneda, txtDes_Moneda, 2, Me)
End Sub

Private Sub txtNro_Cuenta_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub
