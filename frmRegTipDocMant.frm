VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmRegTipDocMant 
   ClientHeight    =   6420
   ClientLeft      =   1425
   ClientTop       =   1845
   ClientWidth     =   7665
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   6420
   ScaleWidth      =   7665
   Begin VB.Frame Frame1 
      Height          =   5655
      Left            =   120
      TabIndex        =   16
      Top             =   0
      Width           =   7455
      Begin VB.CheckBox chkRetencionIgv 
         Caption         =   "Retencion Igv"
         Height          =   255
         Left            =   4200
         TabIndex        =   19
         Top             =   1440
         Width           =   1455
      End
      Begin VB.CheckBox chkComportamientoNC 
         Caption         =   "Comportamiento Nota Credito"
         Height          =   255
         Left            =   4200
         TabIndex        =   14
         Top             =   5040
         Width           =   2415
      End
      Begin VB.CheckBox chkDocVentas 
         Caption         =   "Doc Ventas"
         Height          =   255
         Left            =   4200
         TabIndex        =   13
         Top             =   4440
         Width           =   1815
      End
      Begin VB.CheckBox chkDocCanjeVentas 
         Caption         =   "Doc Canje Ventas"
         Height          =   255
         Left            =   4200
         TabIndex        =   12
         Top             =   3840
         Width           =   1815
      End
      Begin VB.CheckBox chkRegistroCompras 
         Caption         =   "Registro Compras"
         Height          =   255
         Left            =   4200
         TabIndex        =   11
         Top             =   3240
         Width           =   1815
      End
      Begin VB.CheckBox chkCreditoFiscal 
         Caption         =   "Credito Fiscal"
         Height          =   255
         Left            =   4200
         TabIndex        =   10
         Top             =   2640
         Width           =   1335
      End
      Begin VB.CheckBox chkDetraccion 
         Caption         =   "Detraccion Igv"
         Height          =   255
         Left            =   4200
         TabIndex        =   9
         Top             =   2040
         Width           =   1455
      End
      Begin VB.CheckBox chkLetraxPagar 
         Caption         =   "Letras x Pagar"
         Height          =   255
         Left            =   240
         TabIndex        =   8
         Top             =   5040
         Width           =   1815
      End
      Begin VB.CheckBox chkAnticipo 
         Caption         =   "Anticipo"
         Height          =   255
         Left            =   240
         TabIndex        =   7
         Top             =   4440
         Width           =   1815
      End
      Begin VB.CheckBox chkBoletaVenta 
         Caption         =   "Boleta de Venta"
         Height          =   255
         Left            =   240
         TabIndex        =   6
         Top             =   3840
         Width           =   1815
      End
      Begin VB.CheckBox chkImportacion 
         Caption         =   "Importacion"
         Height          =   255
         Left            =   240
         TabIndex        =   5
         Top             =   3240
         Width           =   1815
      End
      Begin VB.CheckBox chkNoGrabable 
         Caption         =   "No Grabable"
         Height          =   255
         Left            =   240
         TabIndex        =   4
         Top             =   2640
         Width           =   1815
      End
      Begin VB.CheckBox chkGrabable 
         Caption         =   "Grabable"
         Height          =   255
         Left            =   240
         TabIndex        =   3
         Top             =   2040
         Width           =   1815
      End
      Begin VB.CheckBox chkRecursosHumanos 
         Caption         =   "Recursos Humanos"
         Height          =   255
         Left            =   240
         TabIndex        =   2
         Top             =   1440
         Width           =   1815
      End
      Begin VB.TextBox txtCod_Doc 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1770
         MaxLength       =   2
         TabIndex        =   0
         Top             =   240
         Width           =   705
      End
      Begin VB.TextBox txtDescripcion 
         Height          =   285
         Left            =   1770
         MaxLength       =   50
         TabIndex        =   1
         Top             =   720
         Width           =   5385
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Codigo :"
         Height          =   195
         Left            =   240
         TabIndex        =   18
         Top             =   285
         Width           =   585
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Descripcion  :"
         Height          =   195
         Left            =   240
         TabIndex        =   17
         Top             =   765
         Width           =   975
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   5040
      TabIndex        =   15
      Top             =   5760
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmRegTipDocMant.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmRegTipDocMant"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public strCod_TipDoc As String, StrOption As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

On Error GoTo dprDepurar

Dim strSQL As String

strCod_TipDoc = txtCod_Doc

Select Case ActionName

Case Is = "ACEPTAR"
  If MsgBox("Esta seguro de Guardar este Documento ", vbYesNo, "AVISO") = vbYes Then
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

strSQL = "Cn_Up_Man_TiposDocum '" & StrOption & "','" & txtCod_Doc & "','" & txtDescripcion & "','" _
          & IIf(chkRecursosHumanos, "*", "") & "','" & IIf(chkGrabable, "*", "") & "','" & IIf(chkNoGrabable, "*", "") & "','" _
          & IIf(chkImportacion, "*", "") & "','" & IIf(chkBoletaVenta, "*", "") & "','" & IIf(chkAnticipo, "S", "") & "','" _
          & IIf(chkLetraxPagar, "*", "") & "','" & IIf(chkRetencionIgv, "*", "") & "','" & IIf(chkDetraccion, "*", "") & "','" _
          & IIf(chkCreditoFiscal, "*", "") & "','" & IIf(chkRegistroCompras, "*", "") & "','" & IIf(chkDocCanjeVentas, "*", "") & "','" _
          & IIf(chkDocVentas, "*", "") & "','" & IIf(chkComportamientoNC, "*", "") & "'"
          
ExecuteCommandSQL cCONNECT, strSQL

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

Private Sub txtContacto_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub


Private Sub txtCod_Doc_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtDescripcion_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub
