VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{144A86C7-1AF0-44BA-9AA8-AF3AAF6043B8}#1.0#0"; "NumBox.ocx"
Begin VB.Form frmRegMovMantTransPagoOtro 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Adiciona Pago Financiamiento"
   ClientHeight    =   6330
   ClientLeft      =   255
   ClientTop       =   405
   ClientWidth     =   6630
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6330
   ScaleWidth      =   6630
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   3960
      TabIndex        =   0
      Top             =   5640
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   "0~0~GRABAR~True~True~&Grabar~0~0~1~~0~False~False~&Grabar~~1~0~CANCELAR~True~True~&Cancelar~0~0~2~~0~False~False~&Cancelar~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame frMain 
      Height          =   5535
      Left            =   120
      TabIndex        =   18
      Top             =   0
      Width           =   6375
      Begin VB.TextBox txtPaga_Codigos 
         Height          =   285
         Left            =   1800
         MaxLength       =   100
         TabIndex        =   12
         Top             =   3120
         Width           =   3690
      End
      Begin VB.TextBox txtPaga_Banco 
         Height          =   285
         Left            =   1800
         MaxLength       =   100
         TabIndex        =   10
         Top             =   2400
         Width           =   3690
      End
      Begin VB.TextBox txtPaga_Cuenta 
         Height          =   285
         Left            =   1800
         MaxLength       =   50
         TabIndex        =   11
         Top             =   2760
         Width           =   3690
      End
      Begin VB.TextBox txtInter_Codigos 
         Height          =   285
         Left            =   1800
         MaxLength       =   100
         TabIndex        =   9
         Top             =   2040
         Width           =   3690
      End
      Begin VB.TextBox txtInter_Banco 
         Height          =   285
         Left            =   1800
         MaxLength       =   100
         TabIndex        =   7
         Top             =   1320
         Width           =   3690
      End
      Begin VB.TextBox txt_Importe 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1800
         TabIndex        =   16
         Text            =   "0"
         Top             =   4680
         Width           =   825
      End
      Begin VB.TextBox txtInter_Cuenta 
         Height          =   285
         Left            =   1800
         MaxLength       =   50
         TabIndex        =   8
         Top             =   1680
         Width           =   3690
      End
      Begin VB.TextBox txtDes_TipAne 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   2205
         TabIndex        =   5
         Top             =   960
         Width           =   2385
      End
      Begin VB.TextBox txtNum_Ruc 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   5280
         MaxLength       =   11
         TabIndex        =   6
         Top             =   960
         Width           =   945
      End
      Begin VB.TextBox txtCod_TipAne 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   1800
         MaxLength       =   4
         TabIndex        =   26
         TabStop         =   0   'False
         Text            =   "P"
         Top             =   960
         Width           =   360
      End
      Begin VB.TextBox txtDes_TipAnex 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   2280
         MaxLength       =   11
         TabIndex        =   25
         Top             =   960
         Visible         =   0   'False
         Width           =   1545
      End
      Begin VB.TextBox txtOtro_Tipo_Cambio 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1800
         TabIndex        =   15
         Text            =   "0"
         Top             =   4290
         Width           =   825
      End
      Begin VB.TextBox txtObservacion 
         Height          =   285
         Left            =   1800
         TabIndex        =   17
         Top             =   5040
         Width           =   4425
      End
      Begin VB.TextBox txtCuenta_Origen_Des 
         Height          =   285
         Left            =   2535
         MaxLength       =   30
         TabIndex        =   4
         Top             =   600
         Width           =   3690
      End
      Begin VB.TextBox txtCuenta_Origen_Cod 
         Height          =   285
         Left            =   1800
         MaxLength       =   11
         TabIndex        =   3
         Top             =   600
         Width           =   600
      End
      Begin VB.TextBox txtBanco_Origen_Cod 
         Height          =   285
         Left            =   1800
         MaxLength       =   11
         TabIndex        =   1
         Top             =   240
         Width           =   600
      End
      Begin VB.TextBox txtBanco_Origen_Des 
         Height          =   285
         Left            =   2535
         MaxLength       =   30
         TabIndex        =   2
         Top             =   240
         Width           =   3690
      End
      Begin VB.TextBox txtTipo_Cambio 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1800
         TabIndex        =   14
         Text            =   "0"
         Top             =   3930
         Width           =   825
      End
      Begin NumBoxProject.NumBox txtFec_Operacion 
         Height          =   285
         Left            =   1800
         TabIndex        =   13
         Top             =   3510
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
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "Codigos Pagador :"
         Height          =   195
         Left            =   120
         TabIndex        =   35
         Top             =   3165
         Width           =   1305
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "Banco Pagador:"
         Height          =   195
         Left            =   120
         TabIndex        =   34
         Top             =   2445
         Width           =   1155
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta Pagador :"
         Height          =   195
         Left            =   120
         TabIndex        =   33
         Top             =   2805
         Width           =   1245
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Codigos Intermediario"
         Height          =   195
         Left            =   120
         TabIndex        =   32
         Top             =   2085
         Width           =   1515
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Banco Intermediario :"
         Height          =   195
         Left            =   120
         TabIndex        =   31
         Top             =   1365
         Width           =   1500
      End
      Begin VB.Label Label10 
         Caption         =   "Importe :"
         Height          =   255
         Left            =   120
         TabIndex        =   30
         Top             =   4695
         Width           =   615
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta Intermediario"
         Height          =   195
         Left            =   120
         TabIndex        =   29
         Top             =   1725
         Width           =   1455
      End
      Begin VB.Label Label27 
         AutoSize        =   -1  'True
         Caption         =   "Benificiario :"
         Height          =   195
         Left            =   120
         TabIndex        =   28
         Top             =   1005
         Width           =   855
      End
      Begin VB.Label Label28 
         Caption         =   "R.U.C."
         Height          =   255
         Left            =   4680
         TabIndex        =   27
         Top             =   960
         Width           =   495
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Otro Tipo Cambio :"
         Height          =   195
         Left            =   120
         TabIndex        =   24
         Top             =   4335
         Width           =   1320
      End
      Begin VB.Label Label2 
         Caption         =   "Observacion :"
         Height          =   255
         Left            =   120
         TabIndex        =   23
         Top             =   5055
         Width           =   1455
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta :"
         Height          =   195
         Left            =   120
         TabIndex        =   22
         Top             =   645
         Width           =   600
      End
      Begin VB.Label Label26 
         AutoSize        =   -1  'True
         Caption         =   "Banco :"
         Height          =   195
         Left            =   120
         TabIndex        =   21
         Top             =   285
         Width           =   555
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Cambio :"
         Height          =   195
         Left            =   120
         TabIndex        =   20
         Top             =   3975
         Width           =   975
      End
      Begin VB.Label Label7 
         Caption         =   "Fecha Operacion :"
         Height          =   255
         Left            =   120
         TabIndex        =   19
         Top             =   3525
         Width           =   1335
      End
   End
End
Attribute VB_Name = "frmRegMovMantTransPagoOtro"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public oParent As Object
Public Codigo As String, DESCRIPCION As String, StrOption As String, intNum_Transaccion As Long, strCod_Transaccion As String, strCod_Anxo As String

Private Sub Form_Load()
strCod_Anxo = ""
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

On Error GoTo dprDepurar

Select Case ActionName

Case Is = "GRABAR"
  If MsgBox("Esta Seguro de Registrar esta Transferencia", vbYesNo, "AVISO") = vbYes Then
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

If StrOption = "I" Then
  strSQL = "Fi_Man_Transferencias '" & StrOption & "','" & txtBanco_Origen_Cod & "','" & txtCuenta_Origen_Cod & "','" _
          & txtFec_Operacion.Text & "','" & strCod_Transaccion & "','" & vusu & "','" & txtObservacion & "'," _
          & txtTipo_Cambio.Text & "," & txtOtro_Tipo_Cambio.Text & ",'',''," & txt_Importe & ",'','" _
          & txtCod_TipAne & "','" & strCod_Anxo & "','" & txtPaga_Banco & "','" & txtPaga_Cuenta & "','" _
          & txtPaga_Codigos & "','" & txtInter_Banco & "','" & txtInter_Cuenta & "','" & _
          txtInter_Codigos & "', '', '', NULL, 0, 'S', '', '" & sAnoPeriodoContableVigente & "'"
Else
  strSQL = "Fi_Man_Transferencias_Up '" & StrOption & "'," & intNum_Transaccion & ",'" & txtBanco_Origen_Cod & "','" & txtCuenta_Origen_Cod & "','" _
          & txtFec_Operacion.Text & "','" & strCod_Transaccion & "','" & vusu & "','" & txtObservacion & "'," _
          & txtTipo_Cambio.Text & "," & txtOtro_Tipo_Cambio.Text & ",'',''," & txt_Importe & ",'','" _
          & txtCod_TipAne & "','" & strCod_Anxo & "','" & txtPaga_Banco & "','" & txtPaga_Cuenta & "','" _
          & txtPaga_Codigos & "','" & txtInter_Banco & "','" & txtInter_Cuenta & "','" & txtInter_Codigos & "'"
End If
        
Set Rs = CargarRecordSetDesconectado(strSQL, cCONNECT)

If Not Rs.EOF And Not Rs.BOF Then intNum_Transaccion = Rs!Num_Transaccion

If StrOption = "I" Then
  With oParent
      .txtBanco_Cod = txtBanco_Origen_Cod
      .txtBanco_Des = txtBanco_Origen_Des
      .txtCuenta_Cod = txtCuenta_Origen_Cod
      .txtCuenta_Des = txtCuenta_Origen_Des
      .txtFec_Ini = txtFec_Operacion.Text
      .txtFec_Fin = txtFec_Operacion.Text
  End With
End If

End Sub

Private Sub txt_Importe_Change()
  If txt_Importe = "" Then txt_Importe = 0
End Sub

Private Sub txt_Importe_GotFocus()
  SendKeys "{HOME}+{END}"
End Sub

Private Sub txt_Importe_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  SoloNumeros txt_Importe, KeyAscii, True, 2, 9
End Sub

Private Sub txtCod_TipAne_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cod_TipAnex", "Des_Tipanex", "CN_TipoAnexoContable where ", txtCod_TipAne, txtDes_TipAnex, 1, Me)
End Sub

Private Sub txtCuenta_Origen_Cod_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    txtCuenta_Origen_Cod = Format(txtCuenta_Origen_Cod, "000")
    Call Busca_Opcion_Cuenta("Sec_Cuenta_Banco", "cod_cuenta", "Tg_Bancos_Cuentas where Cod_Banco ='" & txtBanco_Origen_Cod & "' and ", txtCuenta_Origen_Cod, txtCuenta_Origen_Des, 1, Me)
  End If
End Sub

Private Sub txtCuenta_Origen_Cod_LostFocus()
  txtCuenta_Origen_Cod = Format(txtCuenta_Origen_Cod, "000")
End Sub

Private Sub txtCuenta_Origen_Des_KeyPress(KeyAscii As Integer)
  Call Busca_Opcion_Cuenta("Sec_Cuenta_Banco", "cod_cuenta", "Tg_Bancos_Cuentas where Cod_Banco ='" & txtBanco_Origen_Cod & "' and ", txtCuenta_Origen_Cod, txtCuenta_Origen_Des, 2, Me)
End Sub

Private Sub txtDes_TipAne_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    Call Busca_Opcion_Anexo1("Num_Ruc", "Des_Anexo", txtCod_TipAne, txtNum_Ruc, txtDes_TipAne, txtCod_TipAne, 2, Me)
    SendKeys "{TAB}"
  End If
End Sub

Private Sub txtFec_Operacion_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    txtTipo_Cambio = DevuelveCampo("Select dbo.SM_OBTIENE_TIPO_CAMBIO('" & txtFec_Operacion.Text & "')", cCONNECT)
    txtOtro_Tipo_Cambio = DevuelveCampo("Select dbo.SM_OBTIENE_TIPO_CAMBIO_EUROS('" & txtFec_Operacion.Text & "')", cCONNECT)
    SendKeys "{TAB}"
  End If
End Sub

Private Sub txtInter_Banco_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtInter_Codigos_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtInter_Cuenta_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtNum_Ruc_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion_Anexo1("Num_Ruc", "Des_Anexo", txtCod_TipAne, txtNum_Ruc, txtDes_TipAne, txtCod_TipAne, 1, Me)
End Sub

Private Sub txtOtro_Tipo_Cambio_Change()
  If txtOtro_Tipo_Cambio = "" Then txtOtro_Tipo_Cambio = 0
End Sub

Private Sub txtOtro_Tipo_Cambio_GotFocus()
  SendKeys "{HOME}+{END}"
End Sub

Private Sub txtOtro_Tipo_Cambio_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  SoloNumeros txtOtro_Tipo_Cambio, KeyAscii, True, 4, 3
End Sub

Private Sub txtPaga_Banco_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtPaga_Codigos_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtPaga_Cuenta_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtTipo_Cambio_Change()
  If txtTipo_Cambio = "" Then txtTipo_Cambio = 0
End Sub

Private Sub txtTipo_Cambio_GotFocus()
  SendKeys "{HOME}+{END}"
End Sub

Private Sub txtTipo_Cambio_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  SoloNumeros txtTipo_Cambio, KeyAscii, True, 4, 3
End Sub

Private Sub txtBanco_Origen_Cod_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    Call Busca_Opcion("Cod_Banco", "Nom_Banco", " TG_Banco Where Flg_Operativo = '*' and ", txtBanco_Origen_Cod, txtBanco_Origen_Des, 1, Me)
    txtCuenta_Origen_Cod = ""
    txtCuenta_Origen_Des = ""
  End If
End Sub

Private Sub txtBanco_Origen_Des_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    Call Busca_Opcion("Cod_Banco", "Nom_Banco", " TG_Banco Where Flg_Operativo = '*' and ", txtBanco_Origen_Cod, txtBanco_Origen_Des, 2, Me)
    txtCuenta_Origen_Cod = ""
    txtCuenta_Origen_Des = ""
  End If
End Sub

Private Sub txtObservacion_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub


