VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{144A86C7-1AF0-44BA-9AA8-AF3AAF6043B8}#1.0#0"; "NumBox.ocx"
Begin VB.Form frmRegMovMantTrans 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Adiciona Transferencia"
   ClientHeight    =   5565
   ClientLeft      =   1350
   ClientTop       =   1005
   ClientWidth     =   6630
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5565
   ScaleWidth      =   6630
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   3990
      TabIndex        =   18
      Top             =   4905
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
      Height          =   4770
      Left            =   120
      TabIndex        =   17
      Top             =   -15
      Width           =   6375
      Begin VB.TextBox txtSec_Chequera 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1560
         MaxLength       =   3
         TabIndex        =   4
         Top             =   945
         Width           =   600
      End
      Begin VB.TextBox txtDes_Chequera 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2295
         MaxLength       =   30
         TabIndex        =   5
         Top             =   945
         Width           =   2175
      End
      Begin VB.Frame fraCheque 
         BorderStyle     =   0  'None
         Height          =   420
         Left            =   45
         TabIndex        =   28
         Top             =   1200
         Width           =   6225
         Begin VB.TextBox txtSer_Cheque 
            BackColor       =   &H80000014&
            Height          =   285
            Left            =   1515
            MaxLength       =   3
            TabIndex        =   6
            Top             =   105
            Width           =   600
         End
         Begin VB.TextBox txtNum_Cheque 
            BackColor       =   &H80000014&
            Height          =   285
            Left            =   2250
            MaxLength       =   30
            TabIndex        =   7
            Top             =   105
            Width           =   3675
         End
         Begin VB.Label Label13 
            Caption         =   " Nro Cheque :"
            Height          =   180
            Left            =   30
            TabIndex        =   29
            Tag             =   "Anexo Type"
            Top             =   135
            Width           =   930
         End
      End
      Begin VB.TextBox txtOtro_Tipo_Cambio 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1560
         TabIndex        =   14
         Text            =   "0"
         Top             =   3330
         Width           =   825
      End
      Begin VB.TextBox txtObservacion 
         Height          =   285
         Left            =   1560
         TabIndex        =   16
         Top             =   4080
         Width           =   4425
      End
      Begin VB.TextBox txtCuenta_Destino_Des 
         Height          =   285
         Left            =   2295
         MaxLength       =   30
         TabIndex        =   11
         Top             =   2040
         Width           =   3690
      End
      Begin VB.TextBox txtCuenta_Destino_Cod 
         Height          =   285
         Left            =   1560
         MaxLength       =   11
         TabIndex        =   10
         Top             =   2040
         Width           =   600
      End
      Begin VB.TextBox txtCuenta_Origen_Des 
         Height          =   285
         Left            =   2295
         MaxLength       =   30
         TabIndex        =   3
         Top             =   600
         Width           =   3690
      End
      Begin VB.TextBox txtCuenta_Origen_Cod 
         Height          =   285
         Left            =   1560
         MaxLength       =   11
         TabIndex        =   2
         Top             =   600
         Width           =   600
      End
      Begin VB.TextBox txtBanco_Destino_Des 
         Height          =   285
         Left            =   2295
         MaxLength       =   30
         TabIndex        =   9
         Top             =   1680
         Width           =   3690
      End
      Begin VB.TextBox txtBanco_Destino_Cod 
         Height          =   285
         Left            =   1560
         MaxLength       =   11
         TabIndex        =   8
         Top             =   1680
         Width           =   600
      End
      Begin VB.TextBox txtBanco_Origen_Cod 
         Height          =   285
         Left            =   1560
         MaxLength       =   11
         TabIndex        =   0
         Top             =   240
         Width           =   600
      End
      Begin VB.TextBox txtBanco_Origen_Des 
         Height          =   285
         Left            =   2295
         MaxLength       =   30
         TabIndex        =   1
         Top             =   240
         Width           =   3690
      End
      Begin VB.TextBox txtTipo_Cambio 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1560
         TabIndex        =   13
         Text            =   "0"
         Top             =   2970
         Width           =   825
      End
      Begin VB.TextBox txt_Importe 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1560
         TabIndex        =   15
         Text            =   "0"
         Top             =   3690
         Width           =   825
      End
      Begin NumBoxProject.NumBox txtFec_Operacion 
         Height          =   285
         Left            =   1560
         TabIndex        =   12
         Top             =   2550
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
      Begin VB.Label Label6 
         Caption         =   "Chequera :"
         Height          =   180
         Left            =   120
         TabIndex        =   30
         Tag             =   "Anexo Type"
         Top             =   975
         Width           =   810
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Otro Tipo Cambio :"
         Height          =   195
         Left            =   120
         TabIndex        =   27
         Top             =   3375
         Width           =   1320
      End
      Begin VB.Label Label2 
         Caption         =   "Observacion :"
         Height          =   255
         Left            =   120
         TabIndex        =   26
         Top             =   4095
         Width           =   1455
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta Destino :"
         Height          =   195
         Left            =   120
         TabIndex        =   25
         Top             =   2085
         Width           =   1185
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta Origen :"
         Height          =   195
         Left            =   120
         TabIndex        =   24
         Top             =   645
         Width           =   1110
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Banco Destino:"
         Height          =   195
         Left            =   120
         TabIndex        =   23
         Top             =   1725
         Width           =   1095
      End
      Begin VB.Label Label26 
         AutoSize        =   -1  'True
         Caption         =   "Banco Origen:"
         Height          =   195
         Left            =   120
         TabIndex        =   22
         Top             =   285
         Width           =   1020
      End
      Begin VB.Label Label10 
         Caption         =   "Importe :"
         Height          =   255
         Left            =   120
         TabIndex        =   21
         Top             =   3705
         Width           =   615
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Cambio :"
         Height          =   195
         Left            =   120
         TabIndex        =   20
         Top             =   3015
         Width           =   975
      End
      Begin VB.Label Label7 
         Caption         =   "Fecha Operacion :"
         Height          =   255
         Left            =   120
         TabIndex        =   19
         Top             =   2565
         Width           =   1335
      End
   End
End
Attribute VB_Name = "frmRegMovMantTrans"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public oParent As Object
Public Codigo As String, DESCRIPCION As String, StrOption As String, intNum_Transaccion As Long, strCod_Transaccion As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

On Error GoTo dprDepurar

Select Case ActionName

Case Is = "GRABAR"
  If MsgBox("Esta Seguro de Registrar esta operación bancaria", vbYesNo, "AVISO") = vbYes Then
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
          & txtFec_Operacion.Text & "','" & strCod_Transaccion & "','" & vusu & "','" & txtObservacion & "','" _
          & txtTipo_Cambio.Text & "','" & txtOtro_Tipo_Cambio.Text & "','" & txtBanco_Destino_Cod & "','" _
          & txtCuenta_Destino_Cod & "'," & txt_Importe & ", '', '', '', '', '', '', '', '', '', '" & txtSer_Cheque.Text & "','" & txtNum_Cheque & "'," & _
          "NULL, 0, 'S', '" & txtSec_Chequera & "', '" & sAnoPeriodoContableVigente & "'"
Else
  strSQL = "Fi_Man_Transferencias_Up '" & StrOption & "'," & intNum_Transaccion & ",'" & txtBanco_Origen_Cod & "','" & txtCuenta_Origen_Cod & "','" _
          & txtFec_Operacion.Text & "','" & strCod_Transaccion & "','" & vusu & "','" & txtObservacion & "','" _
          & txtTipo_Cambio.Text & "','" & txtOtro_Tipo_Cambio.Text & "','" & txtBanco_Destino_Cod & "','" _
          & txtCuenta_Destino_Cod & "'," & txt_Importe & ", '', '', '', '', '', '', '', '', '', '" & txtSer_Cheque.Text & "','" & txtNum_Cheque & "'," & _
          "NULL, 0, 'S', '" & txtSec_Chequera & "'"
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

Private Sub txtBanco_Destino_Cod_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    Call Busca_Opcion("Cod_Banco", "Nom_Banco", " TG_Banco Where Flg_Operativo = '*' and ", txtBanco_Destino_Cod, txtBanco_Destino_Des, 1, Me)
    txtCuenta_Destino_Cod = ""
    txtCuenta_Destino_Des = ""
    Llena_Glosa
  End If
End Sub

Private Sub txtBanco_Destino_Des_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
      Call Busca_Opcion("Cod_Banco", "Nom_Banco", " TG_Banco Where Flg_Operativo = '*' and ", txtBanco_Destino_Cod, txtBanco_Destino_Des, 2, Me)
      txtCuenta_Destino_Cod = ""
      txtCuenta_Destino_Des = ""
  End If
End Sub

Private Sub txtCuenta_Destino_Cod_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    txtCuenta_Destino_Cod = Format(txtCuenta_Destino_Cod, "000")
    Call Busca_Opcion_Cuenta("Sec_Cuenta_Banco", "cod_cuenta", "Tg_Bancos_Cuentas where Cod_Banco ='" & txtBanco_Destino_Cod & "' and ", txtCuenta_Destino_Cod, txtCuenta_Destino_Des, 1, Me)
    Llena_Glosa
  End If
End Sub

Private Sub txtCuenta_Destino_Cod_LostFocus()
  txtCuenta_Destino_Cod = Format(txtCuenta_Destino_Cod, "000")
End Sub

Private Sub txtCuenta_Destino_Des_KeyPress(KeyAscii As Integer)
  Call Busca_Opcion_Cuenta("Sec_Cuenta_Banco", "cod_cuenta", "Tg_Bancos_Cuentas where Cod_Banco ='" & txtBanco_Destino_Cod & "' and ", txtCuenta_Destino_Cod, txtCuenta_Destino_Des, 2, Me)
End Sub

Private Sub txtCuenta_Origen_Cod_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    txtCuenta_Origen_Cod = Format(txtCuenta_Origen_Cod, "000")
    Call Busca_Opcion_Cuenta("Sec_Cuenta_Banco", "cod_cuenta", "Tg_Bancos_Cuentas where Cod_Banco ='" & txtBanco_Origen_Cod & "' and ", txtCuenta_Origen_Cod, txtCuenta_Origen_Des, 1, Me)
    Llena_Glosa
  End If
End Sub

Private Sub txtCuenta_Origen_Cod_LostFocus()
  txtCuenta_Origen_Cod = Format(txtCuenta_Origen_Cod, "000")
End Sub

Private Sub txtCuenta_Origen_Des_KeyPress(KeyAscii As Integer)
  Call Busca_Opcion_Cuenta("Sec_Cuenta_Banco", "cod_cuenta", "Tg_Bancos_Cuentas where Cod_Banco ='" & txtBanco_Origen_Cod & "' and ", txtCuenta_Origen_Cod, txtCuenta_Origen_Des, 2, Me)
End Sub

Private Sub txtFec_Operacion_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    txtTipo_Cambio = DevuelveCampo("Select dbo.SM_OBTIENE_TIPO_CAMBIO('" & txtFec_Operacion.Text & "')", cCONNECT)
    txtOtro_Tipo_Cambio = DevuelveCampo("Select dbo.SM_OBTIENE_TIPO_CAMBIO_EUROS('" & txtFec_Operacion.Text & "')", cCONNECT)
    SendKeys "{TAB}"
  End If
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
    Llena_Glosa
  End If
End Sub

Sub Llena_Glosa()
  txtObservacion = DevuelveCampo("Select dbo.Fi_Devuelve_Glosa_Mov('" & strCod_Transaccion & "','" & txtBanco_Origen_Cod & "','" & txtBanco_Destino_Cod & "')", cCONNECT)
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


Private Sub txtSec_Chequera_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If Trim(txtSec_Chequera.Text) <> "" Then
            Call BUSCA_SEC_CHEQUERA(1, 1)
        Else
            txtDes_Chequera.Text = ""
            Call BUSCA_SEC_CHEQUERA(2, 1)
        End If
    End If

End Sub

Sub BUSCA_SEC_CHEQUERA(Tipo As Integer, Ubic As Integer)
Dim strSQL As String
    Select Case Tipo
        Case 1:
                If Ubic = 1 Then
                    strSQL = "SELECT Sec_Chequera FROM TG_BANCOS_CUENTAS_CHEQUERAS WHERE Cod_Banco = '" & txtBanco_Origen_Cod.Text & "' AND Sec_Cuenta_Banco = '" & txtCuenta_Origen_Cod.Text & "'"
                    If fraCheque.Visible Then
                        txtSer_Cheque.SetFocus
                    Else
                        If txtBanco_Destino_Cod.Enabled Then
                            txtBanco_Destino_Cod.SetFocus
                        End If
                    End If
                    
                Else
                End If
        Case 2:
                Dim oTipo As New frmBusqGeneral
                Dim Rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                If Ubic = 1 Then
                    oTipo.SQuery = "SELECT Sec_CHEQUERA  as Código, Serie + ' ' + convert(varchar , ult_numero) as Descripción FROM TG_BANCOS_CUENTAS_CHEQUERAS WHERE Cod_Banco  = '" & txtBanco_Origen_Cod.Text & "' AND SEC_CUENTA_BANCO = '" & txtCuenta_Origen_Cod.Text & "'"
                Else
                End If
                oTipo.CARGAR_DATOS
                oTipo.Show 1
                If Codigo <> "" Then
                    If Ubic = 1 Then
                        txtSec_Chequera.Text = Trim(Codigo)
                        txtDes_Chequera.Text = Trim(DESCRIPCION)
                        
                        If fraCheque.Visible Then
                            txtSer_Cheque.SetFocus
                        Else
                            If txtBanco_Destino_Cod.Enabled Then
                                txtBanco_Destino_Cod.SetFocus
                            End If
                        End If
                    Else
                    End If
                End If
                Set oTipo = Nothing
                Set Rs = Nothing
    End Select
End Sub


Private Sub txtNum_Cheque_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If txtBanco_Destino_Cod.Enabled Then
            txtBanco_Destino_Cod.SetFocus
        End If
    End If
End Sub

