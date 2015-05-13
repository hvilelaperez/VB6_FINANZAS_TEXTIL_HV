VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{144A86C7-1AF0-44BA-9AA8-AF3AAF6043B8}#1.0#0"; "NumBox.ocx"
Begin VB.Form frmRegMovChequesDiversosAll 
   Caption         =   "Generación de Cheque de Conceptos Diversos"
   ClientHeight    =   6105
   ClientLeft      =   4590
   ClientTop       =   3525
   ClientWidth     =   6510
   LinkTopic       =   "Form1"
   ScaleHeight     =   6105
   ScaleWidth      =   6510
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame frMain 
      Height          =   5265
      Left            =   60
      TabIndex        =   22
      Top             =   15
      Width           =   6375
      Begin VB.CommandButton cmdConcepto 
         Caption         =   "..."
         Height          =   300
         Left            =   5970
         TabIndex        =   41
         Top             =   3210
         Width           =   330
      End
      Begin VB.TextBox txtNum_Docum 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   3600
         MaxLength       =   20
         TabIndex        =   19
         Top             =   4350
         Width           =   2370
      End
      Begin VB.TextBox txtDes_TipDoc 
         Height          =   285
         Left            =   2505
         TabIndex        =   17
         Top             =   3990
         Width           =   3465
      End
      Begin VB.TextBox txtCod_TipDoc 
         Height          =   285
         Left            =   1560
         MaxLength       =   4
         TabIndex        =   16
         Top             =   3990
         Width           =   825
      End
      Begin VB.TextBox txtSer_Docum 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   1560
         MaxLength       =   3
         TabIndex        =   18
         Top             =   4350
         Width           =   825
      End
      Begin VB.TextBox txtConcepto_Des 
         Height          =   285
         Left            =   2505
         TabIndex        =   14
         Top             =   3225
         Width           =   3465
      End
      Begin VB.TextBox txtConcepto_Cod 
         Height          =   285
         Left            =   1560
         MaxLength       =   4
         TabIndex        =   13
         Top             =   3225
         Width           =   825
      End
      Begin VB.TextBox txt_Importe 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1560
         TabIndex        =   15
         Text            =   "0"
         Top             =   3600
         Width           =   825
      End
      Begin VB.Frame fraCheque 
         BorderStyle     =   0  'None
         Height          =   420
         Left            =   45
         TabIndex        =   34
         Top             =   1230
         Visible         =   0   'False
         Width           =   6225
         Begin VB.TextBox txtNum_Cheque 
            BackColor       =   &H80000014&
            Height          =   285
            Left            =   2250
            MaxLength       =   30
            TabIndex        =   7
            Top             =   105
            Width           =   3675
         End
         Begin VB.TextBox txtSer_Cheque 
            BackColor       =   &H80000014&
            Height          =   285
            Left            =   1515
            MaxLength       =   3
            TabIndex        =   6
            Top             =   105
            Width           =   600
         End
         Begin VB.Label Label13 
            Caption         =   " Nro Cheque :"
            Height          =   180
            Left            =   30
            TabIndex        =   35
            Tag             =   "Anexo Type"
            Top             =   135
            Width           =   930
         End
      End
      Begin VB.TextBox txtDes_TipAne 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   1965
         TabIndex        =   8
         Top             =   1695
         Width           =   2385
      End
      Begin VB.TextBox txtDes_Chequera 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2295
         MaxLength       =   30
         TabIndex        =   5
         Top             =   975
         Width           =   2175
      End
      Begin VB.TextBox txtTipo_Cambio 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1560
         TabIndex        =   11
         Text            =   "0"
         Top             =   2505
         Width           =   825
      End
      Begin VB.TextBox txtBanco_Origen_Des 
         Height          =   285
         Left            =   2295
         MaxLength       =   30
         TabIndex        =   1
         Top             =   240
         Width           =   3690
      End
      Begin VB.TextBox txtBanco_Origen_Cod 
         Height          =   285
         Left            =   1560
         MaxLength       =   11
         TabIndex        =   0
         Top             =   240
         Width           =   600
      End
      Begin VB.TextBox txtCuenta_Origen_Cod 
         Height          =   285
         Left            =   1560
         MaxLength       =   11
         TabIndex        =   2
         Top             =   600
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
      Begin VB.TextBox txtObservacion 
         Height          =   285
         Left            =   1560
         TabIndex        =   20
         Top             =   4710
         Width           =   4425
      End
      Begin VB.TextBox txtOtro_Tipo_Cambio 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1560
         TabIndex        =   12
         Text            =   "0"
         Top             =   2820
         Width           =   825
      End
      Begin VB.TextBox txtDes_TipAnex 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   2265
         MaxLength       =   11
         TabIndex        =   23
         Top             =   1695
         Visible         =   0   'False
         Width           =   1545
      End
      Begin VB.TextBox txtCod_TipAne 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   1560
         MaxLength       =   4
         TabIndex        =   24
         TabStop         =   0   'False
         Text            =   "P"
         Top             =   1695
         Width           =   360
      End
      Begin VB.TextBox txtNum_Ruc 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   5040
         MaxLength       =   11
         TabIndex        =   9
         Top             =   1695
         Width           =   945
      End
      Begin NumBoxProject.NumBox txtFec_Operacion 
         Height          =   285
         Left            =   1560
         TabIndex        =   10
         Top             =   2100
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
      Begin VB.TextBox txtSec_Chequera 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1560
         MaxLength       =   3
         TabIndex        =   4
         Top             =   975
         Width           =   600
      End
      Begin VB.Label Label8 
         Caption         =   "Numero :"
         Height          =   255
         Left            =   2625
         TabIndex        =   40
         Top             =   4365
         Width           =   855
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Serie :"
         Height          =   195
         Left            =   105
         TabIndex        =   39
         Top             =   4395
         Width           =   450
      End
      Begin VB.Label Label12 
         Caption         =   "Tipo Documento :"
         Height          =   255
         Left            =   105
         TabIndex        =   38
         Top             =   4005
         Width           =   1335
      End
      Begin VB.Label Label1 
         Caption         =   "Concepto  :"
         Height          =   255
         Left            =   120
         TabIndex        =   37
         Top             =   3225
         Width           =   855
      End
      Begin VB.Label Label10 
         Caption         =   "Importe :"
         Height          =   255
         Left            =   120
         TabIndex        =   36
         Top             =   3615
         Width           =   615
      End
      Begin VB.Label Label6 
         Caption         =   "Chequera :"
         Height          =   180
         Left            =   120
         TabIndex        =   33
         Tag             =   "Anexo Type"
         Top             =   1005
         Width           =   810
      End
      Begin VB.Label Label7 
         Caption         =   "Fecha Operacion :"
         Height          =   255
         Left            =   120
         TabIndex        =   32
         Top             =   2115
         Width           =   1335
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Cambio :"
         Height          =   195
         Left            =   120
         TabIndex        =   31
         Top             =   2505
         Width           =   975
      End
      Begin VB.Label Label26 
         AutoSize        =   -1  'True
         Caption         =   "Banco :"
         Height          =   195
         Left            =   120
         TabIndex        =   30
         Top             =   285
         Width           =   555
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta :"
         Height          =   195
         Left            =   120
         TabIndex        =   29
         Top             =   645
         Width           =   600
      End
      Begin VB.Label Label2 
         Caption         =   "Observacion :"
         Height          =   255
         Left            =   105
         TabIndex        =   28
         Top             =   4725
         Width           =   1455
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Otro Tipo Cambio :"
         Height          =   195
         Left            =   120
         TabIndex        =   27
         Top             =   2865
         Width           =   1320
      End
      Begin VB.Label Label28 
         Caption         =   "R.U.C."
         Height          =   255
         Left            =   4440
         TabIndex        =   26
         Top             =   1695
         Width           =   495
      End
      Begin VB.Label Label27 
         AutoSize        =   -1  'True
         Caption         =   "Anexo :"
         Height          =   195
         Left            =   120
         TabIndex        =   25
         Top             =   1740
         Width           =   540
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   3930
      TabIndex        =   21
      Top             =   5445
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
End
Attribute VB_Name = "frmRegMovChequesDiversosAll"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public oParent As Object
Public Codigo As String, DESCRIPCION As String, StrOption As String, intNum_Transaccion As Long, strCod_Transaccion As String
Public strCod_Anxo As String


Private Sub cmdConcepto_Click()
    Load frmShowFI_Conceptos
    Set frmShowFI_Conceptos.oParent = Me
    frmShowFI_Conceptos.Show vbModal
    Set frmShowFI_Conceptos = Nothing

End Sub

Private Sub Form_Load()
  strCod_Anxo = ""
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

On Error GoTo dprDepurar

Select Case ActionName

Case Is = "GRABAR"
  If MsgBox("Esta Seguro de Registrar este Movimiento", vbYesNo, "AVISO") = vbYes Then
    If Grabar Then
        Unload Me
    End If
  End If
Case Is = "CANCELAR"
  Unload Me
End Select

Exit Sub

Resume

dprDepurar:

errores err.Number

End Sub

Private Function Grabar() As Boolean
 
Dim Rs As New ADODB.Recordset, strSQL As String

strSQL = "Fi_Man_Transferencias '" & StrOption & "','" & txtBanco_Origen_Cod & "','" & txtCuenta_Origen_Cod & "','" _
        & txtFec_Operacion.Text & "','" & strCod_Transaccion & "','" & vusu & "','" & txtObservacion & "'," _
        & txtTipo_Cambio.Text & "," & txtOtro_Tipo_Cambio.Text & ",'',''," & 0 & ",'','" _
        & txtCod_TipAne & "','" & strCod_Anxo & "'," & _
        "'', '', '', '', '', '','" & txtSer_Cheque.Text & "','" & txtNum_Cheque & _
        "', Null, 0,'S','" & txtSec_Chequera.Text & "', '" & sAnoPeriodoContableVigente & "'"
        
Set Rs = CargarRecordSetDesconectado(strSQL, cCONNECT)

If Not Rs.EOF And Not Rs.BOF Then intNum_Transaccion = Rs!Num_Transaccion

With oParent
    .txtBanco_Cod = txtBanco_Origen_Cod
    .txtBanco_Des = txtBanco_Origen_Des
    .txtCuenta_Cod = txtCuenta_Origen_Cod
    .txtCuenta_Des = txtCuenta_Origen_Des
    .txtFec_Ini = txtFec_Operacion.Text
    .txtFec_Fin = txtFec_Operacion.Text
End With

If GrabarDetalle Then
    Grabar = True
Else
    Grabar = False
End If

End Function

Private Sub txt_Importe_GotFocus()
  SendKeys "{HOME}+{END}"
End Sub

Private Sub txt_Importe_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        SendKeys "{TAB}"
    End If
End Sub

Private Sub txtCod_TipAne_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cod_TipAnex", "Des_Tipanex", "CN_TipoAnexoContable where ", txtCod_TipAne, txtDes_TipAnex, 1, Me)
End Sub

Private Sub txtCuenta_Destino_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtConcepto_Cod_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
     Call Busca_Opcion("Cod_Concepto_Finanzas", "Des_Concepto_Finanzas", "Fi_Conceptos where Cod_Concepto_Finanzas in  (Select Cod_Concepto_Finanzas From  Fi_Tipo_Transaccion Where Cod_Transaccion = '" & strCod_Transaccion & "') or Flg_Seleccionable <> '' and ", txtConcepto_Cod, txtConcepto_Des, 1, Me)
  End If
End Sub

Private Sub txtCuenta_Origen_Cod_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    KeyAscii = 0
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

Private Sub txtDes_Chequera_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtSer_Cheque.SetFocus
    End If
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

Private Sub txtNum_Cheque_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtDes_TipAne.SetFocus
    End If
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

Private Sub txtSer_Cheque_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtNum_Cheque.SetFocus
    End If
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
    'txtCuenta_Origen_Cod = ""
    'txtCuenta_Origen_Des = ""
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
                        txtDes_TipAne.SetFocus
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
                            txtDes_TipAne.SetFocus
                        End If
                    Else
                    End If
                End If
                Set oTipo = Nothing
                Set Rs = Nothing
    End Select
End Sub



Private Sub txtCod_TipDoc_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cod_TipDoc", "Descripcion", "Fi_TiposDocum where ", txtCod_TipDoc, txtDes_TipDoc, 1, Me)
End Sub

Private Sub txtSer_Docum_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub


Private Sub txtNum_Docum_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
  SendKeys "{TAB}"
  If DevuelveCampo("select flg_prestamos from fi_conceptos where cod_concepto_finanzas='" & txtConcepto_Cod & "'", cCONNECT) = "S" Then
    txtCod_TipDoc.SetFocus
  End If
  End If
End Sub


Function GrabarDetalle() As Boolean
On Error GoTo errx

Dim Rs As New ADODB.Recordset, strSQL As String
Dim sAno As String
Dim sMes As String
Dim sanototal As String
Dim e As String

sAno = Year(txtFec_Operacion.Text)
sMes = StrZero(Month(txtFec_Operacion.Text), 2)
sanototal = sAno & "" & sMes
                                                                                                                  
                                                                                                                  
strSQL = "Fi_Man_Movimientos_Bancarios_Detalle_Trasferencias '" & StrOption & "'," & intNum_Transaccion & "," & 0 & ",'" _
          & txtConcepto_Cod & "'," & Format(txt_Importe, "#########.00") & ",'" & txtObservacion & "'," & txtTipo_Cambio & "," & txtOtro_Tipo_Cambio & ",'" _
          & "" & "'," & "0" & ",'" & vusu & "','" & txtCod_TipDoc & "','" & _
          txtSer_Docum & "','" & txtNum_Docum & "','',Null,0,0,'S','" & "" & _
          "',0," & 0 & "," & 0 & ", '', '', '" & sAnoPeriodoContableVigente & "'"
          ' & ",'" & sanototal & "','" & "" & "'"
          
ExecuteCommandSQL cCONNECT, strSQL
GrabarDetalle = True

Exit Function
errx:
    e = err.Description
    
    Aviso e, 3
       
End Function

Private Sub txtConcepto_Des_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
  Call Busca_Opcion("Cod_Concepto_Finanzas", "Des_Concepto_Finanzas", "Fi_Conceptos where Cod_Concepto_Finanzas in  (Select Cod_Concepto_Finanzas From  Fi_Tipo_Transaccion Where Cod_Transaccion = '" & strCod_Transaccion & "') or Flg_Seleccionable <> '' and ", txtConcepto_Cod, txtConcepto_Des, 2, Me)
  End If
End Sub

