VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmRegMovDetalleTrans 
   ClientHeight    =   4650
   ClientLeft      =   1440
   ClientTop       =   1905
   ClientWidth     =   6765
   LinkTopic       =   "Form1"
   ScaleHeight     =   4650
   ScaleWidth      =   6765
   Begin VB.Frame frCab 
      Height          =   3975
      Left            =   120
      TabIndex        =   17
      Top             =   0
      Width           =   6525
      Begin VB.CommandButton cmdConcepto 
         Caption         =   "..."
         Height          =   285
         Left            =   6045
         TabIndex        =   33
         Top             =   240
         Width           =   375
      End
      Begin VB.Frame frAmortizaciones 
         BorderStyle     =   0  'None
         Height          =   375
         Left            =   120
         TabIndex        =   30
         Top             =   3480
         Width           =   6015
         Begin VB.TextBox txtKilos_Amortizados 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   1440
            TabIndex        =   14
            Text            =   "0"
            Top             =   0
            Width           =   1305
         End
         Begin VB.TextBox txtFardos_Amortizados 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   4560
            TabIndex        =   15
            Text            =   "0"
            Top             =   0
            Width           =   1305
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Kilos Amortizados :"
            Height          =   195
            Left            =   0
            TabIndex        =   32
            Top             =   15
            Width           =   1320
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "Fardos Amortizados :"
            Height          =   195
            Left            =   3000
            TabIndex        =   31
            Top             =   15
            Width           =   1470
         End
      End
      Begin VB.Frame frDetalle 
         BorderStyle     =   0  'None
         Height          =   1815
         Left            =   120
         TabIndex        =   23
         Top             =   1680
         Width           =   6015
         Begin VB.TextBox txtDes_Contrapartida 
            Height          =   285
            Left            =   2400
            TabIndex        =   13
            Top             =   1440
            Width           =   3465
         End
         Begin VB.TextBox txtCod_Contrapartida 
            Height          =   285
            Left            =   1440
            MaxLength       =   4
            TabIndex        =   12
            Top             =   1440
            Width           =   825
         End
         Begin VB.TextBox txt_Importe 
            Alignment       =   1  'Right Justify
            Height          =   285
            Left            =   1440
            TabIndex        =   6
            Text            =   "0"
            Top             =   0
            Width           =   1305
         End
         Begin VB.TextBox txtObservacion 
            Height          =   285
            Left            =   1440
            MaxLength       =   100
            TabIndex        =   11
            Top             =   1080
            Width           =   4425
         End
         Begin VB.TextBox txtSer_Docum 
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Left            =   1440
            MaxLength       =   3
            TabIndex        =   9
            Top             =   720
            Width           =   825
         End
         Begin VB.TextBox txtCod_TipDoc 
            Height          =   285
            Left            =   1440
            MaxLength       =   4
            TabIndex        =   7
            Top             =   360
            Width           =   825
         End
         Begin VB.TextBox txtDes_TipDoc 
            Height          =   285
            Left            =   2400
            TabIndex        =   8
            Top             =   360
            Width           =   3465
         End
         Begin VB.TextBox txtNum_Docum 
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Left            =   3495
            MaxLength       =   20
            TabIndex        =   10
            Top             =   720
            Width           =   2370
         End
         Begin MSComCtl2.DTPicker dtpFecha 
            Height          =   315
            Left            =   4440
            TabIndex        =   34
            Top             =   0
            Width           =   1155
            _ExtentX        =   2037
            _ExtentY        =   556
            _Version        =   393216
            CustomFormat    =   "MM / yyyy"
            Format          =   23789571
            CurrentDate     =   39267
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "Descontar de  :"
            Height          =   195
            Left            =   3240
            TabIndex        =   35
            Top             =   0
            Width           =   1095
         End
         Begin VB.Label Label6 
            Caption         =   "Contra-Partida  :"
            Height          =   255
            Left            =   0
            TabIndex        =   29
            Top             =   1455
            Width           =   1215
         End
         Begin VB.Label Label10 
            Caption         =   "Importe :"
            Height          =   255
            Left            =   0
            TabIndex        =   28
            Top             =   15
            Width           =   615
         End
         Begin VB.Label Label2 
            Caption         =   "Observacion :"
            Height          =   255
            Left            =   0
            TabIndex        =   27
            Top             =   1095
            Width           =   1455
         End
         Begin VB.Label Label12 
            Caption         =   "Tipo Documento :"
            Height          =   255
            Left            =   0
            TabIndex        =   26
            Top             =   375
            Width           =   1335
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Serie :"
            Height          =   195
            Left            =   0
            TabIndex        =   25
            Top             =   765
            Width           =   450
         End
         Begin VB.Label Label3 
            Caption         =   "Numero :"
            Height          =   255
            Left            =   2520
            TabIndex        =   24
            Top             =   735
            Width           =   855
         End
      End
      Begin VB.TextBox txtNum_Cuota 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   4560
         TabIndex        =   5
         Text            =   "0"
         Top             =   1320
         Width           =   825
      End
      Begin VB.TextBox txtNro_Doc_Otros 
         Height          =   285
         Left            =   1560
         MaxLength       =   20
         TabIndex        =   4
         Top             =   1320
         Width           =   1905
      End
      Begin VB.TextBox txtTipo_Cambio 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1560
         TabIndex        =   2
         Text            =   "0"
         Top             =   600
         Width           =   825
      End
      Begin VB.TextBox txtConcepto_Cod 
         Height          =   285
         Left            =   1560
         MaxLength       =   4
         TabIndex        =   0
         Top             =   240
         Width           =   825
      End
      Begin VB.TextBox txtOtro_Tipo_Cambio 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1560
         TabIndex        =   3
         Text            =   "0"
         Top             =   960
         Width           =   825
      End
      Begin VB.TextBox txtConcepto_Des 
         Height          =   285
         Left            =   2520
         TabIndex        =   1
         Top             =   240
         Width           =   3465
      End
      Begin VB.Label lbCuota 
         AutoSize        =   -1  'True
         Caption         =   "Nro Cuota  :"
         Height          =   195
         Left            =   3600
         TabIndex        =   22
         Top             =   1365
         Width           =   855
      End
      Begin VB.Label lbFinan 
         AutoSize        =   -1  'True
         Caption         =   "Nro Financiamiento  :"
         Height          =   195
         Left            =   120
         TabIndex        =   21
         Top             =   1365
         Width           =   1500
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Cambio :"
         Height          =   195
         Left            =   120
         TabIndex        =   20
         Top             =   645
         Width           =   975
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Otro Tipo Cambio :"
         Height          =   195
         Left            =   120
         TabIndex        =   19
         Top             =   1005
         Width           =   1320
      End
      Begin VB.Label Label5 
         Caption         =   "Concepto  :"
         Height          =   255
         Left            =   120
         TabIndex        =   18
         Top             =   255
         Width           =   855
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1920
      TabIndex        =   16
      Top             =   4080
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
Attribute VB_Name = "frmRegMovDetalleTrans"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public intNum_Transaccion As String, IntSecuencia As Integer, StrOption As String, strNum_Corre_Otros As String, strCod_Transaccion As String
Public Codigo As String, DESCRIPCION As String, Prestamos As String
Public oParent As Object

Private Sub cmdConcepto_Click()
    Load frmShowFI_Conceptos
    Set frmShowFI_Conceptos.oParent = Me
    frmShowFI_Conceptos.Show vbModal
    Set frmShowFI_Conceptos = Nothing
End Sub



Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

On Error GoTo dprDepurar

Dim strSQL As String

Select Case ActionName

Case Is = "ACEPTAR"
  If MsgBox("Esta seguro de Registrar este concepto ", vbYesNo, "AVISO") = vbYes Then
      Grabar
      oParent.Buscar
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
Dim sAno As String
Dim sMes As String
Dim sanototal As String

sAno = Year(dtpFecha.Value)
sMes = StrZero(Month(dtpFecha.Value), 2)
sanototal = sAno & "" & sMes
                                                                                                                  
                                                                                                                  
strSQL = "Fi_Man_Movimientos_Bancarios_Detalle_Trasferencias '" & StrOption & "'," & intNum_Transaccion & "," & IntSecuencia & ",'" _
          & txtConcepto_Cod & "'," & Format(txt_Importe, "#########.00") & ",'" & txtObservacion & "'," & txtTipo_Cambio & "," & txtOtro_Tipo_Cambio & ",'" _
          & strNum_Corre_Otros & "'," & txtNum_Cuota & ",'" & vusu & "','" & _
          txtCod_TipDoc & "','" & txtSer_Docum & "','" & txtNum_Docum & _
          "','',Null,0,0,'S','" & txtCod_Contrapartida & "',0," & txtKilos_Amortizados & _
          "," & txtFardos_Amortizados & ",'" & sanototal & "','" & Prestamos & _
          "', '" & sAnoPeriodoContableVigente & "'"
          
Set Rs = CargarRecordSetDesconectado(strSQL, cCONNECT)

'If Not Rs.EOF And Not Rs.BOF ' Then IntSecuencia = Rs!Secuencia
       
End Sub

Private Sub txt_Importe_Change()
  If txt_Importe = "" Then txt_Importe = 0
End Sub

Private Sub txt_Importe_GotFocus()
  SendKeys "{HOME}+{END}"
End Sub

Private Sub txt_Importe_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  SoloNumeros txt_Importe, KeyAscii, True, 2, 12
  
  If DevuelveCampo("select flg_prestamos from fi_conceptos where cod_concepto_finanzas='" & txtConcepto_Cod & "'", cCONNECT) = "S" Then
    txtNum_Cuota.SetFocus
  End If
  
End Sub

Private Sub txt_Importe_LostFocus()
  txt_Importe = Format(txt_Importe, "###,###.00")
End Sub

Private Sub txtCod_Contrapartida_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cod_Concepto_Finanzas", "Des_Concepto_Finanzas", "Fi_Conceptos where Cod_Concepto_Finanzas in  (Select Cod_Concepto_Finanzas From  Fi_Tipo_Transaccion Where Cod_Transaccion = '" & strCod_Transaccion & "') or Flg_Seleccionable <> '' and ", txtCod_Contrapartida, txtDes_Contrapartida, 1, Me)
End Sub

Private Sub txtCod_TipDoc_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cod_TipDoc", "Descripcion", "Fi_TiposDocum where ", txtCod_TipDoc, txtDes_TipDoc, 1, Me)
End Sub

Private Sub txtConcepto_Cod_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
  Call Busca_Opcion("Cod_Concepto_Finanzas", "Des_Concepto_Finanzas", "Fi_Conceptos where Cod_Concepto_Finanzas in  (Select Cod_Concepto_Finanzas From  Fi_Tipo_Transaccion Where Cod_Transaccion = '" & strCod_Transaccion & "') or Flg_Seleccionable <> '' and ", txtConcepto_Cod, txtConcepto_Des, 1, Me)
  Cambio_Transaccion
  End If
End Sub

Private Sub txtConcepto_Des_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
  Call Busca_Opcion("Cod_Concepto_Finanzas", "Des_Concepto_Finanzas", "Fi_Conceptos where Cod_Concepto_Finanzas in  (Select Cod_Concepto_Finanzas From  Fi_Tipo_Transaccion Where Cod_Transaccion = '" & strCod_Transaccion & "') or Flg_Seleccionable <> '' and ", txtConcepto_Cod, txtConcepto_Des, 2, Me)
  Cambio_Transaccion
  End If
End Sub

Private Sub txtDes_Contrapartida_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cod_Concepto_Finanzas", "Des_Concepto_Finanzas", "Fi_Conceptos where Cod_Concepto_Finanzas in  (Select Cod_Concepto_Finanzas From  Fi_Tipo_Transaccion Where Cod_Transaccion = '" & strCod_Transaccion & "') or Flg_Seleccionable <> '' and ", txtCod_Contrapartida, txtDes_Contrapartida, 1, Me)
End Sub

Private Sub txtDes_TipDoc_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cod_TipDoc", "Descripcion", "Fi_TiposDocum where ", txtCod_TipDoc, txtDes_TipDoc, 2, Me)
End Sub

Private Sub txtFardos_Amortizados_Change()
  If txtFardos_Amortizados = "" Then txtFardos_Amortizados = 0
End Sub

Private Sub txtFardos_Amortizados_GotFocus()
  SendKeys "{HOME}+{END}"
End Sub

Private Sub txtFardos_Amortizados_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  SoloNumeros txtFardos_Amortizados, KeyAscii, False, 0, 3
End Sub

Private Sub txtKilos_Amortizados_Change()
  If txtKilos_Amortizados = "" Then txtKilos_Amortizados = 0
End Sub

Private Sub txtKilos_Amortizados_GotFocus()
  SendKeys "{HOME}+{END}"
End Sub

Private Sub txtKilos_Amortizados_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  SoloNumeros txtKilos_Amortizados, KeyAscii, True, 2, 12
End Sub

Private Sub txtNro_Doc_Otros_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Busca_Opcion_Cuota "Fi_Muestra_Cuotas_Financiamientos " & intNum_Transaccion & ",'','" & txtConcepto_Cod & "'", txtNro_Doc_Otros, txtNum_Cuota, 1, Me
End Sub

Private Sub txtNum_Cuota_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
  Busca_Opcion_Cuota "Fi_Muestra_Cuotas_Financiamientos " & intNum_Transaccion & ",'','" & txtConcepto_Cod & "'", txtNro_Doc_Otros, txtNum_Cuota, 2, Me
    If DevuelveCampo("select flg_prestamos from fi_conceptos where cod_concepto_finanzas='" & txtConcepto_Cod & "'", cCONNECT) = "S" Then
        txtCod_TipDoc.SetFocus
    End If
  End If
End Sub

Private Sub txtNum_Docum_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
  SendKeys "{TAB}"
  If DevuelveCampo("select flg_prestamos from fi_conceptos where cod_concepto_finanzas='" & txtConcepto_Cod & "'", cCONNECT) = "S" Then
    txtCod_TipDoc.SetFocus
  End If
  End If
End Sub

Private Sub txtObservacion_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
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
  If DevuelveCampo("select flg_prestamos from fi_conceptos where cod_concepto_finanzas='" & txtConcepto_Cod & "'", cCONNECT) = "S" Then
    txt_Importe.SetFocus
  End If
End Sub

Private Sub txtSer_Docum_KeyPress(KeyAscii As Integer)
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

Sub Busca_Opcion_Cuota(strStore As String, txtCod As TextBox, txtDes As TextBox, Opcion As Integer, frmME As Form)

On Error GoTo Fin

Dim rstAux As ADODB.Recordset

    txtCod = ""
   ' txtDes = ""
    With frmBusqGeneral
        Set .oParent = frmME
        .SQuery = strStore
        .CARGAR_DATOS
        
        Codigo = ""
        .DGridLista.Columns("Num_Corre").Visible = False
        .DGridLista.Columns("Num_Cuota").Width = 945
        .DGridLista.Columns("Imp_Cuota").Width = 1410
        .DGridLista.Columns("Fec_VenDoc").Width = 1125
        .DGridLista.Columns("Importe_Pendiente").Format = "###,###.00"
        Set rstAux = .DGridLista.ADORecordset
        
        If rstAux.RecordCount > 1 Then
          .Show vbModal
        Else
          frmME.Codigo = ".."
        End If
        If frmME.Codigo <> "" And rstAux.RecordCount > 0 Then
            frmME.strNum_Corre_Otros = Trim(rstAux!Num_Corre)
            frmME.txt_Importe = Format(rstAux!Importe_Pendiente, "###,###.00")
            txtDes = Trim(rstAux!Num_Cuota)
            txtCod = Trim(rstAux!Nro_Financiamiento)
            Select Case Opcion
            Case 1: SendKeys "{TAB}": SendKeys "{TAB}"
            Case 2: SendKeys "{TAB}"
            End Select
        Else
            SendKeys "{TAB}"
        End If
        
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
   
    
Exit Sub
Resume
Fin:
On Error Resume Next
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda de Descuento (" & Opcion & ")"
End Sub
'
'Sub Cambio_Transaccion()
'
'
'
'    txtNro_Doc_Otros = ""
'    txtNum_Cuota = 0
'    strNum_Corre_Otros = ""
'    txtNro_Doc_Otros.Visible = False
'    txtNum_Cuota.Visible = False
'    lbFinan.Visible = False
'    lbCuota.Visible = False
'    frDetalle.Top = 1320
'    frCab.Height = 3495
'
'
'
'
'If DevuelveCampo("Select Flg_Requiere_FI_Docum_Otros from fi_conceptos Where Cod_Concepto_Finanzas ='" & txtConcepto_Cod & "'", cCONNECT) = "S" Then
'  frDetalle.Top = 1680
'  txtNro_Doc_Otros.Visible = True
'  txtNum_Cuota.Visible = True
'  lbFinan.Visible = True
'  lbCuota.Visible = True
'  frCab.Height = 3975
'End If
'
'If DevuelveCampo("Select Cod_TipDoc From Fi_conceptos Where Cod_Concepto_Finanzas = '" & txtConcepto_Cod & "'", cCONNECT) = "WA" Then
'  frAmortizaciones.Visible = True
'Else
'  frAmortizaciones.Visible = False
'End If
'
'
'End Sub

Sub Cambio_Transaccion()

If DevuelveCampo("select flg_prestamos from fi_conceptos where cod_concepto_finanzas='" & txtConcepto_Cod & "'", cCONNECT) = "S" Then
  txtNro_Doc_Otros = ""
  txtNum_Cuota = 0
  strNum_Corre_Otros = ""
  txtNum_Cuota.Visible = True
  lbCuota.Visible = True
  Label11.Enabled = True
  dtpFecha.Enabled = True
  Label11.Visible = True
  dtpFecha.Visible = True
  lbFinan.Visible = False
  txtNro_Doc_Otros.Visible = False
  frDetalle.Top = 1680
  frCab.Height = 3595

Else
    txtNro_Doc_Otros = ""
    txtNum_Cuota = 0
    strNum_Corre_Otros = ""
    txtNro_Doc_Otros.Visible = False
    txtNum_Cuota.Visible = False
    lbFinan.Visible = False
    lbCuota.Visible = False
    Label11.Enabled = False
    dtpFecha.Enabled = False
    Label11.Visible = False
    dtpFecha.Visible = False
    frDetalle.Top = 1320
    frCab.Height = 3495

End If


If DevuelveCampo("Select Flg_Requiere_FI_Docum_Otros from fi_conceptos Where Cod_Concepto_Finanzas ='" & txtConcepto_Cod & "'", cCONNECT) = "S" Then
  frDetalle.Top = 1680
  txtNro_Doc_Otros.Visible = True
  txtNum_Cuota.Visible = True
  lbFinan.Visible = True
  lbCuota.Visible = True
  frCab.Height = 3975
End If

If DevuelveCampo("Select Cod_TipDoc From Fi_conceptos Where Cod_Concepto_Finanzas = '" & txtConcepto_Cod & "'", cCONNECT) = "WA" Then
  frAmortizaciones.Visible = True
Else
  frAmortizaciones.Visible = False

End If


End Sub


Sub Cambio_Transaccion_s(PRES As String)

If PRES = "S" Then
  txtNum_Cuota.Visible = True
  lbCuota.Visible = True
        Label11.Enabled = True
    dtpFecha.Enabled = True
    Label11.Visible = True
    dtpFecha.Visible = True
'    txtNro_Doc_Otros = ""
'    txtNum_Cuota = 0
'    strNum_Corre_Otros = ""
'    txtNro_Doc_Otros.Visible = False
'    lbFinan.Visible = False
'    frDetalle.Top = 1320
'    frCab.Height = 3495
Else
    txtNro_Doc_Otros = ""
    txtNum_Cuota = 0
    strNum_Corre_Otros = ""
    txtNro_Doc_Otros.Visible = False
    txtNum_Cuota.Visible = False
    lbFinan.Visible = False
    lbCuota.Visible = False
        Label11.Enabled = False
    dtpFecha.Enabled = False
    Label11.Visible = False
    dtpFecha.Visible = False
    frDetalle.Top = 1320
    frCab.Height = 3495
End If



If DevuelveCampo("Select Flg_Requiere_FI_Docum_Otros from fi_conceptos Where Cod_Concepto_Finanzas ='" & txtConcepto_Cod & "'", cCONNECT) = "S" Then
  frDetalle.Top = 1680
  txtNro_Doc_Otros.Visible = True
  txtNum_Cuota.Visible = True
  lbFinan.Visible = True
  lbCuota.Visible = True
  frCab.Height = 3975
End If

If DevuelveCampo("Select Cod_TipDoc From Fi_conceptos Where Cod_Concepto_Finanzas = '" & txtConcepto_Cod & "'", cCONNECT) = "WA" Then
  frAmortizaciones.Visible = True
Else
  frAmortizaciones.Visible = False
End If


End Sub


Private Sub txtSer_Cheque_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtNum_Cheque.SetFocus
    End If
End Sub

