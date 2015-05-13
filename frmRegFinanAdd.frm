VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{144A86C7-1AF0-44BA-9AA8-AF3AAF6043B8}#1.0#0"; "NumBox.ocx"
Begin VB.Form frmRegFinanAdd 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Adiciona Financiamiento"
   ClientHeight    =   7230
   ClientLeft      =   540
   ClientTop       =   1305
   ClientWidth     =   9315
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7230
   ScaleWidth      =   9315
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   6630
      TabIndex        =   30
      Top             =   6600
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
      Height          =   6495
      Left            =   120
      TabIndex        =   31
      Top             =   0
      Width           =   9015
      Begin VB.TextBox txtNum_Docum_Asociado 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   6555
         MaxLength       =   20
         TabIndex        =   4
         Top             =   720
         Width           =   2130
      End
      Begin VB.CheckBox chkLibor 
         Alignment       =   1  'Right Justify
         Caption         =   "Libor"
         Height          =   255
         Left            =   4575
         TabIndex        =   21
         Top             =   3735
         Width           =   1095
      End
      Begin VB.TextBox txtPorc_Interes 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   3480
         TabIndex        =   20
         Text            =   "0"
         Top             =   3720
         Width           =   825
      End
      Begin VB.TextBox txtTipoInteres 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   1680
         MaxLength       =   10
         TabIndex        =   19
         Text            =   " "
         Top             =   3720
         Width           =   825
      End
      Begin VB.TextBox txtOtro_Tipo_Cambio 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   7440
         TabIndex        =   18
         Text            =   "0"
         Top             =   3330
         Visible         =   0   'False
         Width           =   825
      End
      Begin VB.TextBox txtTipo_Cambio 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   7440
         TabIndex        =   17
         Text            =   "0"
         Top             =   2970
         Visible         =   0   'False
         Width           =   825
      End
      Begin VB.TextBox txtGlosa 
         Height          =   285
         Left            =   1680
         MaxLength       =   100
         TabIndex        =   26
         Top             =   5520
         Visible         =   0   'False
         Width           =   7185
      End
      Begin VB.TextBox txtNum_Docum 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   3510
         MaxLength       =   20
         TabIndex        =   3
         Top             =   750
         Width           =   2130
      End
      Begin VB.TextBox txtSer_Docum 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   1665
         MaxLength       =   3
         TabIndex        =   2
         Top             =   705
         Width           =   840
      End
      Begin VB.TextBox txTasa 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   7440
         MaxLength       =   15
         TabIndex        =   22
         Top             =   3720
         Width           =   1305
      End
      Begin VB.CheckBox chkCarta 
         Alignment       =   1  'Right Justify
         Caption         =   "Genera Carta"
         Height          =   255
         Left            =   6480
         TabIndex        =   47
         TabStop         =   0   'False
         Top             =   360
         Value           =   1  'Checked
         Width           =   2175
      End
      Begin VB.TextBox txtDes_Moneda 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   2655
         TabIndex        =   6
         Top             =   1095
         Width           =   2970
      End
      Begin VB.TextBox txtCod_Moneda 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   1680
         MaxLength       =   4
         TabIndex        =   5
         Text            =   " "
         Top             =   1080
         Width           =   825
      End
      Begin VB.TextBox txtObservacion1 
         Height          =   285
         Left            =   1680
         MaxLength       =   300
         TabIndex        =   25
         Text            =   "y el producto a exportar son prendas de Algodón"
         Top             =   5040
         Width           =   7185
      End
      Begin VB.TextBox txtDestinatario 
         Height          =   285
         Left            =   1680
         MaxLength       =   100
         TabIndex        =   23
         Top             =   4080
         Width           =   7185
      End
      Begin VB.TextBox txtObservacion 
         Height          =   285
         Left            =   1680
         MaxLength       =   300
         TabIndex        =   24
         Text            =   "Correspondientes al % del Valor F.O.B. de embarques a realizarse en los meses de"
         Top             =   4530
         Width           =   7185
      End
      Begin VB.TextBox txtCuenta_Cod 
         Height          =   285
         Left            =   1680
         MaxLength       =   11
         TabIndex        =   9
         Top             =   1815
         Width           =   825
      End
      Begin VB.TextBox txtCuenta_Des 
         Height          =   285
         Left            =   2655
         MaxLength       =   30
         TabIndex        =   10
         Top             =   1815
         Width           =   2970
      End
      Begin VB.TextBox txtImporte_Base 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1680
         TabIndex        =   16
         Text            =   "0"
         Top             =   3360
         Width           =   1305
      End
      Begin VB.TextBox txtDes_TipAne 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   2085
         TabIndex        =   13
         Top             =   2580
         Width           =   3585
      End
      Begin VB.TextBox txtDes_TipAnex 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   3000
         MaxLength       =   11
         TabIndex        =   38
         Top             =   2580
         Visible         =   0   'False
         Width           =   705
      End
      Begin VB.TextBox txtCod_TipAne 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   1680
         MaxLength       =   4
         TabIndex        =   37
         Text            =   "P"
         Top             =   2595
         Width           =   360
      End
      Begin VB.TextBox txtNum_Ruc 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   7440
         MaxLength       =   11
         TabIndex        =   14
         Top             =   2580
         Width           =   1305
      End
      Begin VB.TextBox txtBanco_Cod 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1665
         MaxLength       =   11
         TabIndex        =   7
         Top             =   1440
         Width           =   825
      End
      Begin VB.TextBox txtBanco_Des 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2655
         MaxLength       =   30
         TabIndex        =   8
         Top             =   1455
         Width           =   2970
      End
      Begin VB.TextBox txtCod_TipDoc 
         Height          =   285
         Left            =   1680
         MaxLength       =   4
         TabIndex        =   0
         Top             =   360
         Width           =   825
      End
      Begin VB.TextBox txtDes_TipDoc 
         Height          =   285
         Left            =   2655
         TabIndex        =   1
         Top             =   360
         Width           =   2970
      End
      Begin VB.TextBox txtNro_Dias 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1680
         TabIndex        =   15
         Text            =   "0"
         Top             =   2970
         Width           =   825
      End
      Begin NumBoxProject.NumBox txtFec_Emi 
         Height          =   285
         Left            =   1680
         TabIndex        =   11
         Top             =   2190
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
      Begin VB.Frame frCarta 
         BorderStyle     =   0  'None
         Height          =   495
         Left            =   120
         TabIndex        =   51
         Top             =   5880
         Visible         =   0   'False
         Width           =   7095
         Begin VB.TextBox txtCarta_Des 
            Height          =   285
            Left            =   1560
            TabIndex        =   29
            Top             =   120
            Width           =   2385
         End
         Begin VB.TextBox txtCarta_Cod 
            Height          =   285
            Left            =   4800
            MaxLength       =   4
            TabIndex        =   52
            Top             =   120
            Visible         =   0   'False
            Width           =   600
         End
         Begin VB.Label Label16 
            Caption         =   "Carta de Credito :"
            Height          =   255
            Left            =   0
            TabIndex        =   53
            Top             =   135
            Width           =   1335
         End
      End
      Begin VB.Frame frWarrant 
         BorderStyle     =   0  'None
         Height          =   375
         Left            =   120
         TabIndex        =   54
         Top             =   6000
         Visible         =   0   'False
         Width           =   7095
         Begin VB.TextBox txtWarrant 
            Height          =   285
            Left            =   1560
            TabIndex        =   27
            Top             =   0
            Width           =   1065
         End
         Begin VB.TextBox txtCod_Warrant 
            Height          =   285
            Left            =   2880
            TabIndex        =   28
            Top             =   0
            Visible         =   0   'False
            Width           =   825
         End
         Begin VB.Label Label6 
            Caption         =   "Warrant :"
            Height          =   255
            Left            =   0
            TabIndex        =   55
            Top             =   15
            Width           =   615
         End
      End
      Begin NumBoxProject.NumBox txtFec_Prog 
         Height          =   285
         Left            =   7440
         TabIndex        =   12
         Top             =   2190
         Visible         =   0   'False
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
      Begin VB.Label Label20 
         Caption         =   "Numero Docum. Asociado:"
         Height          =   585
         Left            =   5820
         TabIndex        =   61
         Top             =   585
         Width           =   855
      End
      Begin VB.Label Label19 
         AutoSize        =   -1  'True
         Caption         =   "% Interes :"
         Height          =   195
         Left            =   2640
         TabIndex        =   60
         Top             =   3765
         Width           =   735
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Interes :"
         Height          =   195
         Left            =   120
         TabIndex        =   59
         Top             =   3765
         Width           =   930
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         Caption         =   "Otro Tipo Cambio :"
         Height          =   195
         Left            =   5880
         TabIndex        =   58
         Top             =   3375
         Visible         =   0   'False
         Width           =   1320
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Cambio :"
         Height          =   195
         Left            =   5880
         TabIndex        =   57
         Top             =   3015
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.Label Label8 
         Caption         =   "Glosa :"
         Height          =   255
         Left            =   120
         TabIndex        =   56
         Top             =   5535
         Visible         =   0   'False
         Width           =   1455
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Fecha Desembolso :"
         Height          =   195
         Left            =   5880
         TabIndex        =   50
         Top             =   2235
         Visible         =   0   'False
         Width           =   1455
      End
      Begin VB.Label Label5 
         Caption         =   "Numero :"
         Height          =   255
         Left            =   2760
         TabIndex        =   49
         Top             =   735
         Width           =   855
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Serie :"
         Height          =   195
         Left            =   120
         TabIndex        =   48
         Top             =   765
         Width           =   450
      End
      Begin VB.Label Label11 
         Caption         =   "Moneda :"
         Height          =   255
         Left            =   120
         TabIndex        =   46
         Top             =   1095
         Width           =   735
      End
      Begin VB.Label Label15 
         Caption         =   "Segundo Parrafo :"
         Height          =   255
         Left            =   120
         TabIndex        =   45
         Top             =   5055
         Width           =   1455
      End
      Begin VB.Label Label14 
         Caption         =   "Destinatario :"
         Height          =   255
         Left            =   120
         TabIndex        =   44
         Top             =   4080
         Width           =   1455
      End
      Begin VB.Label Label2 
         Caption         =   "Primer Parrafo :"
         Height          =   255
         Left            =   120
         TabIndex        =   43
         Top             =   4545
         Width           =   1455
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta :"
         Height          =   195
         Left            =   120
         TabIndex        =   42
         Top             =   1830
         Width           =   600
      End
      Begin VB.Label lbImporte_Base 
         AutoSize        =   -1  'True
         Caption         =   "Importe Base :"
         Height          =   195
         Left            =   120
         TabIndex        =   41
         Top             =   3360
         Width           =   1020
      End
      Begin VB.Label Label28 
         AutoSize        =   -1  'True
         Caption         =   "R.U.C."
         Height          =   195
         Left            =   5880
         TabIndex        =   40
         Top             =   2625
         Width           =   480
      End
      Begin VB.Label Label27 
         AutoSize        =   -1  'True
         Caption         =   "Anexo :"
         Height          =   195
         Left            =   120
         TabIndex        =   39
         Top             =   2625
         Width           =   540
      End
      Begin VB.Label Label26 
         AutoSize        =   -1  'True
         Caption         =   "Banco :"
         Height          =   195
         Left            =   120
         TabIndex        =   36
         Top             =   1470
         Width           =   555
      End
      Begin VB.Label Label12 
         Caption         =   "Tipo Documento :"
         Height          =   255
         Left            =   120
         TabIndex        =   35
         Top             =   375
         Width           =   1335
      End
      Begin VB.Label Label10 
         Caption         =   "Tasa Carta:"
         Height          =   255
         Left            =   5880
         TabIndex        =   34
         Top             =   3735
         Width           =   855
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Nro Dias :"
         Height          =   195
         Left            =   120
         TabIndex        =   33
         Top             =   3015
         Width           =   705
      End
      Begin VB.Label Label7 
         Caption         =   "Fecha Registro :"
         Height          =   255
         Left            =   120
         TabIndex        =   32
         Top             =   2205
         Width           =   1335
      End
   End
End
Attribute VB_Name = "frmRegFinanAdd"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String, DESCRIPCION As String, StrOption As String, strNum_Corre As String, _
       strCod_Anxo As String, strCod_Anxo_Banco As String, strSQL As String, strCod_Banco As String, strDes_Banco As String

Private Sub chkLibor_Click()
  Tasa
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

On Error GoTo dprDepurar

Select Case ActionName

Case Is = "GRABAR"
  If MsgBox("Desea Grabar el " & txtDes_TipDoc, vbYesNo, "AVISO") = vbYes Then
    Grabar
    Unload Me
  End If
Case Is = "CANCELAR"
  strNum_Corre = ""
  Unload Me
End Select

Exit Sub

Resume

dprDepurar:

errores err.Number

End Sub

Sub Grabar()
Dim Rs As New ADODB.Recordset

strSQL = "Fi_Up_Man_Fi_Docum '" & StrOption & "','" & strNum_Corre & "','P','" & strCod_Anxo_Banco & "','" _
        & txtCod_TipDoc & "','" & txtSer_Docum & "','" & txtNum_Docum & "'," & IIf(txtFec_Emi.Text = "", "NULL", "'" & txtFec_Emi.Text & "'") & ",'" _
        & txtCod_Moneda & "','" & txtCod_TipAne & "','" & strCod_Anxo & "','" & txtBanco_Cod & "','" _
        & txtWarrant & "'," & IIf(txtFec_Prog.Text = "", "NULL", "'" & txtFec_Prog.Text & "'") & "," & txtNro_Dias & ",'" & txTasa & "','" & txtCarta_Cod & "','" _
        & txtCarta_Des & "','" & txtGlosa & "','" & vusu & "','" & ComputerName & "'," & Format(txtImporte_Base, "#########.00") & ",'" _
        & txtCuenta_Cod & "','" & txtDestinatario & "','" & txtObservacion & "','" & txtObservacion1 & "','" _
        & IIf(chkCarta, "S", "N") & "'," & txtTipo_Cambio & "," & txtOtro_Tipo_Cambio & ",'" & txtTipoInteres & "'," _
        & txtPorc_Interes & ",'" & IIf(chkLibor, "S", "N") & "','" & _
        txtNum_Docum_Asociado.Text & "', '" & sAnoPeriodoContableVigente & "'"
        
Set Rs = CargarRecordSetDesconectado(strSQL, cCONNECT)

If Not Rs.EOF And Not Rs.BOF Then strNum_Corre = Rs!Num_Corre
strCod_Anxo = txtBanco_Cod
strDes_Banco = txtBanco_Des

End Sub

Sub Cambio_FR()

If StrOption = "U" Then
  If txtCod_TipDoc = "WA" Then
    frCarta.Visible = False
    frWarrant.Visible = True
  Else
    frCarta.Visible = True
    frWarrant.Visible = False
  End If
End If

If DevuelveCampo("Select Flg_Carta From FI_TipDocum_Otros Where Cod_TipDoc_Otros ='" & txtCod_TipDoc & "'", cCONNECT) = "S" Then
  chkCarta.Visible = True
  chkCarta.Value = 1
Else
  chkCarta.Visible = False
  chkCarta.Value = 0
End If

If txtCod_TipDoc = "WA" Then
  txtCod_TipAne.Enabled = False
  txtDes_TipAne.Enabled = False
  txtNum_Ruc.Enabled = False
  strCod_Anxo = ""
  txtCod_TipAne.Text = ""
  txtDes_TipAne.Text = ""
  txtNum_Ruc.Text = ""
Else
  txtCod_TipAne.Enabled = True
  txtDes_TipAne.Enabled = True
  txtNum_Ruc.Enabled = True
End If

'If txtCod_TipDoc = "FT" Then
'    txtFec_Prog.Enabled = False
'Else
'    txtFec_Prog.Enabled = True
'End If

End Sub

Private Sub txTasa_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtBanco_Cod_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion_Anexo_Banco("Num_Ruc", "Des_Anexo", "", txtBanco_Cod, txtBanco_Des, 1, Me)
  txtDestinatario = DevuelveCampo("Select Contacto From Tg_Banco Where Cod_Banco = '" & txtBanco_Cod & "'", cCONNECT)
  Limpia_Cuenta
End Sub

Private Sub txtBanco_Des_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion_Anexo_Banco("Num_Ruc", "Des_Anexo", "", txtBanco_Cod, txtBanco_Des, 2, Me)
  txtDestinatario = DevuelveCampo("Select Contacto From Tg_Banco Where Cod_Banco = '" & txtBanco_Cod & "'", cCONNECT)
  Limpia_Cuenta
End Sub

Private Sub txtCarta_Cod_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtCarta_Des_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cod_Cliente", "Num_CartaCredito", "TG_Carta_Credito where ", txtCarta_Cod, txtCarta_Des, 2, Me)
End Sub

Private Sub txtCod_Moneda_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cod_Moneda", "Nom_Moneda", "TG_Moneda where ", txtCod_Moneda, txtDes_Moneda, 1, Me)
End Sub

Private Sub txtCod_TipAne_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cod_TipAnex", "Des_Tipanex", "CN_TipoAnexoContable where ", txtCod_TipAne, txtDes_TipAnex, 1, Me)
End Sub

Private Sub txtCod_TipDoc_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    Call Busca_Opcion("Cod_TipDoc_Otros", "Des_TipDoc_Otros", "Fi_TipDocum_Otros where ", txtCod_TipDoc, txtDes_TipDoc, 1, Me)
    Cambio_FR
  End If
End Sub

Private Sub txtCod_TipDoc_LostFocus()
  Cambio_FR
End Sub

Sub Limpia_Cuenta()
  txtCuenta_Cod = ""
  txtCuenta_Des = ""
  txtCod_Moneda = ""
  txtDes_Moneda = ""
  txtCod_Moneda.Enabled = True
  txtDes_Moneda.Enabled = True
End Sub
Private Sub txtCuenta_Cod_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion_Cuenta("Sec_Cuenta_Banco", "cod_cuenta", "Tg_Bancos_Cuentas where Cod_Banco ='" & txtBanco_Cod & "' and ", txtCuenta_Cod, txtCuenta_Des, 1, Me)
  Check_Moneda_Cuenta
End Sub

Private Sub txtCuenta_Des_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion_Cuenta("Sec_Cuenta_Banco", "cod_cuenta", "Tg_Bancos_Cuentas where Cod_Banco ='" & txtBanco_Cod & "' and ", txtCuenta_Cod, txtCuenta_Des, 2, Me)
  Check_Moneda_Cuenta
End Sub

Private Sub txtDes_Moneda_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cod_Moneda", "Nom_Moneda", "TG_Moneda where ", txtCod_Moneda, txtDes_Moneda, 2, Me)
End Sub

Private Sub txtDes_TipAne_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    Call Busca_Opcion_Anexo1("Num_Ruc", "Des_Anexo", txtCod_TipAne, txtNum_Ruc, txtDes_TipAne, txtCod_TipAne, 2, Me)
    SendKeys "{TAB}"
  End If
End Sub

Private Sub txtDes_TipDoc_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    Call Busca_Opcion("Cod_TipDoc_Otros", "Des_TipDoc_Otros", "Fi_TipDocum_Otros where ", txtCod_TipDoc, txtDes_TipDoc, 2, Me)
    Cambio_FR
  End If
End Sub

Private Sub txtDestinatario_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtFec_Emi_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtFec_Prog_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    SendKeys "{TAB}"
  End If
End Sub

Private Sub txtFec_Prog_LostFocus()
    txtTipo_Cambio = DevuelveCampo("Select dbo.SM_OBTIENE_TIPO_CAMBIO('" & txtFec_Prog.Text & "')", cCONNECT)
    txtOtro_Tipo_Cambio = DevuelveCampo("Select dbo.SM_OBTIENE_TIPO_CAMBIO_EUROS('" & txtFec_Prog.Text & "')", cCONNECT)
End Sub

Private Sub txtImporte_Base_GotFocus()
  SendKeys "{HOME}+{END}"
End Sub

Private Sub txtImporte_Base_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  SoloNumeros txtImporte_Base, KeyAscii, True, 2, 18
End Sub

Private Sub txtImporte_Base_LostFocus()
 txtImporte_Base = Format(txtImporte_Base, "###,##0.00")
End Sub

Private Sub txtNro_Dias_GotFocus()
  SendKeys "{HOME}+{END}"
End Sub

Private Sub txtNro_Dias_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  If KeyAscii >= 48 And KeyAscii <= 57 _
    Or KeyAscii = 8 Or KeyAscii = 13 Then Else KeyAscii = 0
End Sub

Private Sub txtNro_Dias_LostFocus()
  If txtNro_Dias = "" Then txtNro_Dias = 0
End Sub

Private Sub txtNum_Docum_Asociado_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtNum_Docum_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtNum_Docum_LostFocus()
  If Trim(txtGlosa) = "" Then txtGlosa = txtDes_TipDoc & " " & txtNum_Docum
End Sub

Private Sub txtNum_Ruc_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion_Anexo1("Num_Ruc", "Des_Anexo", txtCod_TipAne, txtNum_Ruc, txtDes_TipAne, txtCod_TipAne, 1, Me)
End Sub

Private Sub txtObservacion_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtObservacion1_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Sub Check_Moneda_Cuenta()
 txtCod_Moneda = DevuelveCampo("select Cod_Moneda from tg_bancos_cuentas Where Cod_Banco = '" & txtBanco_Cod & "' and Sec_Cuenta_Banco = '" & txtCuenta_Cod & "'", cCONNECT)
 If txtCod_Moneda <> "" Then
    txtDes_Moneda = DevuelveCampo("select Nom_Moneda from tg_moneda Where Cod_Moneda = '" & txtCod_Moneda & "'", cCONNECT)
    txtCod_Moneda.Enabled = False
    txtDes_Moneda.Enabled = False
 Else
    txtDes_Moneda = ""
    txtCod_Moneda.Enabled = True
    txtDes_Moneda.Enabled = True
 End If
End Sub

Private Sub txtOtro_Tipo_Cambio_LostFocus()
 If txtOtro_Tipo_Cambio = "" Then txtOtro_Tipo_Cambio = 0
End Sub

Private Sub txtPorc_Interes_Change()
  Tasa
End Sub

Private Sub txtPorc_Interes_GotFocus()
  SendKeys "{HOME}+{END}"
End Sub

Private Sub txtPorc_Interes_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  SoloNumeros txtPorc_Interes, KeyAscii, True, 2, 3
End Sub

Private Sub txtPorc_Interes_LostFocus()
  If txtPorc_Interes = "" Then txtPorc_Interes = 0
End Sub


Private Sub txtSer_Docum_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtOtro_Tipo_Cambio_GotFocus()
  SendKeys "{HOME}+{END}"
End Sub

Private Sub txtOtro_Tipo_Cambio_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  SoloNumeros txtOtro_Tipo_Cambio, KeyAscii, True, 4, 3
End Sub

Private Sub txtTipo_Cambio_GotFocus()
  SendKeys "{HOME}+{END}"
End Sub

Private Sub txtTipo_Cambio_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  SoloNumeros txtTipo_Cambio, KeyAscii, True, 4, 3
End Sub

Private Sub txtTipo_Cambio_LostFocus()
  If txtTipo_Cambio = "" Then txtTipo_Cambio = 0
End Sub

Private Sub txtTipoInteres_Change()
  Tasa
End Sub

Private Sub txtTipoInteres_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtWarrant_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cod_Banco", "Num_Warrant", "Hi_Warrants where Cod_Banco = '" & txtBanco_Cod & "' and ", txtCod_Warrant, txtWarrant, 2, Me)
End Sub

Sub Tasa()

txTasa = ""
 
If txtTipoInteres <> "" Then
  txTasa = txtTipoInteres & " "
End If

If chkLibor Then
  txTasa = txTasa & "L + "
End If

If CInt(txtPorc_Interes) <> 0 Then
  txTasa = txTasa & Trim(CStr(txtPorc_Interes)) & "%"
End If

End Sub
