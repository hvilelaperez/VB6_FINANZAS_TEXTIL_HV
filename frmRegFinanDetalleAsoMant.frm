VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmRegFinanDetalleAsoMant 
   ClientHeight    =   3045
   ClientLeft      =   2070
   ClientTop       =   2505
   ClientWidth     =   4080
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   3045
   ScaleWidth      =   4080
   Begin VB.Frame Frame1 
      Height          =   2295
      Left            =   120
      TabIndex        =   4
      Top             =   0
      Width           =   3855
      Begin VB.Frame Frame2 
         Height          =   615
         Left            =   120
         TabIndex        =   8
         Top             =   1440
         Width           =   2775
         Begin VB.OptionButton optCancela 
            Caption         =   "Cancela"
            Height          =   255
            Left            =   240
            TabIndex        =   10
            Top             =   240
            Value           =   -1  'True
            Width           =   975
         End
         Begin VB.OptionButton optAmortiza 
            Caption         =   "Amortiza"
            Height          =   255
            Left            =   1440
            TabIndex        =   9
            Top             =   240
            Width           =   975
         End
      End
      Begin VB.TextBox txtNro_Doc_Otros 
         Height          =   285
         Left            =   1680
         MaxLength       =   20
         TabIndex        =   0
         Top             =   360
         Width           =   1905
      End
      Begin VB.TextBox txtNum_Cuota 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1680
         TabIndex        =   1
         Text            =   "0"
         Top             =   720
         Width           =   825
      End
      Begin VB.TextBox txtImporte 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1650
         TabIndex        =   2
         Text            =   "0"
         Top             =   1080
         Width           =   1305
      End
      Begin VB.Label lbFinan 
         AutoSize        =   -1  'True
         Caption         =   "Nro Financiamiento  :"
         Height          =   195
         Left            =   120
         TabIndex        =   7
         Top             =   405
         Width           =   1500
      End
      Begin VB.Label lbCuota 
         AutoSize        =   -1  'True
         Caption         =   "Nro Cuota  :"
         Height          =   195
         Left            =   120
         TabIndex        =   6
         Top             =   765
         Width           =   855
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Importe :"
         Height          =   195
         Left            =   120
         TabIndex        =   5
         Top             =   1125
         Width           =   615
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   840
      TabIndex        =   3
      Top             =   2400
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmRegFinanDetalleAsoMant.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmRegFinanDetalleAsoMant"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public strNum_Corre As String, strNum_Corre_Asociado As String, StrOption As String
Public codigo As String, Descripcion As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

On Error GoTo dprDepurar

Dim strSQL As String

Select Case ActionName

Case Is = "ACEPTAR"
  If MsgBox("Esta seguro de Guardar esta Carta ", vbYesNo, "AVISO") = vbYes Then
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
 
Dim rs As New ADODB.Recordset, strSQL As String

strSQL = "Fi_Up_Man_Docum_Asociados '" & StrOption & "','" & strNum_Corre & "','" & strNum_Corre_Asociado & "'," & txtNum_Cuota & "," & Format(txtImporte, "#########.00") & ",'" & IIf(optCancela, "S", "N") & "'"
        
Set rs = CargarRecordSetDesconectado(strSQL, cCONNECT)

If Not rs.EOF And Not rs.BOF Then strNum_Corre_Asociado = rs!Num_Corre_Asociado
       
End Sub

Private Sub txtImporte_Change()
  If txtImporte = "" Then txtImporte = 0
End Sub

Private Sub txtImporte_GotFocus()
  SendKeys "{HOME}+{END}"
End Sub

Private Sub txtImporte_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    txtImporte = Format(txtImporte, "###,###.00")
    SendKeys "{TAB}"
  End If
  SoloNumeros txtImporte, KeyAscii, True, 4, 9
End Sub


Private Sub txtNro_Carta_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtNum_Factura_KeyPress(KeyAscii As Integer)

  If KeyAscii = 13 Then
    txtNum_Factura = Format(txtNum_Factura, "00000000")
    txtImporte = Format(DevuelveCampo("Select Isnull(Imp_Total,0)  From Cn_Ventas Where  Cod_TipDoc = 'FA' and Ser_Docum = '006' and  Num_Docum_Ventas ='" & txtNum_Factura & "'", cCONNECT), "###,###.00")
    SendKeys "{TAB}"
  End If
  
  If KeyAscii >= 48 And KeyAscii <= 57 _
    Or KeyAscii = 8 Or KeyAscii = 13 Then Else KeyAscii = 0
    
End Sub

Private Sub txtNum_Factura_LostFocus()
  txtNum_Factura = Format(txtNum_Factura, "00000000")
End Sub

Private Sub txtNro_Doc_Otros_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Busca_Opcion_Cuota "Fi_Muestra_Pagos_Asocia_Renovacion '" & txtNro_Doc_Otros & "'", txtNro_Doc_Otros, txtNum_Cuota, 1, Me
End Sub

Private Sub txtNum_Cuota_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Busca_Opcion_Cuota "Fi_Muestra_Pagos_Asocia_Renovacion '" & txtNro_Doc_Otros & "'", txtNro_Doc_Otros, txtNum_Cuota, 2, Me
End Sub

Sub Busca_Opcion_Cuota(strStore As String, txtCod As TextBox, txtDes As TextBox, Opcion As Integer, frmME As Form)

On Error GoTo Fin

Dim rstAux As ADODB.Recordset

    txtCod = ""
    txtDes = ""
    With frmBusqGeneral
        Set .oParent = frmME
        .SQuery = strStore
        .CARGAR_DATOS
        
        codigo = ""
        .DGridLista.Columns("Num_Corre").Visible = False
        .DGridLista.Columns("Importe").Format = "###,###.00"
        Set rstAux = .DGridLista.ADORecordset
        
        If rstAux.RecordCount > 1 Then
          .Show vbModal
        Else
          frmME.codigo = ".."
        End If
        If frmME.codigo <> "" And rstAux.RecordCount > 0 Then
            frmME.strNum_Corre_Asociado = Trim(rstAux!Num_Corre)
            frmME.txtImporte = rstAux!Importe
            txtCod = Trim(rstAux!Nro_Financiamiento)
            txtDes = Trim(rstAux!Sec_Pago)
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


