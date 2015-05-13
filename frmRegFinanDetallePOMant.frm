VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmRegFinanDetallePOMant 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Ingreso de Información Asociada"
   ClientHeight    =   2745
   ClientLeft      =   2055
   ClientTop       =   2490
   ClientWidth     =   4215
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2745
   ScaleWidth      =   4215
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Height          =   2100
      Left            =   120
      TabIndex        =   5
      Top             =   0
      Width           =   3975
      Begin VB.TextBox txtPO 
         Height          =   285
         Left            =   1410
         MaxLength       =   20
         TabIndex        =   2
         Top             =   1170
         Width           =   1905
      End
      Begin VB.TextBox txtImporte 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1410
         TabIndex        =   3
         Text            =   "0"
         Top             =   1650
         Width           =   1305
      End
      Begin VB.TextBox txtNum_Factura 
         Height          =   285
         Left            =   1380
         MaxLength       =   20
         TabIndex        =   1
         Top             =   720
         Width           =   1305
      End
      Begin VB.TextBox txtNro_Carta 
         Height          =   285
         Left            =   1410
         MaxLength       =   20
         TabIndex        =   0
         Top             =   270
         Width           =   1905
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Purchase Order :"
         Height          =   195
         Left            =   240
         TabIndex        =   9
         Top             =   1215
         Width           =   1200
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Importe :"
         Height          =   195
         Left            =   240
         TabIndex        =   8
         Top             =   1695
         Width           =   615
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Nro Factura:"
         Height          =   195
         Left            =   240
         TabIndex        =   7
         Top             =   765
         Width           =   885
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Carta Credito:"
         Height          =   195
         Left            =   240
         TabIndex        =   6
         Top             =   285
         Width           =   960
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   840
      TabIndex        =   4
      Top             =   2160
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmRegFinanDetallePOMant.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmRegFinanDetallePOMant"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public strNum_Corre As String, strNum_Factura As String, StrOption As String
Public IntNro_Cuota As Integer
Public sSecuencia As String, sCod_Cliente As String
Dim iNro_Digitos_Factura As Long

Private Sub Form_Load()
Dim Strsql As String
    
    Strsql = "SELECT Nro_Digitos_Factura FROM FI_CONTROL"
    iNro_Digitos_Factura = DevuelveCampo(Strsql, cCONNECT)
    
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo dprDepurar
Dim Strsql As String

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
 
Dim Rs As New ADODB.Recordset, Strsql As String

Strsql = "Fi_Up_Man_Docum_Cartas '" & StrOption & "','" & strNum_Corre & "','" & txtNum_Factura & "','" & txtNro_Carta & "'," & Format(txtImporte, "#########.00") & ",'" & txtPO.Text & "','" & sSecuencia & "', '" & sCod_Cliente & "'"
        
Set Rs = CargarRecordSetDesconectado(Strsql, cCONNECT)

If Not Rs.EOF And Not Rs.BOF Then strNum_Factura = txtNum_Factura
       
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
    
    txtNum_Factura = Format(txtNum_Factura, String(iNro_Digitos_Factura, "0"))
    txtImporte = Format(DevuelveCampo("Select Isnull(Imp_Total,0)  From Cn_Ventas Where  Cod_TipDoc = 'FA' and Ser_Docum = '006' and  Num_Docum_Ventas ='" & txtNum_Factura & "'", cCONNECT), "###,###.00")
    SendKeys "{TAB}"
  End If
  
  If KeyAscii >= 48 And KeyAscii <= 57 _
    Or KeyAscii = 8 Or KeyAscii = 13 Then Else KeyAscii = 0
    
End Sub

Private Sub txtNum_Factura_LostFocus()
  txtNum_Factura = Format(txtNum_Factura, String(iNro_Digitos_Factura, "0"))
End Sub

Private Sub txtPO_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub
