VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmRegDetraccionesMant 
   ClientHeight    =   4890
   ClientLeft      =   1425
   ClientTop       =   1845
   ClientWidth     =   7665
   LinkTopic       =   "Form1"
   ScaleHeight     =   4890
   ScaleWidth      =   7665
   Begin VB.Frame Frame1 
      Height          =   4095
      Left            =   120
      TabIndex        =   9
      Top             =   0
      Width           =   7455
      Begin VB.CheckBox Option1 
         Alignment       =   1  'Right Justify
         Caption         =   "Transporte de Bienes"
         Height          =   255
         Left            =   5085
         TabIndex        =   17
         Top             =   3660
         Width           =   1995
      End
      Begin VB.TextBox txtGlosa 
         Height          =   285
         Left            =   1770
         MaxLength       =   50
         TabIndex        =   6
         Top             =   3120
         Width           =   5385
      End
      Begin VB.TextBox txtCod_PDB 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1770
         MaxLength       =   5
         TabIndex        =   5
         Top             =   2640
         Width           =   705
      End
      Begin VB.TextBox txtNumeral 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1770
         TabIndex        =   4
         Text            =   "0"
         Top             =   2160
         Width           =   945
      End
      Begin VB.TextBox txtAnexo 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1770
         TabIndex        =   3
         Text            =   "0"
         Top             =   1680
         Width           =   945
      End
      Begin VB.TextBox txtPorcentaje 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1770
         TabIndex        =   2
         Text            =   "0"
         Top             =   1200
         Width           =   945
      End
      Begin VB.CheckBox chkSeleccionable 
         Alignment       =   1  'Right Justify
         Caption         =   "Seleccionable"
         Height          =   255
         Left            =   240
         TabIndex        =   7
         Top             =   3600
         Width           =   1695
      End
      Begin VB.TextBox txtCod_Doc 
         Height          =   285
         Left            =   1770
         MaxLength       =   3
         TabIndex        =   0
         Top             =   240
         Width           =   705
      End
      Begin VB.TextBox txtDescripcion 
         Height          =   285
         Left            =   1770
         MaxLength       =   150
         TabIndex        =   1
         Top             =   720
         Width           =   5385
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Glosa  :"
         Height          =   195
         Left            =   240
         TabIndex        =   16
         Top             =   3165
         Width           =   540
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Cod PDB :"
         Height          =   195
         Left            =   240
         TabIndex        =   15
         Top             =   2685
         Width           =   750
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Numeral :"
         Height          =   195
         Left            =   240
         TabIndex        =   14
         Top             =   2175
         Width           =   675
      End
      Begin VB.Label Label3 
         Caption         =   "Anexo  :"
         Height          =   255
         Left            =   240
         TabIndex        =   13
         Top             =   1695
         Width           =   615
      End
      Begin VB.Label labe1 
         AutoSize        =   -1  'True
         Caption         =   "Porcentaje :"
         Height          =   195
         Left            =   240
         TabIndex        =   12
         Top             =   1215
         Width           =   855
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Codigo :"
         Height          =   195
         Left            =   240
         TabIndex        =   11
         Top             =   285
         Width           =   585
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Descripcion  :"
         Height          =   195
         Left            =   240
         TabIndex        =   10
         Top             =   765
         Width           =   975
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   5040
      TabIndex        =   8
      Top             =   4200
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmRegDetraccionesMant2.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmRegDetraccionesMant"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Public strTipo_Retencion As String, StrOption As String


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

On Error GoTo dprDepurar

Dim strSQL As String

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

strSQL = "Cn_Up_Man_TipoRetencion '" & StrOption & "','" & strTipo_Retencion & "','" & txtCod_Doc & "','" & txtDescripcion & "'," _
          & txtPorcentaje & "," & txtAnexo & "," & txtNumeral & ",'" & IIf(chkSeleccionable, "S", "N") & "','" & txtCod_PDB & "','" & txtGlosa & "','" & IIf(Option1, "S", "N") & "'"
          
Set Rs = CargarRecordSetDesconectado(strSQL, cCONNECT)

If Not Rs.BOF And Rs.EOF Then strTipo_Retencion = Rs!Tipo_Retencion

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


Private Sub txtAnexo_Change()
  If txtAnexo = "" Then txtAnexo = 0
End Sub

Private Sub txtAnexo_GotFocus()
  SendKeys "{HOME}+{END}"
End Sub

Private Sub txtAnexo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  SoloNumeros txtAnexo, KeyAscii, False, 0, 6
End Sub

Private Sub txtCod_Doc_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtCod_PDB_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtDescripcion_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtGlosa_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtNumeral_Change()
  If txtNumeral = "" Then txtNumeral = 0
End Sub

Private Sub txtNumeral_GotFocus()
  SendKeys "{HOME}+{END}"
End Sub

Private Sub txtNumeral_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  SoloNumeros txtNumeral, KeyAscii, False, 0, 6
End Sub

Private Sub txtPorcentaje_Change()
  If txtPorcentaje = "" Then txtPorcentaje = 0
End Sub

Private Sub txtPorcentaje_GotFocus()
  SendKeys "{HOME}+{END}"
End Sub

Private Sub txtPorcentaje_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  SoloNumeros txtPorcentaje, KeyAscii, True, 2, 5
End Sub

