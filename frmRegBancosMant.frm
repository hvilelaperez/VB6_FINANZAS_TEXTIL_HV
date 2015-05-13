VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmRegBancosMant 
   ClientHeight    =   2850
   ClientLeft      =   810
   ClientTop       =   1695
   ClientWidth     =   7770
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   2850
   ScaleWidth      =   7770
   Begin VB.Frame Frame1 
      Height          =   2055
      Left            =   120
      TabIndex        =   4
      Top             =   0
      Width           =   7455
      Begin VB.TextBox txtAbreviatura 
         Height          =   285
         Left            =   1770
         MaxLength       =   10
         TabIndex        =   8
         Top             =   1680
         Width           =   825
      End
      Begin VB.TextBox txtContacto 
         Height          =   285
         Left            =   1770
         MaxLength       =   80
         TabIndex        =   2
         Top             =   1200
         Width           =   5385
      End
      Begin VB.TextBox txtBanco_Cod 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1770
         TabIndex        =   0
         Text            =   "0"
         Top             =   240
         Width           =   825
      End
      Begin VB.TextBox txtBanco_Des 
         Height          =   285
         Left            =   1770
         MaxLength       =   80
         TabIndex        =   1
         Top             =   720
         Width           =   5385
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Abreviatura  :"
         Height          =   195
         Left            =   240
         TabIndex        =   9
         Top             =   1725
         Width           =   945
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Contacto  :"
         Height          =   195
         Left            =   240
         TabIndex        =   7
         Top             =   1245
         Width           =   780
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Codigo Banco :"
         Height          =   195
         Left            =   240
         TabIndex        =   6
         Top             =   285
         Width           =   1095
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Descripcion  :"
         Height          =   195
         Left            =   240
         TabIndex        =   5
         Top             =   765
         Width           =   975
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2520
      TabIndex        =   3
      Top             =   2280
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmRegBancosMant.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmRegBancosMant"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public strBanco_Cod As String, StrOption As String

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
 
Dim rs As New ADODB.Recordset, strSQL As String

strSQL = "Fi_Up_Man_TG_Banco '" & StrOption & "','" & txtBanco_Cod & "','" & txtBanco_Des & "','" & txtContacto & "','" & txtAbreviatura & "'"
        
Set rs = CargarRecordSetDesconectado(strSQL, cCONNECT)

If Not rs.EOF And Not rs.BOF Then strBanco_Cod = rs!Cod_Banco
       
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
