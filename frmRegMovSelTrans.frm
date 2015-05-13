VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmRegMovSelTrans 
   Caption         =   "Seleccion Tipo de Transaccion"
   ClientHeight    =   1905
   ClientLeft      =   1410
   ClientTop       =   1365
   ClientWidth     =   5685
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   1905
   ScaleWidth      =   5685
   Begin VB.Frame Frame1 
      Height          =   975
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   5415
      Begin VB.TextBox txtTansac_Des 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2175
         MaxLength       =   30
         TabIndex        =   2
         Top             =   360
         Width           =   2970
      End
      Begin VB.TextBox txtTansac_Cod 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1440
         MaxLength       =   11
         TabIndex        =   1
         Top             =   360
         Width           =   600
      End
      Begin VB.Label Label26 
         AutoSize        =   -1  'True
         Caption         =   "Tipo Trasaccion :"
         Height          =   195
         Left            =   120
         TabIndex        =   3
         Top             =   375
         Width           =   1245
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1560
      TabIndex        =   4
      Top             =   1200
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmRegMovSelTrans.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmRegMovSelTrans"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public codigo As String, Descripcion As String
Public strTransaccion As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

Select Case ActionName

Case "ACEPTAR"
  txtTansac_Cod_KeyPress 13
  If txtTansac_Cod = "" Then
    MsgBox "Tiene q seleccionar una Transaccion", vbInformation, "AVISO"
    Exit Sub
  End If
  strTransaccion = txtTansac_Cod
  Unload Me
Case "CANCELAR"
  strTransaccion = ""
  Unload Me
End Select
End Sub

Private Sub txtTansac_Cod_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cod_Transaccion", "Descripcion", " Fi_Tipo_Transaccion where Flg_Seleccionable = '*' and ", txtTansac_Cod, txtTansac_Des, 1, Me)
End Sub

Private Sub txtTansac_Des_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cod_Transaccion", "Descripcion", " Fi_Tipo_Transaccion where Flg_Seleccionable = '*' and ", txtTansac_Cod, txtTansac_Des, 2, Me)
End Sub
