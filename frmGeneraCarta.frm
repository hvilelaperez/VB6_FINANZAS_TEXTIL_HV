VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{144A86C7-1AF0-44BA-9AA8-AF3AAF6043B8}#1.0#0"; "NumBox.ocx"
Begin VB.Form frmGeneraCarta 
   ClientHeight    =   3645
   ClientLeft      =   690
   ClientTop       =   1935
   ClientWidth     =   9420
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   3645
   ScaleWidth      =   9420
   Begin VB.Frame frCarta 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2775
      Left            =   120
      TabIndex        =   6
      Top             =   0
      Width           =   9135
      Begin VB.CheckBox chkImp_Mov 
         Alignment       =   1  'Right Justify
         Caption         =   "Importe Movimiento"
         Height          =   255
         Left            =   6930
         TabIndex        =   12
         Top             =   360
         Value           =   1  'Checked
         Width           =   1935
      End
      Begin VB.TextBox txtObservacion 
         Height          =   285
         Left            =   1680
         MaxLength       =   300
         TabIndex        =   2
         Top             =   1290
         Width           =   7185
      End
      Begin VB.TextBox txtDestinatario 
         Height          =   285
         Left            =   1680
         MaxLength       =   100
         TabIndex        =   1
         Top             =   840
         Width           =   7185
      End
      Begin VB.TextBox txtObservacion1 
         Height          =   285
         Left            =   1680
         MaxLength       =   300
         TabIndex        =   3
         Top             =   1800
         Width           =   7185
      End
      Begin VB.TextBox txtObservacion2 
         Height          =   285
         Left            =   1680
         MaxLength       =   300
         TabIndex        =   4
         Top             =   2280
         Width           =   7185
      End
      Begin NumBoxProject.NumBox txtFec_Operacion 
         Height          =   285
         Left            =   1680
         TabIndex        =   0
         Top             =   360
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
      Begin VB.Label Label7 
         Caption         =   "Primer Parrafo :"
         Height          =   255
         Left            =   240
         TabIndex        =   11
         Top             =   1305
         Width           =   1455
      End
      Begin VB.Label Label14 
         Caption         =   "Destinatario :"
         Height          =   255
         Left            =   240
         TabIndex        =   10
         Top             =   855
         Width           =   1455
      End
      Begin VB.Label Label15 
         Caption         =   "Segundo Parrafo :"
         Height          =   255
         Left            =   240
         TabIndex        =   9
         Top             =   1815
         Width           =   1455
      End
      Begin VB.Label Label16 
         Caption         =   "Tercer Parrafo :"
         Height          =   255
         Left            =   240
         TabIndex        =   8
         Top             =   2295
         Width           =   1455
      End
      Begin VB.Label Label8 
         Caption         =   "Fecha Emisión :"
         Height          =   255
         Left            =   240
         TabIndex        =   7
         Top             =   375
         Width           =   1335
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt3 
      Height          =   510
      Left            =   3360
      TabIndex        =   5
      Top             =   3000
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmGeneraCarta.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmGeneraCarta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public intNum_Transaccion As Long

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo HandlerError

Select Case ActionName

Case Is = "ACEPTAR"
      If MsgBox("Esta Seguro de Generar una Carta para este Movimiento", vbYesNo, "IMPORTANTE") = vbYes Then
         ExecuteCommandSQL cCONNECT, "Fi_Genera_Carta_Mov_Bancario '" & intNum_Transaccion & "','" & txtFec_Operacion.Text & "','" & txtDestinatario & "','" & txtObservacion & "','" & txtObservacion1 & "','" & txtObservacion2 & "','" & vusu & "','','','" & IIf(chkImp_Mov, "", "X") & "'"
         MsgBox "La Carta se ha Generado  Satisfactoriamente", vbInformation, "AVISO"
         Unload Me
      End If
Case Is = "CANCELAR"
      Unload Me
End Select

Exit Sub

Resume

HandlerError:
  errores err.Number
End Sub

Private Sub txtDestinatario_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtFec_Operacion_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtObservacion_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtObservacion1_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtObservacion2_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub
