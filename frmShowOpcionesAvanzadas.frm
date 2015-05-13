VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Begin VB.Form frmShowOpcionesAvanzadas 
   Caption         =   "Opciones Avanzadas"
   ClientHeight    =   2715
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7800
   LinkTopic       =   "Form1"
   ScaleHeight     =   2715
   ScaleWidth      =   7800
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frm1 
      Height          =   1695
      Left            =   120
      TabIndex        =   8
      Top             =   840
      Visible         =   0   'False
      Width           =   7575
      Begin VB.CommandButton CmdProcesar01 
         Caption         =   "&Procesar Reversión"
         Height          =   375
         Left            =   5040
         TabIndex        =   12
         Top             =   1080
         Width           =   2055
      End
      Begin VB.TextBox TxtAnioReg 
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   2040
         Locked          =   -1  'True
         MaxLength       =   6
         TabIndex        =   6
         Top             =   1050
         Width           =   660
      End
      Begin VB.TextBox TxtMesReg 
         BackColor       =   &H00C0FFFF&
         Height          =   285
         Left            =   2760
         Locked          =   -1  'True
         MaxLength       =   2
         TabIndex        =   7
         Top             =   1050
         Width           =   360
      End
      Begin VB.TextBox txtBanco_Des 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2040
         MaxLength       =   30
         TabIndex        =   3
         Top             =   240
         Width           =   5295
      End
      Begin VB.TextBox txtBanco_Cod 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1200
         MaxLength       =   3
         TabIndex        =   2
         Top             =   240
         Width           =   720
      End
      Begin VB.TextBox txtCuenta_Des 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2040
         MaxLength       =   30
         TabIndex        =   5
         Top             =   640
         Width           =   5295
      End
      Begin VB.TextBox txtCuenta_Cod 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1200
         MaxLength       =   3
         TabIndex        =   4
         Top             =   640
         Width           =   720
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         Caption         =   "Ultima Conciliación :"
         Height          =   195
         Index           =   3
         Left            =   120
         TabIndex        =   11
         Top             =   1070
         Width           =   1425
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         Caption         =   "Banco :"
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   10
         Top             =   240
         Width           =   555
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta :"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   9
         Top             =   650
         Width           =   600
      End
   End
   Begin VB.Frame Frame1 
      Height          =   855
      Left            =   120
      TabIndex        =   1
      Top             =   0
      Width           =   7575
      Begin VB.ComboBox CbProceso 
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   2040
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   300
         Width           =   5295
      End
      Begin VB.Label Lbl1 
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         BackStyle       =   0  'Transparent
         Caption         =   "PROCESO A REALIZAR"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Index           =   2
         Left            =   120
         TabIndex        =   13
         Top             =   340
         Width           =   1725
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   360
      Top             =   4920
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmShowOpcionesAvanzadas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public Codigo As String, DESCRIPCION As String

Private Sub CbProceso_Click()
    If CbProceso.Text = "Revertir Cierre Conciliación Bancaria" Then
       Frm1.Visible = True
    End If
End Sub

Function ValidaDatos() As Boolean
Dim Rs As New ADODB.Recordset

ValidaDatos = False
If Len(txtBanco_Cod.Text) = 0 Or Len(txtBanco_Des.Text) = 0 Or Len(txtCuenta_Cod.Text) = 0 Or Len(txtCuenta_Des.Text) = 0 Then
   TxtAnioReg.Text = "": TxtMesReg.Text = ""
Else
    Set Rs = CargarRecordSetDesconectado("select Ano_Conciliacion, Mes_Conciliacion " & _
                                         "from TG_Bancos_Cuentas where Cod_Banco='" & txtBanco_Cod.Text & "' and Sec_Cuenta_Banco='" & txtCuenta_Cod.Text & "'", cCONNECT)
    If Not Rs.EOF Then
       TxtAnioReg.Text = Rs(0): TxtMesReg.Text = Rs(1)
       ValidaDatos = True
    Else
        MsgBox "Verifique los Datos...", vbExclamation, "Aviso Importante"
    End If
End If
End Function

Private Sub CmdProcesar01_Click()
On Error GoTo errx
Dim sSQL As String, Rev_Año As String, Rev_Mes As String

If ValidaDatos = False Then MsgBox "Verifique los Datos...", vbExclamation, "Aviso Importante": Exit Sub


If TxtMesReg.Text = "01" Then
   Rev_Mes = "12"
   Rev_Año = Format(CInt(TxtAnioReg.Text) - 1, "0000")
Else
   Rev_Mes = Format(CInt(TxtMesReg.Text) - 1, "00")
   Rev_Año = Format(TxtAnioReg.Text, "0000")
End If

sSQL = "Update TG_Bancos_Cuentas set Ano_Conciliacion='" & Rev_Año & "',Mes_Conciliacion='" & Rev_Mes & "' where Cod_Banco='" & txtBanco_Cod.Text & "' and Sec_Cuenta_Banco='" & txtCuenta_Cod.Text & "' and Ano_Conciliacion='" & TxtAnioReg.Text & "' and  Mes_Conciliacion='" & TxtMesReg.Text & "'"
ExecuteSQL cCONNECT, sSQL

If kMESSAGE_INF_PROCESS_SATISFACTO = 102 Then
   txtBanco_Cod.Text = "": txtBanco_Des.Text = ""
   txtCuenta_Cod.Text = "": txtCuenta_Des.Text = ""
   TxtAnioReg.Text = "": TxtMesReg.Text = ""
   Mensaje kMESSAGE_INF_PROCESS_SATISFACTO
   Screen.MousePointer = vbDefault
   Exit Sub
End If

errx:
    errores err.Number
    Screen.MousePointer = vbDefault
End Sub

Private Sub Form_Load()
   CbProceso.AddItem "Revertir Cierre Conciliación Bancaria"
End Sub

Private Sub txtBanco_Cod_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
     Call Busca_Opcion("Cod_Banco", "Nom_Banco", " TG_Banco Where Flg_Operativo = '*' and ", txtBanco_Cod, txtBanco_Des, 1, Me)
     Call ValidaDatos
  End If
End Sub
Private Sub txtBanco_Des_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       Call Busca_Opcion("Cod_Banco", "Nom_Banco", " TG_Banco Where Flg_Operativo = '*' and ", txtBanco_Cod, txtBanco_Des, 2, Me)
       Call ValidaDatos
    End If
End Sub

Private Sub txtCuenta_Cod_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       txtCuenta_Cod = Format(txtCuenta_Cod, "000")
       Call Busca_Opcion_Cuenta("Sec_Cuenta_Banco", "cod_cuenta", "Tg_Bancos_Cuentas where Cod_Banco ='" & txtBanco_Cod.Text & "' and ", txtCuenta_Cod, txtCuenta_Des, 1, Me)
       Call ValidaDatos
    End If
End Sub

Private Sub txtCuenta_Cod_LostFocus()
  txtCuenta_Cod = Format(txtCuenta_Cod, "000")
End Sub

Private Sub txtCuenta_Des_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    Call Busca_Opcion_Cuenta("Sec_Cuenta_Banco", "cod_cuenta", "Tg_Bancos_Cuentas where Cod_Banco ='" & txtBanco_Cod & "' and ", txtCuenta_Cod, txtCuenta_Des, 2, Me)
    Call ValidaDatos
  End If
End Sub
