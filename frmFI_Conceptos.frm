VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmFI_Conceptos 
   Caption         =   "Conceptos de Finanzas"
   ClientHeight    =   2805
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7830
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2805
   ScaleWidth      =   7830
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraDebeHaber 
      Caption         =   "Debe / Haber"
      Height          =   840
      Left            =   75
      TabIndex        =   9
      Top             =   795
      Width           =   2910
      Begin VB.OptionButton optHaber 
         Caption         =   "&Haber"
         Height          =   285
         Left            =   1560
         TabIndex        =   4
         Top             =   360
         Width           =   1155
      End
      Begin VB.OptionButton optDebe 
         Caption         =   "&Debe"
         Height          =   285
         Left            =   195
         TabIndex        =   3
         Top             =   345
         Width           =   1155
      End
   End
   Begin VB.TextBox txtDes_Concepto 
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   2235
      MaxLength       =   50
      TabIndex        =   0
      Top             =   75
      Width           =   5475
   End
   Begin VB.TextBox txtCod_Concepto 
      BackColor       =   &H80000014&
      Enabled         =   0   'False
      Height          =   285
      Left            =   1380
      MaxLength       =   11
      TabIndex        =   6
      Top             =   75
      Width           =   720
   End
   Begin VB.TextBox txtDes_CtaCont 
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   2685
      TabIndex        =   2
      Top             =   435
      Width           =   5010
   End
   Begin VB.TextBox txtCod_CtaCont 
      BackColor       =   &H80000014&
      Height          =   285
      Left            =   1380
      MaxLength       =   11
      TabIndex        =   1
      Top             =   435
      Width           =   1170
   End
   Begin FunctionsButtons.FunctButt FunctButt3 
      Height          =   510
      Left            =   2685
      TabIndex        =   5
      Top             =   2085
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
   Begin VB.Label Label2 
      Caption         =   "Cuenta Contable"
      Height          =   285
      Left            =   90
      TabIndex        =   8
      Top             =   450
      Width           =   1230
   End
   Begin VB.Label Label1 
      Caption         =   "Concepto"
      Height          =   285
      Left            =   90
      TabIndex        =   7
      Top             =   90
      Width           =   870
   End
End
Attribute VB_Name = "frmFI_Conceptos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Public sAccion As String
Public oParent As Object

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            Grabar
        Case "CANCELAR"
            Unload Me
    End Select
End Sub


Private Sub Grabar()
On Error GoTo errx
Dim sSql As String
Dim mRs As ADODB.Recordset
Dim sFlg_Debe_Haber As String
Dim vresp As Variant

If sAccion = "D" Then
    vresp = MsgBox("Confirma Eliminación del concepto seleccionado? ", vbYesNo + vbQuestion)
    If vresp = vbNo Then Exit Sub
End If

If optDebe Then
    sFlg_Debe_Haber = "D"
Else
    sFlg_Debe_Haber = "H"
End If

sSql = "FI_Man_Conceptos '$','$','$','$','$'"
sSql = VBsprintf(sSql, sAccion, txtCod_Concepto, txtDes_Concepto, sFlg_Debe_Haber, txtCod_CtaCont)
Set mRs = GetDataSet(cCONNECT, sSql)

If sAccion = "I" Then
    If Not mRs Is Nothing Then
        oParent.optConcepto.Value = True
        oParent.txtCod_Concepto.Text = mRs!cod_concepto_finanzas
        oParent.txtDes_Concepto.Text = mRs!des_concepto_finanzas
        mRs.Close
        Set mRs = Nothing
    End If
End If

oParent.Buscar
If Not oParent.oParent Is Nothing Then
    oParent.oParent.txtConcepto_Cod.Text = oParent.txtCod_Concepto.Text
    oParent.oParent.txtConcepto_Des.Text = oParent.txtDes_Concepto.Text
End If

Unload Me

Exit Sub
errx:
    errores err.Number
End Sub

Private Sub txtCod_CtaCont_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        Call Busca_Opcion("Cuenta", "Descripcion ", "CN_PLAN  where ", txtCod_CtaCont, txtDes_CtaCont, 1, Me)
        If sAccion = "I" And RTrim(txtDes_Concepto.Text) = "" Then
            txtDes_Concepto.SetFocus
        Else
            If sAccion <> "I" Then
                FunctButt3.SetFocus
            End If
        End If
    End If

End Sub

Private Sub txtDes_Concepto_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If sAccion <> "I" Then
            FunctButt3.SetFocus
        End If
    End If
    
End Sub

Private Sub txtDes_CtaCont_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    Call Busca_Opcion("Cuenta", "Descripcion ", "CN_PLAN  where ", txtCod_CtaCont, txtDes_CtaCont, 2, Me)
        If sAccion = "I" And RTrim(txtDes_Concepto.Text) = "" Then
            txtDes_Concepto.SetFocus
        Else
            If sAccion <> "I" Then
                FunctButt3.SetFocus
            End If
        End If
  End If
End Sub
