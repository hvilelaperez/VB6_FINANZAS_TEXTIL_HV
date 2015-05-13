VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{71ED96E1-5967-46DB-BB10-BD36D6EC1412}#1.0#0"; "Mantenimientos.ocx"
Begin VB.Form frmMantTipo_Certificados 
   Caption         =   "Tipo de Certificados"
   ClientHeight    =   7335
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7125
   LinkTopic       =   "Form1"
   ScaleHeight     =   7335
   ScaleWidth      =   7125
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraDatos 
      Caption         =   "Datos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3000
      Left            =   135
      TabIndex        =   0
      Top             =   3465
      Width           =   6900
      Begin VB.TextBox txtUlt_mes_cerrado 
         Height          =   285
         Left            =   1035
         TabIndex        =   14
         Top             =   2370
         Width           =   2370
      End
      Begin VB.TextBox txtDescripcion 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1035
         TabIndex        =   5
         Top             =   720
         Width           =   4725
      End
      Begin VB.TextBox txtCodigo 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1050
         Locked          =   -1  'True
         TabIndex        =   4
         Top             =   330
         Width           =   630
      End
      Begin VB.TextBox txtDireccion 
         Enabled         =   0   'False
         Height          =   300
         Left            =   1035
         TabIndex        =   3
         Top             =   1110
         Width           =   4725
      End
      Begin VB.TextBox txtRuc 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1050
         TabIndex        =   2
         Top             =   1500
         Width           =   2295
      End
      Begin VB.TextBox txtContacto 
         Height          =   300
         Left            =   1035
         TabIndex        =   1
         Top             =   1875
         Width           =   2370
      End
      Begin VB.Label Label6 
         Caption         =   "Ult Mes Cerrado"
         Height          =   360
         Left            =   180
         TabIndex        =   13
         Top             =   2370
         Width           =   675
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Descripcion"
         Height          =   195
         Left            =   120
         TabIndex        =   10
         Top             =   750
         Width           =   840
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Codigo"
         Height          =   195
         Left            =   150
         TabIndex        =   9
         Top             =   390
         Width           =   495
      End
      Begin VB.Label Label2 
         Caption         =   "Serie"
         Height          =   225
         Left            =   135
         TabIndex        =   8
         Top             =   1155
         Width           =   810
      End
      Begin VB.Label Label3 
         Caption         =   "Retencion"
         Height          =   285
         Left            =   150
         TabIndex        =   7
         Top             =   1500
         Width           =   780
      End
      Begin VB.Label Label5 
         Caption         =   "Ult Año Cerrado"
         Height          =   420
         Left            =   150
         TabIndex        =   6
         Top             =   1860
         Width           =   720
      End
   End
   Begin GridEX20.GridEX gexAlmacenAduana 
      Height          =   3165
      Left            =   150
      TabIndex        =   11
      Top             =   75
      Width           =   6855
      _ExtentX        =   12091
      _ExtentY        =   5583
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      RecordNavigator =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmMantTipo_Certificados.frx":0000
      Column(2)       =   "frmMantTipo_Certificados.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmMantTipo_Certificados.frx":016C
      FormatStyle(2)  =   "frmMantTipo_Certificados.frx":02A4
      FormatStyle(3)  =   "frmMantTipo_Certificados.frx":0354
      FormatStyle(4)  =   "frmMantTipo_Certificados.frx":0408
      FormatStyle(5)  =   "frmMantTipo_Certificados.frx":04E0
      FormatStyle(6)  =   "frmMantTipo_Certificados.frx":0598
      ImageCount      =   0
      PrinterProperties=   "frmMantTipo_Certificados.frx":0678
   End
   Begin Mantenimientos.MantFunc MantFunc2 
      Height          =   540
      Left            =   1770
      TabIndex        =   12
      Top             =   6630
      Width           =   3570
      _ExtentX        =   6297
      _ExtentY        =   953
      Custom          =   $"frmMantTipo_Certificados.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   135
      Top             =   6675
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmMantTipo_Certificados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Stipo As String
Public strSql As String
Public SQL As String
Public codigo As String
Public Descripcion As String

Private Sub Form_Load()
Call CARGA_GRID
Call INHABILITA_DATOS
End Sub

Sub CARGA_GRID()
    
    strSql = "EXEC TG_Muestra_Docum_Certificados"
    
    Set gexAlmacenAduana.ADORecordset = CargarRecordSetDesconectado(strSql, cCONNECT)
    
    SetGeneralGridEX gexAlmacenAduana, 0, 1
    
    If Me.gexAlmacenAduana.RowCount > 0 Then
    Call CARGA_DATOS
    End If
    
End Sub

Public Sub LIMPIA_DATOS()
    Me.txtCodigo.Text = ""
    Me.txtDescripcion.Text = ""
    Me.txtDireccion.Text = ""
    Me.txtRuc.Text = ""
    Me.txtContacto.Text = ""
    Me.txtUlt_mes_cerrado = ""
    
End Sub

Public Sub HABILITA_DATOS()
'    If Stipo = "I" Then
'        Me.txtCodigo.Enabled = True
'    End If
'        Me.txtDescripcion.Enabled = True
'        Me.txtDireccion.Enabled = True
'        Me.txtRuc.Enabled = True
        Me.txtContacto.Enabled = True
        Me.txtUlt_mes_cerrado.Enabled = True
End Sub

Public Sub INHABILITA_DATOS()
'    Me.txtCodigo.Enabled = False
'    Me.txtDescripcion.Enabled = False
'    Me.txtDireccion.Enabled = False
'    Me.txtRuc.Enabled = False
    Me.txtContacto.Enabled = False
    Me.txtUlt_mes_cerrado.Enabled = False
End Sub

Sub SALVAR_DATOS()
    Dim strSql As String
    On Error GoTo Salvar_DatosErr
 
    strSql = "EXEC AS_Man_DOCUM_CERTIFICADOS '" & Stipo & "','" & Trim(txtCodigo.Text) & "','" & Trim(txtDescripcion.Text) & "','" & Trim(txtDireccion.Text) & "','" & Trim(txtRuc.Text) & "','" & Trim(txtContacto.Text) & "','" & Trim(txtUlt_mes_cerrado.Text) & "'"
      
    ExecuteCommandSQL cCONNECT, strSql

    Dim amensaje As New clsMessages
    amensaje.codigo = CodeMsg.kMESSAGE_INF_DATA_SAVE
    Informa "", amensaje
    
    Exit Sub
Salvar_DatosErr:
    ErrorHandler err, "Salvar_Datos"
End Sub

Public Sub CARGA_DATOS()
    If Me.gexAlmacenAduana.RowCount > 0 Then
        Me.txtCodigo.Text = gexAlmacenAduana.Value(gexAlmacenAduana.Columns("CODIGO").Index)
        Me.txtDescripcion.Text = gexAlmacenAduana.Value(gexAlmacenAduana.Columns("DESCRIPCION").Index)
        Me.txtDireccion.Text = gexAlmacenAduana.Value(gexAlmacenAduana.Columns("SERIE").Index)
        Me.txtRuc.Text = gexAlmacenAduana.Value(gexAlmacenAduana.Columns("RETENCION").Index)
        Me.txtContacto.Text = gexAlmacenAduana.Value(gexAlmacenAduana.Columns("ULT_AÑO").Index)
        Me.txtUlt_mes_cerrado.Text = gexAlmacenAduana.Value(gexAlmacenAduana.Columns("ULT_MES").Index)
        
    End If
    
    gexAlmacenAduana.Columns("CODIGO").Width = 800
    gexAlmacenAduana.Columns("DESCRIPCION").Width = 3500
    gexAlmacenAduana.Columns("SERIE").Width = 3800
    gexAlmacenAduana.Columns("RETENCION").Width = 2000
    gexAlmacenAduana.Columns("ULT_AÑO").Width = 2500
    gexAlmacenAduana.Columns("ULT_MES").Width = 2500
    
End Sub

Private Sub MantFunc2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
  Dim ELIMINAR As Integer
  Dim ADICIONAR As Integer
    Dim vRow As Long
    Select Case ActionName
        Case "ADICIONAR"
         ADICIONAR = MsgBox("¡Usted no puede Insertar!!")
'            Stipo = "I"
'            Call LIMPIA_DATOS
'            Call HABILITA_DATOS
'            txtDescripcion.SetFocus
            HabilitaMant Me.MantFunc2, "DESHACER"
            
        Case "MODIFICAR"
            Stipo = "U"
            Call HABILITA_DATOS
            HabilitaMant Me.MantFunc2, "GRABAR/DESHACER"
        Case "ELIMINAR"
            ELIMINAR = MsgBox("¡Usted no puede Eliminar!!")
'            If ELIMINAR = vbYes Then
'                Stipo = "D"
'                Call SALVAR_DATOS
'                Call CARGA_GRID
'                Stipo = ""
'            End If
            HabilitaMant Me.MantFunc2, "DESHACER"
            
        Case "GRABAR"
            Call SALVAR_DATOS
            Call CARGA_GRID
            Call INHABILITA_DATOS
            HabilitaMant Me.MantFunc2, "MODIFICAR"
            Stipo = ""
        Case "DESHACER"
            Call LIMPIA_DATOS
            Call CARGA_DATOS
            Call INHABILITA_DATOS
            HabilitaMant Me.MantFunc2, "ADICIONAR/MODIFICAR/ELIMINAR"
            Stipo = ""
         Case "SALIR"
            Unload Me
      End Select
End Sub

Private Sub gexAlmacenAduana_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    Call CARGA_DATOS
End Sub



Private Sub txtCodigo_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    txtDescripcion.SetFocus
End If
End Sub


Private Sub txtContacto_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    txtUlt_mes_cerrado.SetFocus
End If
End Sub

Private Sub txtDescripcion_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    txtDireccion.SetFocus
End If
End Sub

Private Sub txtDireccion_KeyPress(KeyAscii As Integer)
If KeyAscii = vbKeyReturn Then
    txtRuc.SetFocus
End If

End Sub


Private Sub txtRuc_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
    txtContacto.SetFocus
End If
End Sub

