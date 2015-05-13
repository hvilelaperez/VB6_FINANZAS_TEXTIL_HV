VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmShowFI_Conceptos 
   Caption         =   "Conceptos de Finanzas"
   ClientHeight    =   8130
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11580
   LinkTopic       =   "Form1"
   ScaleHeight     =   8130
   ScaleWidth      =   11580
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FraBuscar 
      Caption         =   "Argumentos de Busqueda"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1065
      Left            =   45
      TabIndex        =   7
      Top             =   15
      Width           =   11475
      Begin VB.OptionButton optCuenta 
         Caption         =   "Cta.Contable"
         Height          =   300
         Left            =   75
         TabIndex        =   10
         Top             =   615
         Value           =   -1  'True
         Width           =   1215
      End
      Begin VB.OptionButton optConcepto 
         Caption         =   "Concepto"
         Height          =   300
         Left            =   75
         TabIndex        =   9
         Top             =   240
         Width           =   1005
      End
      Begin VB.TextBox txtDes_Concepto 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2175
         MaxLength       =   30
         TabIndex        =   3
         Top             =   285
         Width           =   6615
      End
      Begin VB.TextBox txtCod_Concepto 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1335
         MaxLength       =   11
         TabIndex        =   2
         Top             =   285
         Width           =   720
      End
      Begin VB.TextBox txtDes_CtaCont 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2625
         MaxLength       =   30
         TabIndex        =   1
         Top             =   615
         Width           =   6165
      End
      Begin VB.TextBox txtCod_CtaCont 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1320
         MaxLength       =   11
         TabIndex        =   0
         Top             =   615
         Width           =   1170
      End
      Begin VB.Frame Frame1 
         BorderStyle     =   0  'None
         Height          =   615
         Left            =   255
         TabIndex        =   8
         Top             =   1260
         Width           =   5760
      End
      Begin FunctionsButtons.FunctButt FunctBuscar 
         Height          =   510
         Left            =   10050
         TabIndex        =   4
         Top             =   300
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   900
         Custom          =   "0~0~BUSCAR~True~True~&Buscar~0~0~1~~0~False~False~&Buscar~"
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6030
      Left            =   45
      TabIndex        =   5
      Top             =   1125
      Width           =   11445
      _ExtentX        =   20188
      _ExtentY        =   10636
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      HoldSortSettings=   -1  'True
      DefaultGroupMode=   1
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmShowFI_Conceptos.frx":0000
      Column(2)       =   "frmShowFI_Conceptos.frx":00C8
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmShowFI_Conceptos.frx":016C
      FormatStyle(2)  =   "frmShowFI_Conceptos.frx":02A4
      FormatStyle(3)  =   "frmShowFI_Conceptos.frx":0354
      FormatStyle(4)  =   "frmShowFI_Conceptos.frx":0408
      FormatStyle(5)  =   "frmShowFI_Conceptos.frx":04E0
      FormatStyle(6)  =   "frmShowFI_Conceptos.frx":0598
      FormatStyle(7)  =   "frmShowFI_Conceptos.frx":0678
      FormatStyle(8)  =   "frmShowFI_Conceptos.frx":0724
      ImageCount      =   0
      PrinterProperties=   "frmShowFI_Conceptos.frx":07D4
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   3195
      TabIndex        =   6
      Top             =   7275
      Width           =   5205
      _ExtentX        =   9181
      _ExtentY        =   1191
      Custom          =   $"frmShowFI_Conceptos.frx":09AC
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   650
      ControlSeparator=   40
   End
End
Attribute VB_Name = "frmShowFI_Conceptos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Public oParent As Object
Dim sOpcion As String

Sub Buscar()

On Error GoTo dprDepurar

Dim sSql As String
Dim sTipo_Fecha As String
Dim scod_concepto As String
If GridEX1.RowCount > 0 Then
    scod_concepto = GridEX1.Value(GridEX1.Columns("COD_CONCEPTO_FINANZAS").Index)
End If

sSql = "Fi_Muestra_Conceptos'" & sOpcion & "','" & txtCod_Concepto & "','" & txtCod_CtaCont & "'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSql, cCONNECT)

GridEX1.Columns("COD_CONCEPTO_FINANZAS").Width = 800
GridEX1.Columns("COD_CONCEPTO_FINANZAS").Caption = "Concepto"
GridEX1.Columns("DES_CONCEPTO_FINANZAS").Width = 3500
GridEX1.Columns("DES_CONCEPTO_FINANZAS").Caption = "Descripción Concepto"
GridEX1.Columns("DES_CUENTA").Caption = "Descripción Cuenta Contable "
GridEX1.Columns("DES_CUENTA").Width = 3000

GridEX1.ContinuousScroll = True

Call GridEX1.Find(GridEX1.Columns("COD_CONCEPTO_FINANZAS").Index, jgexEqual, scod_concepto)


Exit Sub

dprDepurar:

errores err.Number
  
End Sub

Private Sub Form_Load()
    sOpcion = "2"
  FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name) & "/SALIR"
    
End Sub

Private Sub Form_Unload(Cancel As Integer)
If Not oMDIParent Is Nothing Then oMDIParent.DropWindowList Me.Tag
End Sub


Private Sub FunctBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Buscar
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ADICIONAR"
            Load frmFI_Conceptos
            frmFI_Conceptos.sAccion = "I"
            If txtCod_CtaCont.Text <> "" Then
                frmFI_Conceptos.txtCod_CtaCont = txtCod_CtaCont.Text
                frmFI_Conceptos.txtDes_CtaCont = txtDes_CtaCont.Text
                frmFI_Conceptos.txtDes_Concepto = txtDes_CtaCont.Text
            End If
            Set frmFI_Conceptos.oParent = Me
            frmFI_Conceptos.Show vbModal
            Set frmFI_Conceptos = Nothing
            
        Case "MODIFICAR"
            If GridEX1.RowCount = 0 Then Exit Sub
            Load frmFI_Conceptos
            frmFI_Conceptos.sAccion = "U"
            Set frmFI_Conceptos.oParent = Me
            CargarDatos
            frmFI_Conceptos.Show vbModal
            Set frmFI_Conceptos = Nothing
            
        Case "ELIMINAR"
            If GridEX1.RowCount = 0 Then Exit Sub
            Load frmFI_Conceptos
            frmFI_Conceptos.sAccion = "D"
            Set frmFI_Conceptos.oParent = Me
            CargarDatos
            DeshabilitarDatos
            frmFI_Conceptos.Show vbModal
            Set frmFI_Conceptos = Nothing
            
        Case "IMPRIMIR"
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub optConcepto_Click()
    sOpcion = "1"
End Sub

Private Sub optCuenta_Click()
    sOpcion = "2"
End Sub

Private Sub txtCod_Concepto_Change()
    optConcepto.Value = True
End Sub

Private Sub txtCod_Concepto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Busca_Opcion("Cod_Concepto_Finanzas", "Des_Concepto_Finanzas", "Fi_Conceptos where ", txtCod_Concepto, txtDes_Concepto, 1, Me)
        FunctBuscar.SetFocus
    End If
End Sub

Private Sub txtCod_CtaCont_Change()
    optCuenta.Value = True
End Sub

Private Sub txtCod_CtaCont_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        Call Busca_Opcion("Cuenta", "Descripcion ", "CN_PLAN  where ", txtCod_CtaCont, txtDes_CtaCont, 1, Me)
        FunctBuscar.SetFocus
    End If
End Sub

Private Sub txtDes_Concepto_Change()
    optConcepto.Value = True
End Sub

Private Sub txtDes_Concepto_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    Call Busca_Opcion("Cod_Concepto_Finanzas", "Des_Concepto_Finanzas", "Fi_Conceptos where ", txtCod_Concepto, txtDes_Concepto, 2, Me)
    FunctBuscar.SetFocus
  End If
End Sub

Private Sub txtDes_CtaCont_Change()
    optCuenta.Value = True
End Sub

Private Sub CargarDatos()
frmFI_Conceptos.txtCod_Concepto.Text = GridEX1.Value(GridEX1.Columns("COD_CONCEPTO_FINANZAS").Index)
frmFI_Conceptos.txtDes_Concepto.Text = GridEX1.Value(GridEX1.Columns("DES_CONCEPTO_FINANZAS").Index)
frmFI_Conceptos.txtCod_CtaCont.Text = GridEX1.Value(GridEX1.Columns("COD_CTACONT").Index)
frmFI_Conceptos.txtDes_CtaCont.Text = GridEX1.Value(GridEX1.Columns("DES_CUENTA").Index)
If GridEX1.Value(GridEX1.Columns("flg_debe_haber").Index) = "D" Then
    frmFI_Conceptos.optDebe.Value = True
Else
    frmFI_Conceptos.optHaber.Value = True
End If
End Sub

Private Sub DeshabilitarDatos()
frmFI_Conceptos.txtCod_Concepto.Enabled = False
frmFI_Conceptos.txtDes_Concepto.Enabled = False
frmFI_Conceptos.txtCod_CtaCont.Enabled = False
frmFI_Conceptos.txtDes_CtaCont.Enabled = False
frmFI_Conceptos.optDebe.Enabled = False

End Sub

Private Sub txtDes_CtaCont_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    Call Busca_Opcion("Cuenta", "Descripcion ", "CN_PLAN  where ", txtCod_CtaCont, txtDes_CtaCont, 1, Me)
    FunctBuscar.SetFocus
  End If
End Sub
