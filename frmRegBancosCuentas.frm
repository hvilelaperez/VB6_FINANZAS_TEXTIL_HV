VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmRegBancosCuentas 
   Caption         =   "Registro de Cuentas de  Bancos"
   ClientHeight    =   6630
   ClientLeft      =   630
   ClientTop       =   1260
   ClientWidth     =   9420
   Icon            =   "frmRegBancosCuentas.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   6630
   ScaleWidth      =   9420
   Begin VB.Frame frBanco 
      Height          =   855
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   9375
      Begin VB.TextBox txtBanco_Cod 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   960
         MaxLength       =   11
         TabIndex        =   0
         Top             =   315
         Width           =   480
      End
      Begin VB.TextBox txtBanco_Des 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2400
         MaxLength       =   30
         TabIndex        =   1
         Top             =   315
         Width           =   5490
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   8040
         TabIndex        =   2
         Top             =   195
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   900
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label4 
         Caption         =   "Codigo:"
         Height          =   255
         Left            =   240
         TabIndex        =   7
         Top             =   330
         Width           =   735
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Nombre :"
         Height          =   195
         Left            =   1680
         TabIndex        =   6
         Top             =   360
         Width           =   645
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   2280
      TabIndex        =   3
      Top             =   5880
      Width           =   5205
      _ExtentX        =   9181
      _ExtentY        =   1191
      Custom          =   $"frmRegBancosCuentas.frx":030A
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   650
      ControlSeparator=   40
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4740
      Left            =   0
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   960
      Width           =   9375
      _ExtentX        =   16536
      _ExtentY        =   8361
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
      Column(1)       =   "frmRegBancosCuentas.frx":0495
      Column(2)       =   "frmRegBancosCuentas.frx":055D
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmRegBancosCuentas.frx":0601
      FormatStyle(2)  =   "frmRegBancosCuentas.frx":0739
      FormatStyle(3)  =   "frmRegBancosCuentas.frx":07E9
      FormatStyle(4)  =   "frmRegBancosCuentas.frx":089D
      FormatStyle(5)  =   "frmRegBancosCuentas.frx":0975
      FormatStyle(6)  =   "frmRegBancosCuentas.frx":0A2D
      FormatStyle(7)  =   "frmRegBancosCuentas.frx":0B0D
      FormatStyle(8)  =   "frmRegBancosCuentas.frx":0BB9
      ImageCount      =   0
      PrinterProperties=   "frmRegBancosCuentas.frx":0C69
   End
End
Attribute VB_Name = "frmRegBancosCuentas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public strCod_Banco As String
Public codigo As String, Descripcion As String

Private Sub Form_Load()

'  FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name) & "/SALIR/BUSCAR"

  iLanguage = CInt(GetSetting("Visuales", "Settings", "Language", "1"))
  
  Buscar

End Sub

Sub Buscar()

On Error GoTo dprDepurar

Dim sSQL As String
Dim oGroup As GridEX20.JSGroup
Dim oFormat As JSFormatStyle


sSQL = "Fi_Up_Man_Tg_Bancos_Cuentas 'V','" & txtBanco_Cod & "'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)

GridEX1.Columns("Cod_Banco").Visible = False
GridEX1.Columns("Sec_Cuenta_Banco").Visible = False
GridEX1.Columns("cod_ctacont").Visible = False
GridEX1.Columns("Des_CuentaCont").Visible = False
GridEX1.Columns("Nom_Banco").Width = 3090
GridEX1.Columns("Nro_Cuenta").Width = 2730
GridEX1.Columns("Cuenta_Interbancaria").Width = 2175
GridEX1.Columns("Cod_Moneda").Width = 1095
GridEX1.ContinuousScroll = True

Exit Sub

dprDepurar:

errores err.Number
  
End Sub

Private Sub Form_Unload(Cancel As Integer)
If Not oMDIParent Is Nothing Then oMDIParent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo HandlerError

    Dim Msg As Variant
    
    Select Case ActionName
      
    Case "ADICIONAR"
      
      txtBanco_Des = DevuelveCampo("Select Nom_Banco From Tg_Banco Where Cod_Banco ='" & txtBanco_Cod & "'", cCONNECT)
      If txtBanco_Des = "" Then
        MsgBox "Tiene que selccionar un banco", vbInformation, "AVISO"
        Exit Sub
      End If
      
      With frmRegBancosCuentasMant
        .StrOption = "I"
        .Caption = "Adiciona Cuenta Banco "
        .strBanco_Cod = txtBanco_Cod
        .txtBanco = txtBanco_Des
        .strSec_Cuenta_Banco = ""
        .Show 1
        If .strSec_Cuenta_Banco <> "" Then
          Buscar
          Call GridEX1.Find(GridEX1.Columns("Sec_Cuenta_Banco").Index, jgexEqual, .strSec_Cuenta_Banco)
        End If
      End With
      
    Case "MODIFICAR"

      If GridEX1.RowCount = 0 Then Exit Sub

      With frmRegBancosCuentasMant
        .StrOption = "U"
        .Caption = "Modifica Banco "
        .strBanco_Cod = GridEX1.Value(GridEX1.Columns("Cod_Banco").Index)
        .strSec_Cuenta_Banco = GridEX1.Value(GridEX1.Columns("Sec_Cuenta_Banco").Index)
        .txtNro_Cuenta = GridEX1.Value(GridEX1.Columns("Nro_Cuenta").Index)
        .txtCuenta_Interbancaria = GridEX1.Value(GridEX1.Columns("Cuenta_Interbancaria").Index)
        .txtCod_Moneda = GridEX1.Value(GridEX1.Columns("cod_Moneda").Index)
        .txtBanco = GridEX1.Value(GridEX1.Columns("Nom_Banco").Index)
        .txtCuentaCont_Cod = Trim(GridEX1.Value(GridEX1.Columns("cod_ctacont").Index))
        .txtCuentaCont_Des = Trim(GridEX1.Value(GridEX1.Columns("Des_CuentaCont").Index))
        .Show 1
         Buscar
         Call GridEX1.Find(GridEX1.Columns("Sec_Cuenta_Banco").Index, jgexEqual, .strSec_Cuenta_Banco)
      End With
      
    Case "DETALLECHEQUERA"
      If GridEX1.RowCount = 0 Then Exit Sub
      Load frmRegBancosCuentasCheq
      With frmRegBancosCuentasCheq
        .txtBanco_Des = GridEX1.Value(GridEX1.Columns("Nom_Banco").Index)
        .txtNro_Cuenta = GridEX1.Value(GridEX1.Columns("Nro_Cuenta").Index)
        .strCod_Banco = GridEX1.Value(GridEX1.Columns("Cod_Banco").Index)
        .strSec_Cuenta_Banco = GridEX1.Value(GridEX1.Columns("Sec_Cuenta_Banco").Index)
        .Buscar
        .Show 1
        Buscar
        Call GridEX1.Find(GridEX1.Columns("Sec_Cuenta_Banco").Index, jgexEqual, .strSec_Cuenta_Banco)
      End With
    Case "ELIMINAR"
        If GridEX1.RowCount = 0 Then Exit Sub
        If MsgBox("Esta Seguro de Eliminar esta Registro", vbYesNo, "IMPORTANTE") = vbYes Then
           ExecuteCommandSQL cCONNECT, "Fi_Up_Man_Tg_Bancos_Cuentas 'D','" & GridEX1.Value(GridEX1.Columns("Cod_Banco").Index) & "','" & GridEX1.Value(GridEX1.Columns("Sec_Cuenta_Banco").Index) & "'"
           Buscar
        End If
        
    Case "SALIR"
       Unload Me
    End Select
Exit Sub
Resume
HandlerError:
  errores err.Number
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
  Buscar
End Sub

Private Sub txtBanco_Cod_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cod_Banco", "Nom_Banco", " TG_Banco Where Flg_Operativo = '*' and ", txtBanco_Cod, txtBanco_Des, 1, Me)
End Sub

Private Sub txtBanco_Des_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cod_Banco", "Nom_Banco", " TG_Banco Where Flg_Operativo = '*' and ", txtBanco_Cod, txtBanco_Des, 2, Me)
End Sub
