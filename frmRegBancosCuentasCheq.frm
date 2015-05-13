VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmRegBancosCuentasCheq 
   Caption         =   "Registro de Cuentas de  Bancos"
   ClientHeight    =   6570
   ClientLeft      =   1380
   ClientTop       =   1110
   ClientWidth     =   7455
   Icon            =   "frmRegBancosCuentasCheq.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   6570
   ScaleWidth      =   7455
   Begin VB.Frame frBanco 
      Height          =   855
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   7335
      Begin VB.TextBox txtBanco_Des 
         BackColor       =   &H80000014&
         Enabled         =   0   'False
         Height          =   285
         Left            =   960
         MaxLength       =   11
         TabIndex        =   0
         Top             =   315
         Width           =   1920
      End
      Begin VB.TextBox txtNro_Cuenta 
         BackColor       =   &H80000014&
         Enabled         =   0   'False
         Height          =   285
         Left            =   3840
         MaxLength       =   30
         TabIndex        =   1
         Top             =   315
         Width           =   1890
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   5880
         TabIndex        =   2
         Top             =   202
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
         Caption         =   "Banco :"
         Height          =   255
         Left            =   240
         TabIndex        =   7
         Top             =   330
         Width           =   615
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta :"
         Height          =   195
         Left            =   3120
         TabIndex        =   6
         Top             =   360
         Width           =   600
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   1680
      TabIndex        =   3
      Top             =   5880
      Width           =   4170
      _ExtentX        =   7355
      _ExtentY        =   1191
      Custom          =   $"frmRegBancosCuentasCheq.frx":030A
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
      Width           =   7335
      _ExtentX        =   12938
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
      Column(1)       =   "frmRegBancosCuentasCheq.frx":0439
      Column(2)       =   "frmRegBancosCuentasCheq.frx":0501
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmRegBancosCuentasCheq.frx":05A5
      FormatStyle(2)  =   "frmRegBancosCuentasCheq.frx":06DD
      FormatStyle(3)  =   "frmRegBancosCuentasCheq.frx":078D
      FormatStyle(4)  =   "frmRegBancosCuentasCheq.frx":0841
      FormatStyle(5)  =   "frmRegBancosCuentasCheq.frx":0919
      FormatStyle(6)  =   "frmRegBancosCuentasCheq.frx":09D1
      FormatStyle(7)  =   "frmRegBancosCuentasCheq.frx":0AB1
      FormatStyle(8)  =   "frmRegBancosCuentasCheq.frx":0B5D
      ImageCount      =   0
      PrinterProperties=   "frmRegBancosCuentasCheq.frx":0C0D
   End
End
Attribute VB_Name = "frmRegBancosCuentasCheq"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public strCod_Banco As String, strSec_Cuenta_Banco As String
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


sSQL = "Fi_Up_Man_Bancos_Cuentas_Chequeras 'V','" & strCod_Banco & "','" & strSec_Cuenta_Banco & "'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)

'GridEX1.Columns("Cod_Banco").Visible = False
GridEX1.ContinuousScroll = True

Exit Sub

dprDepurar:

errores Err.Number
  
End Sub

Private Sub Form_Unload(Cancel As Integer)
If Not oMDIParent Is Nothing Then oMDIParent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo HandlerError

    Dim Msg As Variant
    
    Select Case ActionName
      
    Case "ADICIONAR"
      
      With frmRegBancosCuentasCheqMant
        .StrOption = "I"
        .Caption = "Adiciona Chequera " & txtBanco_Des & " Cuenta " & txtNro_Cuenta
        .strBanco_Cod = strCod_Banco
        .strSec_Cuenta_Banco = strSec_Cuenta_Banco
        .strSec_Chequera = ""
        .Show 1
        If .strSec_Chequera <> "" Then
          Buscar
          Call GridEX1.Find(GridEX1.Columns("Sec_Chequera").Index, jgexEqual, .strSec_Chequera)
        End If
      End With
      
    Case "MODIFICAR"

      If GridEX1.RowCount = 0 Then Exit Sub

      With frmRegBancosCuentasCheqMant
        .StrOption = "U"
        .Caption = "Modifica Chequera " & txtBanco_Des & " Cuenta " & txtNro_Cuenta
        .strBanco_Cod = strCod_Banco
        .strSec_Cuenta_Banco = strSec_Cuenta_Banco
        .strSec_Chequera = GridEX1.Value(GridEX1.Columns("Sec_Chequera").Index)
        .chkDiferido = IIf(GridEX1.Value(GridEX1.Columns("Diferido").Index) = "S", 1, 0)
        .chkActivo = IIf(GridEX1.Value(GridEX1.Columns("Activo").Index) = "S", 1, 0)
        .TxtSerie = GridEX1.Value(GridEX1.Columns("Serie").Index)
        .TxtUlt_Numero = GridEX1.Value(GridEX1.Columns("Ult_Numero").Index)
        .Show 1
         Buscar
         Call GridEX1.Find(GridEX1.Columns("Sec_Chequera").Index, jgexEqual, .strSec_Chequera)
      End With
      
    Case "ELIMINAR"
        If GridEX1.RowCount = 0 Then Exit Sub
        If MsgBox("Esta Seguro de Eliminar esta Registro", vbYesNo, "IMPORTANTE") = vbYes Then
           ExecuteCommandSQL cCONNECT, "Fi_Up_Man_Bancos_Cuentas_Chequeras 'D','" & strCod_Banco & "','" & strSec_Cuenta_Banco & "','" & GridEX1.Value(GridEX1.Columns("Sec_Chequera").Index) & "'"
           Buscar
        End If
        
    Case "SALIR"
       Unload Me
    End Select
Exit Sub
Resume
HandlerError:
  errores Err.Number
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
  Buscar
End Sub

