VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmRegBancos 
   Caption         =   "Registro de Bancos"
   ClientHeight    =   6045
   ClientLeft      =   720
   ClientTop       =   495
   ClientWidth     =   7995
   Icon            =   "frmRegBancos.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   6045
   ScaleWidth      =   7995
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   1320
      TabIndex        =   1
      Top             =   5160
      Width           =   5205
      _ExtentX        =   9181
      _ExtentY        =   1191
      Custom          =   $"frmRegBancos.frx":030A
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
      Left            =   60
      TabIndex        =   0
      Top             =   240
      Width           =   7800
      _ExtentX        =   13758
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
      Column(1)       =   "frmRegBancos.frx":048C
      Column(2)       =   "frmRegBancos.frx":0554
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmRegBancos.frx":05F8
      FormatStyle(2)  =   "frmRegBancos.frx":0730
      FormatStyle(3)  =   "frmRegBancos.frx":07E0
      FormatStyle(4)  =   "frmRegBancos.frx":0894
      FormatStyle(5)  =   "frmRegBancos.frx":096C
      FormatStyle(6)  =   "frmRegBancos.frx":0A24
      FormatStyle(7)  =   "frmRegBancos.frx":0B04
      FormatStyle(8)  =   "frmRegBancos.frx":0BB0
      ImageCount      =   0
      PrinterProperties=   "frmRegBancos.frx":0C60
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   6435
      Top             =   9105
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmRegBancos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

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


sSQL = "Fi_Up_Man_TG_Banco 'V'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)

GridEX1.Columns("Cod_Banco").Width = 975
GridEX1.Columns("Nom_Banco").Width = 4050
GridEX1.Columns("Contacto").Width = 2370
GridEX1.Columns("Abreviatura").Width = 1100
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
      With frmRegBancosMant
        .StrOption = "I"
        .Caption = "Adiciona Banco "
        .Show 1
        If .strBanco_Cod <> "" Then
          Buscar
          Call GridEX1.Find(GridEX1.Columns("Cod_Banco").Index, jgexEqual, .strBanco_Cod)
        End If
      End With
      
    Case "MODIFICAR"

      If GridEX1.RowCount = 0 Then Exit Sub

      With frmRegBancosMant
        .StrOption = "U"
        .Caption = "Modifica Banco "
        .txtBanco_Cod.Enabled = False
        .txtBanco_Cod = GridEX1.Value(GridEX1.Columns("Cod_Banco").Index)
        .txtBanco_Des = GridEX1.Value(GridEX1.Columns("Nom_Banco").Index)
        .txtContacto = GridEX1.Value(GridEX1.Columns("Contacto").Index)
        .txtAbreviatura = GridEX1.Value(GridEX1.Columns("Abreviatura").Index)
        .Show 1
         Buscar
         Call GridEX1.Find(GridEX1.Columns("Cod_Banco").Index, jgexEqual, .strBanco_Cod)
      End With
      
    Case "VERCUENTAS"
      If GridEX1.RowCount = 0 Then Exit Sub
      Load frmRegBancosCuentas
      With frmRegBancosCuentas
        .txtBanco_Cod = GridEX1.Value(GridEX1.Columns("Cod_Banco").Index)
        .txtBanco_Des = GridEX1.Value(GridEX1.Columns("Nom_Banco").Index)
        .strCod_Banco = GridEX1.Value(GridEX1.Columns("Cod_Banco").Index)
        .Buscar
        .Show 1
        Buscar
        Call GridEX1.Find(GridEX1.Columns("Cod_Banco").Index, jgexEqual, .strCod_Banco)
      End With
      
    Case "ELIMINAR"
        If GridEX1.RowCount = 0 Then Exit Sub
        If MsgBox("Esta Seguro de Eliminar esta Registro", vbYesNo, "IMPORTANTE") = vbYes Then
           ExecuteCommandSQL cCONNECT, "Fi_Up_Man_TG_Banco 'D','" & GridEX1.Value(GridEX1.Columns("Cod_Banco").Index) & "'"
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


