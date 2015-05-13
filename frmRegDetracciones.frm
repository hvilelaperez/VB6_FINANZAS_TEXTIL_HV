VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmRegDetracciones 
   Caption         =   "Registro Detracciones"
   ClientHeight    =   6675
   ClientLeft      =   945
   ClientTop       =   1185
   ClientWidth     =   10725
   Icon            =   "frmRegDetracciones.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   6675
   ScaleWidth      =   10725
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   3240
      TabIndex        =   1
      Top             =   5880
      Width           =   4170
      _ExtentX        =   7355
      _ExtentY        =   1191
      Custom          =   $"frmRegDetracciones.frx":000C
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   650
      ControlSeparator=   40
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5700
      Left            =   60
      TabIndex        =   0
      Top             =   120
      Width           =   10560
      _ExtentX        =   18627
      _ExtentY        =   10054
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
      Column(1)       =   "frmRegDetracciones.frx":013B
      Column(2)       =   "frmRegDetracciones.frx":0203
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmRegDetracciones.frx":02A7
      FormatStyle(2)  =   "frmRegDetracciones.frx":03DF
      FormatStyle(3)  =   "frmRegDetracciones.frx":048F
      FormatStyle(4)  =   "frmRegDetracciones.frx":0543
      FormatStyle(5)  =   "frmRegDetracciones.frx":061B
      FormatStyle(6)  =   "frmRegDetracciones.frx":06D3
      FormatStyle(7)  =   "frmRegDetracciones.frx":07B3
      FormatStyle(8)  =   "frmRegDetracciones.frx":085F
      ImageCount      =   0
      PrinterProperties=   "frmRegDetracciones.frx":090F
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   6435
      Top             =   9105
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmRegDetracciones"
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


sSQL = "Cn_Up_Man_TipoRetencion  'V'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)

GridEX1.Columns("Tipo_Retencion").Visible = False
GridEX1.Columns("Cod_Retencion").Width = 615
GridEX1.Columns("Cod_Retencion").Caption = "Codigo"
GridEX1.Columns("Des_Retencion").Width = 4695
GridEX1.Columns("Des_Retencion").Caption = "Descripcion"
GridEX1.Columns("Porcentaje").Width = 900
GridEX1.Columns("Anexo").Width = 585
GridEX1.Columns("Numeral").Width = 750
GridEX1.Columns("Flg_Seleccionable").Width = 330
GridEX1.Columns("Flg_Seleccionable").Caption = "Sel"
GridEX1.Columns("Cod_PDB").Width = 840
GridEX1.Columns("Flg_Transporte_Bienes").Width = 700
GridEX1.Columns("Flg_Transporte_Bienes").Caption = "Trans.Bienes"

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
      With frmRegDetraccionesMant
        .StrOption = "I"
        .Caption = "Adiciona Tipo de Documentos "
        .strTipo_Retencion = ""
        .Show 1
        If .strTipo_Retencion <> "" Then
          Buscar
          Call GridEX1.Find(GridEX1.Columns("Tipo_Retencion").Index, jgexEqual, .strTipo_Retencion)
        End If
      End With
      
    Case "MODIFICAR"

      If GridEX1.RowCount = 0 Then Exit Sub

      With frmRegDetraccionesMant
        .StrOption = "U"
        .Caption = "Actualiza Detracciones "
        .strTipo_Retencion = RTrim(GridEX1.Value(GridEX1.Columns("Tipo_Retencion").Index))
        .txtCod_Doc = RTrim(GridEX1.Value(GridEX1.Columns("Cod_Retencion").Index))
        .txtDescripcion = RTrim(GridEX1.Value(GridEX1.Columns("Des_Retencion").Index))
        .txtPorcentaje = Trim(GridEX1.Value(GridEX1.Columns("Porcentaje").Index))
        .txtAnexo = RTrim(Trim(GridEX1.Value(GridEX1.Columns("Anexo").Index)))
        .txtNumeral = RTrim(Trim(GridEX1.Value(GridEX1.Columns("Numeral").Index)))
        .chkSeleccionable = IIf(GridEX1.Value(GridEX1.Columns("Flg_Seleccionable").Index) = "S", 1, 0)
        .txtCod_PDB = RTrim(Trim(GridEX1.Value(GridEX1.Columns("Cod_PDB").Index)))
        .txtGlosa = RTrim(Trim(GridEX1.Value(GridEX1.Columns("Glosa").Index)))
        .Option1 = IIf(GridEX1.Value(GridEX1.Columns("Flg_Transporte_Bienes").Index) = "S", 1, 0)
        
        .Show 1
         Buscar
         Call GridEX1.Find(GridEX1.Columns("Tipo_Retencion").Index, jgexEqual, .strTipo_Retencion)
      End With
      
    Case "ELIMINAR"
        If GridEX1.RowCount = 0 Then Exit Sub
        If MsgBox("Esta Seguro de Eliminar esta Registro", vbYesNo, "IMPORTANTE") = vbYes Then
           ExecuteCommandSQL cCONNECT, "Cn_Up_Man_TipoRetencion 'D','" & GridEX1.Value(GridEX1.Columns("Tipo_Retencion").Index) & "'"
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


