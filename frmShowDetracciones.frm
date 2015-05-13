VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form frmShowDetracciones 
   Caption         =   "Detracciones"
   ClientHeight    =   9255
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   13050
   LinkTopic       =   "Form1"
   ScaleHeight     =   9255
   ScaleWidth      =   13050
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraDeposito 
      Caption         =   "Datos del Depósito"
      Height          =   1935
      Left            =   4200
      TabIndex        =   20
      Top             =   4320
      Visible         =   0   'False
      Width           =   4215
      Begin MSComCtl2.DTPicker dtpDeposito 
         Height          =   255
         Left            =   2040
         TabIndex        =   24
         Top             =   840
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   450
         _Version        =   393216
         Format          =   133627905
         CurrentDate     =   39078
      End
      Begin VB.TextBox txtNumConst 
         Height          =   285
         Left            =   2040
         TabIndex        =   23
         Top             =   360
         Width           =   1815
      End
      Begin VB.CommandButton Command2 
         Caption         =   "Cancelar"
         Height          =   375
         Left            =   2280
         TabIndex        =   26
         Top             =   1320
         Width           =   1575
      End
      Begin VB.CommandButton Command1 
         Caption         =   "Aceptar"
         Height          =   375
         Left            =   600
         TabIndex        =   25
         Top             =   1320
         Width           =   1455
      End
      Begin VB.Label Label5 
         Caption         =   "Fecha  de Depósito"
         Height          =   255
         Left            =   240
         TabIndex        =   22
         Top             =   840
         Width           =   1575
      End
      Begin VB.Label Label4 
         Caption         =   "Num de Constancia"
         Height          =   255
         Left            =   240
         TabIndex        =   21
         Top             =   360
         Width           =   1695
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   705
      Left            =   3398
      TabIndex        =   15
      Top             =   8520
      Width           =   6255
      _ExtentX        =   11033
      _ExtentY        =   1244
      Custom          =   $"frmShowDetracciones.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   680
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Caption         =   "Argumentos de Búsqueda"
      Height          =   1920
      Left            =   45
      TabIndex        =   0
      Top             =   60
      Width           =   12810
      Begin VB.CheckBox chkSoloPendientesDeposito 
         Caption         =   "Pendientes"
         Height          =   240
         Left            =   7725
         TabIndex        =   30
         Top             =   285
         Width           =   1545
      End
      Begin VB.TextBox txtNum_Paquete 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   5580
         TabIndex        =   29
         Top             =   240
         Width           =   720
      End
      Begin VB.OptionButton Option5 
         Caption         =   "Por Paquete de Deposito"
         Height          =   345
         Left            =   4215
         TabIndex        =   28
         Top             =   255
         Width           =   1230
      End
      Begin VB.OptionButton Option4 
         Caption         =   "Autorizaciones Pendientes de Generar Paquete"
         Height          =   270
         Left            =   105
         TabIndex        =   27
         Top             =   1515
         Value           =   -1  'True
         Width           =   4275
      End
      Begin VB.TextBox txtNum_Ruc 
         Height          =   285
         Left            =   1400
         TabIndex        =   8
         Top             =   1080
         Width           =   1380
      End
      Begin VB.TextBox txtDes_Anexo 
         Height          =   285
         Left            =   2800
         TabIndex        =   9
         Top             =   1080
         Width           =   4245
      End
      Begin VB.TextBox txtCod_Anxo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   8085
         MaxLength       =   4
         TabIndex        =   11
         Top             =   1095
         Width           =   750
      End
      Begin VB.TextBox txtCod_TipAnex 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   7710
         MaxLength       =   1
         TabIndex        =   10
         Top             =   1095
         Width           =   315
      End
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   300
         Left            =   9600
         TabIndex        =   12
         Top             =   1080
         Width           =   1320
         _ExtentX        =   2328
         _ExtentY        =   529
         _Version        =   393216
         Format          =   133693441
         CurrentDate     =   39077
      End
      Begin VB.CommandButton cmdBuscar 
         Caption         =   "Buscar"
         Height          =   435
         Left            =   10200
         TabIndex        =   14
         Top             =   240
         Width           =   1335
      End
      Begin VB.TextBox txtMes 
         Height          =   285
         Left            =   2145
         TabIndex        =   6
         Top             =   630
         Width           =   390
      End
      Begin VB.TextBox txtAnio 
         Height          =   285
         Left            =   1410
         TabIndex        =   5
         Top             =   630
         Width           =   675
      End
      Begin VB.OptionButton Option3 
         Caption         =   "Por Proveedor"
         Height          =   390
         Left            =   105
         TabIndex        =   7
         Top             =   1035
         Width           =   1230
      End
      Begin VB.OptionButton Option2 
         Caption         =   "Por Año/Mes Registro"
         Height          =   360
         Left            =   90
         TabIndex        =   4
         Top             =   585
         Width           =   1335
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Por Estado"
         Height          =   270
         Left            =   90
         TabIndex        =   1
         Top             =   270
         Width           =   1230
      End
      Begin VB.TextBox txtDes_Status 
         Height          =   285
         Left            =   1845
         TabIndex        =   3
         Top             =   255
         Width           =   1680
      End
      Begin VB.TextBox txtFlg_Status 
         Height          =   285
         Left            =   1410
         TabIndex        =   2
         Top             =   255
         Width           =   390
      End
      Begin MSComCtl2.DTPicker DTPicker2 
         Height          =   300
         Left            =   11400
         TabIndex        =   13
         Top             =   1080
         Width           =   1320
         _ExtentX        =   2328
         _ExtentY        =   529
         _Version        =   393216
         Format          =   115343361
         CurrentDate     =   39077
      End
      Begin VB.Label Label3 
         Caption         =   "Anexo"
         Height          =   255
         Left            =   7200
         TabIndex        =   19
         Top             =   1080
         Width           =   495
      End
      Begin VB.Label Label2 
         Caption         =   "Hasta"
         Height          =   195
         Left            =   10920
         TabIndex        =   17
         Top             =   1080
         Width           =   540
      End
      Begin VB.Label Label1 
         Caption         =   "Desde"
         Height          =   195
         Left            =   9000
         TabIndex        =   16
         Top             =   1080
         Width           =   540
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6180
      Left            =   30
      TabIndex        =   18
      TabStop         =   0   'False
      Top             =   2160
      Width           =   12825
      _ExtentX        =   22622
      _ExtentY        =   10901
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      HoldSortSettings=   -1  'True
      DefaultGroupMode=   1
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      RowHeaders      =   -1  'True
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmShowDetracciones.frx":01E5
      Column(2)       =   "frmShowDetracciones.frx":02AD
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmShowDetracciones.frx":0351
      FormatStyle(2)  =   "frmShowDetracciones.frx":0489
      FormatStyle(3)  =   "frmShowDetracciones.frx":0539
      FormatStyle(4)  =   "frmShowDetracciones.frx":05ED
      FormatStyle(5)  =   "frmShowDetracciones.frx":06C5
      FormatStyle(6)  =   "frmShowDetracciones.frx":077D
      FormatStyle(7)  =   "frmShowDetracciones.frx":085D
      FormatStyle(8)  =   "frmShowDetracciones.frx":0909
      ImageCount      =   0
      PrinterProperties=   "frmShowDetracciones.frx":09B9
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   240
      Top             =   8640
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmShowDetracciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo As String
Public DESCRIPCION As String
Dim Opcion As String
Dim desopcion As String
Dim sSQL As String
Dim Accion As String
Dim MRS As ADODB.Recordset

Public Sub Buscar()
On Error GoTo dprDepurar
Dim iNum_Transaccion As Long
Dim oGroup As GridEX20.JSGroup
Dim colTemp As JSColumn

If Option5.Value = True Then
    If chkSoloPendientesDeposito.Value = "1" Then
        Opcion = "6"
    Else
        Opcion = "5"
    End If
End If

sSQL = "exec CN_Muestra_Detracciones  '" & Opcion & "', '" & txtFlg_Status.Text & "','" & txtAnio.Text & "','" & txtMes.Text & "','" & txtCod_TipAnex.Text & "','" & txtCod_Anxo.Text & "','" & DTPicker1.Value & "','" & DTPicker2.Value & "','" & txtNum_Paquete.Text & "'"

GridEX1.DefaultGroupMode = jgexDGMExpanded

Set MRS = CargarRecordSetDesconectado(sSQL, cCONNECT)

Set GridEX1.ADORecordset = MRS ' CargarRecordSetDesconectado(sSQL, cCONNECT)

Set oGroup = GridEX1.Groups.Add(GridEX1.Columns("DES_ANEXO").Index, jgexSortAscending)


GridEX1.Columns("PERIODO").Width = 700
GridEX1.Columns("NUM_REGISTRO").Width = 900
GridEX1.Columns("FEC_EMIDOC").Width = 1250
GridEX1.Columns("DOCUMENTO").Width = 1500
GridEX1.Columns("NUM_RUC").Width = 1250
GridEX1.Columns("DES_ANEXO").Width = 1900
GridEX1.Columns("SEL").Width = 900
GridEX1.Columns("COD_PDB").Width = 900
GridEX1.Columns("DES_RETENCION").Width = 2000
GridEX1.Columns("PORCENTAJE").Width = 1200
GridEX1.Columns("IMP_DETRACCION_MON_ORIGEN").Width = 1200
GridEX1.Columns("TIPO_CAMBIO").Width = 1200
GridEX1.Columns("IMP_DETRACCION_SOLES").Width = 1200
GridEX1.Columns("Num_Constancia_Deposito").Width = 1200
GridEX1.Columns("IMP_MON_ORIGEN").Width = 1200
GridEX1.Columns("PORCENTAJE").Width = 500
GridEX1.Columns("COD_PDB").Visible = False



GridEX1.Columns("Fec_Emision_Constancia").Width = 1200
GridEX1.Columns("Imp_Constancia_Deposito").Width = 1200
GridEX1.Columns("Flg_Status_Pago_Detraccion").Width = 1200
GridEX1.Columns("Des_Status_Pago_Detraccion").Width = 1200
GridEX1.Columns("Fec_Cancelacion_Detraccion").Width = 1200
GridEX1.Columns("Cod_Usuario_Deposito_Detraccion").Width = 1200
GridEX1.Columns("Fec_Real_Deposito_Detraccion").Width = 1200
GridEX1.Columns("Num_Corre").Width = 1200
 GridEX1.Columns("COD_RETENCION").Width = 500


GridEX1.Columns("PERIODO").Caption = "PERIODO"
GridEX1.Columns("NUM_REGISTRO").Caption = "NUM REGISTRO"
GridEX1.Columns("FEC_EMIDOC").Caption = "FEC EMI DOC"
GridEX1.Columns("DOCUMENTO").Caption = "DOCUMENTO"
GridEX1.Columns("NUM_RUC").Caption = "NUM RUC"
GridEX1.Columns("DES_ANEXO").Caption = "DES ANEXO"
GridEX1.Columns("IMP_MON_ORIGEN").Caption = "IMP MON ORIGEN"
GridEX1.Columns("COD_RETENCION").Caption = "COD RETENCION"
GridEX1.Columns("DES_RETENCION").Caption = "DES RETENCION"
GridEX1.Columns("COD_PDB").Caption = "COD PDB"
GridEX1.Columns("PORCENTAJE").Caption = "PORCENTAJE"
GridEX1.Columns("IMP_DETRACCION_MON_ORIGEN").Caption = "IMP DETRACCION MON ORIGEN"
GridEX1.Columns("TIPO_CAMBIO").Caption = "TIPO CAMBIO"
GridEX1.Columns("IMP_DETRACCION_SOLES").Caption = "IMP DETRACCION SOLES"
GridEX1.Columns("Num_Constancia_Deposito").Caption = "Num Constancia Deposito"


GridEX1.Columns("Fec_Emision_Constancia").Caption = "Fec Emision Constancia"
GridEX1.Columns("Imp_Constancia_Deposito").Caption = "Imp Constancia Deposito"
GridEX1.Columns("Flg_Status_Pago_Detraccion").Caption = "Status Pago Detraccion"
GridEX1.Columns("Des_Status_Pago_Detraccion").Caption = "Des Status Pago Detraccion"
GridEX1.Columns("Fec_Cancelacion_Detraccion").Caption = "Fec Cancelacion Detraccion"
GridEX1.Columns("Cod_Usuario_Deposito_Detraccion").Caption = "Cod Usuario Deposito Detraccion"
GridEX1.Columns("Fec_Real_Deposito_Detraccion").Caption = "Fec Real Deposito Detraccion"
GridEX1.Columns("Num_Corre").Caption = "Num Corre"
GridEX1.Columns("IMP_MON_ORIGEN").Caption = "Imp.Docum"
GridEX1.Columns("IMP_DETRACCION_SOLES").Caption = "S/.Imp.Detracc."


GridEX1.Columns("SEL").ColumnType = jgexCheckBox
GridEX1.Columns("SEL").Visible = True
GridEX1.Columns("SEL").EditType = jgexEditCheckBox
GridEX1.Columns("SEL").Width = 500


GridEX1.GroupFooterStyle = jgexTotalsGroupFooter
Set colTemp = GridEX1.Columns("IMP_DETRACCION_SOLES")
colTemp.AggregateFunction = jgexSum
colTemp.TotalRowPrefix = ""

GridEX1.ContinuousScroll = True

Exit Sub

dprDepurar:

errores err.Number
  
End Sub



Private Sub cmdBuscar_Click()
Buscar
End Sub

Private Sub Command1_Click()
 
 If txtNumConst <> "" Then
  Dim vResp As Variant
        
    vResp = MsgBox("Confirma el deposito detracción? ", vbYesNo, "Confirma Proceso")
    If vResp = vbNo Then
    
       txtNumConst.Text = ""
       fraDeposito.Visible = False
        Exit Sub
        
     Else
        
        fraDeposito.Visible = False
        
        Dim iReg As Integer
        Dim SQL As String
 
        If txtNumConst.Text <> "" Then
          For iReg = 1 To GridEX1.RowCount   ' GridEX1.ADORecordset.RecordCount
            GridEX1.Row = iReg
            
                'MsgBox (GridEX1.Value(GridEX1.Columns("Sel").Index))
                If Not GridEX1.IsGroupItem(GridEX1.Row) Then
                    If GridEX1.Value(GridEX1.Columns("Sel").Index) = -1 Then
                        SQL = " exec CN_ACTUALIZA_DATOS_DEPOSITO_DETRACCION '" & GridEX1.Value(GridEX1.Columns("num_corre").Index) & "','" & txtNumConst.Text & "', '" & dtpDeposito.Value & "' "
                        ExecuteSQL cCONNECT, SQL
                    End If
                End If
  
          Next
        Buscar
        End If
    
    End If
     txtNumConst.Text = ""
     Else
     MsgBox ("Ingrese un numero de constancia")
     txtNumConst.SetFocus
     End If
     

 End Sub

Private Sub Command2_Click()
 fraDeposito.Visible = False
 txtNumConst.Text = ""
End Sub



 



Private Sub DTPicker1_Change()
DTPicker2.SetFocus
End Sub

 

Private Sub DTPicker2_Change()
cmdBuscar.SetFocus
End Sub

Private Sub Form_Load()
Opcion = "4"
Option4.Value = True
txtFlg_Status.Text = Trim(DevuelveCampo(" SELECT max(Flg_Status_Pago_Detraccion) FROM  CN_Status_Detracciones ", cCONNECT))
txtDes_Status.Text = Trim(DevuelveCampo(" SELECT Des_Status_Pago_Detraccion  FROM  CN_Status_Detracciones  WHERE Flg_Status_Pago_Detraccion='" & Trim(txtFlg_Status.Text) & "'", cCONNECT))
txtAnio.Text = Trim(DevuelveCampo("SELECT 'Year Number' = YEAR( getdate())", cCONNECT))
txtMes.Text = Trim(DevuelveCampo("SELECT 'Mes' = MONTH(getdate())", cCONNECT))
Accion = "D"
desopcion = Option4.Caption ' " " & txtDes_Status
dtpDeposito.Value = Date
FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name) & "/SALIR/BUSCAR"

End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
  Select Case ActionName
         Case "GENERAR"
            Generar
         Case "IMPRIMIR"
          If GridEX1.RowCount = 0 Then Exit Sub
          If Option2.Value = True Then
            desopcion = Option2.Caption & " " & txtAnio & "/" & txtMes
          End If
          Call Reporte
            
         Case "DEPOSITAR"
            If GridEX1.RowCount = 0 Then Exit Sub
            fraDeposito.Visible = True
             txtNumConst.SetFocus
            
         Case "ANULAR"
            
            If GridEX1.RowCount = 0 Then Exit Sub
                Dim vResp As Variant
                vResp = MsgBox("Confirma Anular depósito ? ", vbYesNo, "Confirma Proceso")
                If vResp = vbNo Then
                Else
            
            
                Dim iReg As Integer
                Dim SQL As String
 
                For iReg = 1 To GridEX1.RowCount
                    GridEX1.Row = iReg
                    
                    'MsgBox (GridEX1.Value(GridEX1.Columns("Sel").Index))
                    If Not GridEX1.IsGroupItem(GridEX1.Row) Then
                        If GridEX1.Value(GridEX1.Columns("Sel").Index) = -1 Then
                            SQL = " exec CN_REVIERTE_DATOS_DEPOSITO_DETRACCION '" & GridEX1.Value(GridEX1.Columns("num_corre").Index) & "'"
                            ExecuteSQL cCONNECT, SQL
                        End If
                    End If
                Next
                Buscar
           End If
         Case "ELIMINAR"
            If GridEX1.RowCount = 0 Then Exit Sub
            Eliminar
         Case "SALIR"
             Unload Me
             
        
End Select
End Sub

Private Sub GridEX1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
    If GridEX1.Columns("SEL").Index = ColIndex Then
        Cancel = False
    Else
        Cancel = True
    End If
End Sub

Private Sub GridEX1_Click()
MarcaTodos
End Sub

Private Sub Option1_Click()
Opcion = "1"
desopcion = Option1.Caption & " " & txtDes_Status
If Accion = "B" Then
txtFlg_Status.SetFocus
End If
End Sub

 
 
Private Sub Option2_Click()
Opcion = "2"
desopcion = Option2.Caption & " " & txtAnio & "/" & txtMes
txtAnio.SetFocus
Accion = "B"
End Sub

Private Sub Option3_Click()
Opcion = "3"
desopcion = Option3.Caption
txtNum_Ruc.SetFocus
Accion = "B"
End Sub

 

Private Sub Option4_Click()
Opcion = "4"
Accion = "D"
desopcion = Option4.Caption
txtNum_Paquete.Text = "0"
cmdBuscar.SetFocus
End Sub

Private Sub Option5_Click()
    Opcion = "5"
    desopcion = Option5.Caption & "  " & txtNum_Paquete.Text
    'If Me.Visible Then
        txtNum_Paquete.SetFocus
    'End If
End Sub

Private Sub txtCod_Anxo_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
    BUSCARANEXO 2
  End If
End Sub

 
Private Sub txtCod_TipAnex_KeyPress(KeyAscii As Integer)

 If KeyAscii = 13 Then
    BUSCARANEXO 1
  End If
End Sub

Private Sub txtDes_Anexo_KeyPress(KeyAscii As Integer)
 txtCod_Anxo.Text = ""
  If KeyAscii = 13 Then
    BUSCARUC 2
  End If
End Sub

Private Sub txtDes_Status_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    MUESTRA_ESTADO (2)
  End If
End Sub

'Private Sub txtDes_Status_LostFocus()
' If Option1.Value = True Then
'  cmdBuscar.SetFocus
'  End If
'End Sub

Private Sub txtFlg_Status_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
    MUESTRA_ESTADO (1)
  End If

End Sub

Sub MUESTRA_ESTADO(Tipo As Integer)

    Dim strSql As String
    Dim oTipo As New frmBusqGeneral
    Dim Rs As New ADODB.Recordset
    
    Set oTipo.oParent = Me
                
    If Tipo = 1 Then
        oTipo.SQuery = " SELECT Flg_Status_Pago_Detraccion ,Des_Status_Pago_Detraccion   FROM  CN_Status_Detracciones  WHERE Flg_Status_Pago_Detraccion  LIKE '" & Trim(txtFlg_Status.Text) & "%'"
    Else
        If Tipo = 2 Then
            oTipo.SQuery = "SELECT Flg_Status_Pago_Detraccion ,Des_Status_Pago_Detraccion   FROM  CN_Status_Detracciones  WHERE Des_Status_Pago_Detraccion  LIKE '" & Trim(txtDes_Status.Text) & "%'"
        Else
            oTipo.SQuery = " SELECT max(Flg_Status_Pago_Detraccion) FROM  CN_Status_Detracciones "
        End If
    End If
                
    oTipo.CARGAR_DATOS
    oTipo.Show 1
    
    If Codigo <> "" Then
            txtFlg_Status.Text = Trim(Codigo)
            txtDes_Status.Text = Trim(DESCRIPCION)
            
    End If
        Codigo = "": DESCRIPCION = ""
        Set oTipo = Nothing
        Set Rs = Nothing
        
        cmdBuscar.SetFocus
    
End Sub
    

 

 

Private Sub txtMes_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
  If Option2.Value = True Then
  cmdBuscar.SetFocus
  Buscar
  End If
End If
End Sub

Private Sub txtMes_LostFocus()
 If Option2.Value = True Then
  cmdBuscar.SetFocus
  End If
End Sub

Private Sub txtNum_Paquete_Change()
    desopcion = Option5.Caption & "  " & txtNum_Paquete.Text
End Sub

Private Sub txtNum_Paquete_GotFocus()
    SelectionText txtNum_Paquete
End Sub

Private Sub txtNum_Paquete_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        cmdBuscar.SetFocus
    End If
End Sub

Private Sub txtNum_Ruc_KeyPress(KeyAscii As Integer)
  txtCod_Anxo.Text = ""
  If KeyAscii = 13 Then
    BUSCARUC 1
    DTPicker1.SetFocus
  End If
End Sub
Private Sub BUSCARUC(Opcion As Integer)

On Error GoTo Fin
Dim strSql As String
Dim oTipo As New frmBusqGeneral

    strSql = "SELECT num_ruc as Ruc,Des_Anexo Descripcion FROM CN_AnexosContables "
    txtNum_Ruc = Trim(txtNum_Ruc)
  If Opcion = "1" Then
  strSql = strSql & " where num_ruc like '%" & txtNum_Ruc & "%' and Cod_TipAnex ='P'"
  Else
   strSql = strSql & " where Des_Anexo like '%" & txtDes_Anexo & "%' and Cod_TipAnex ='P'"
  End If
  
    
    txtNum_Ruc = ""
        
    Set oTipo.oParent = Me
    
    oTipo.SQuery = strSql
    oTipo.CARGAR_DATOS
    oTipo.DGridLista.Columns(1).Width = 4350.047
    oTipo.Show 1
    If Codigo <> "" Then
      txtNum_Ruc = Trim(Codigo)
      txtDes_Anexo = Trim(DESCRIPCION)
      
      strSql = "SELECT Cod_TipAnEx FROM CN_AnexosContables WHERE num_ruc = '" & txtNum_Ruc.Text & "' and Cod_TipAnex ='P'"
      txtCod_TipAnex.Text = Trim(DevuelveCampo(strSql, cCONNECT))
      strSql = "SELECT Cod_Anxo FROM CN_AnexosContables WHERE num_ruc = '" & txtNum_Ruc.Text & "' and Cod_TipAnex ='P'"
      txtCod_Anxo.Text = Trim(DevuelveCampo(strSql, cCONNECT))
      
      'SendKeys "{TAB}"
    End If
    Set oTipo = Nothing
    
Exit Sub
Resume
Fin:
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda (" & Opcion & ")"
End Sub

Private Sub BUSCARANEXO(Opcion As Integer)

On Error GoTo Fin
Dim strSql As String
Dim oTipo As New frmBusqGeneral

    strSql = "SELECT Cod_TipAnEx as 'Tipo Anexo',Cod_Anxo as 'Anexo' FROM CN_AnexosContables"
    txtCod_TipAnex = Trim(txtCod_TipAnex)
  If Opcion = "1" Then
  strSql = strSql & " where Cod_TipAnEx like '%" & txtCod_TipAnex & "%'"
  Else
   strSql = strSql & " where Cod_Anxo like '%" & txtCod_Anxo & "%'"
  End If
  
    
    txtCod_TipAnex = ""
        
    Set oTipo.oParent = Me
    
    oTipo.SQuery = strSql
    oTipo.CARGAR_DATOS
   ' oTipo.DGridLista.Columns(1).Width = 4350.047
    oTipo.Show 1
    If Codigo <> "" Then
      txtCod_TipAnex = Trim(Codigo)
      txtCod_Anxo = Trim(DESCRIPCION)
      
      strSql = "SELECT Num_Ruc FROM CN_AnexosContables WHERE Cod_TipAnex = '" & txtCod_TipAnex.Text & "' and Cod_Anxo ='" & txtCod_Anxo.Text & "'"
      txtNum_Ruc.Text = Trim(DevuelveCampo(strSql, cCONNECT))
      strSql = "SELECT des_anexo FROM CN_AnexosContables WHERE Cod_TipAnex = '" & txtCod_TipAnex.Text & "' and Cod_Anxo ='" & txtCod_Anxo.Text & "'"
      txtDes_Anexo.Text = Trim(DevuelveCampo(strSql, cCONNECT))
      
      SendKeys "{TAB}"
    End If
    Set oTipo = Nothing
    
Exit Sub
Resume
Fin:
    MsgBox err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda (" & Opcion & ")"
End Sub


 



Private Sub Reporte()

On Error GoTo Errox
 
Dim oo As Object
Dim Ruta As String

Ruta = vRuta & "\ListadodeDetracciones.XLT"

Set oo = CreateObject("excel.application")
oo.Workbooks.Open Ruta
oo.Visible = True
oo.DisplayAlerts = False

oo.Run "Reporte", sSQL, desopcion, cCONNECT
Set oo = Nothing

Exit Sub

Errox:
    errores err.Number
    GridEX1.Redraw = True
End Sub

 

Private Sub txtNumConst_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Command1.SetFocus
    Command1_Click
  End If

End Sub


Private Sub MarcaTodos()
Dim vVAlue As Integer
Dim vCurrentRow As Variant
Dim iRow As Long
Dim sProveedor As String
Dim bFind  As Boolean

vVAlue = GridEX1.Value(GridEX1.Columns("SEL").Index)
vCurrentRow = GridEX1.Row

sProveedor = GridEX1.Value(GridEX1.Columns("DES_ANEXO").Index)

bFind = GridEX1.Find(GridEX1.Columns("DES_ANEXO").Index, jgexEqual, sProveedor)
iRow = GridEX1.Row

Do While sProveedor = GridEX1.Value(GridEX1.Columns("DES_ANEXO").Index)
    GridEX1.Value(GridEX1.Columns("SEL").Index) = vVAlue
    iRow = iRow + 1
    If GridEX1.Row = GridEX1.RowCount Then
        Exit Sub
    End If
    GridEX1.Row = iRow
Loop
GridEX1.RowExpanded(GridEX1.Row) = True
       
GridEX1.Row = vCurrentRow
GridEX1.Redraw = True

End Sub

Private Sub Generar()
On Error GoTo Errox
Dim oRs As ADODB.Recordset

If MsgBox("Esta Seguro de Generar una Carta para este Movimiento", vbYesNo, "IMPORTANTE") = vbYes Then

    Set oRs = GetDataSet(cCONNECT, "CN_Genera_Paquete_Detracciones '" & vusu & "','" & ComputerName & "'")
    
    If Not oRs Is Nothing Then
        txtNum_Paquete = oRs!Num_Paquete_Deposito_Detracciones
    End If
    oRs.Close
    Set oRs = Nothing
    
    Opcion = "5"
    Option5.Value = True
    
    Buscar
    
    Aviso "Proceso culminó satisfactoriamente, Paquete Generado Nro " & txtNum_Paquete.Text, 2
    
End If

Exit Sub

Errox:
    errores err.Number

End Sub


Private Sub Eliminar()
On Error GoTo Errox
Dim oRs As ADODB.Recordset

If Not GridEX1.IsGroupItem(GridEX1.Row) Then
    If MsgBox("Esta Seguro de Eliminar Documento Seleccionado de este paquete ", vbYesNo, "IMPORTANTE") = vbYes Then
    
        ExecuteCommandSQL cCONNECT, "CN_Elimina_Docum_Paquete_Detracciones '" & GridEX1.Value(GridEX1.Columns("NUM_CORRE").Index) & "','" & GridEX1.Value(GridEX1.Columns("SECUENCIA").Index) & "'"
        
        Aviso "Proceso culminó satisfactoriamente.!!!", 2
        Buscar
    End If
End If
Exit Sub

Errox:
    errores err.Number

End Sub


