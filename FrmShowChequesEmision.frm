VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form FrmShowChequesEmision 
   Caption         =   "Emision Cheques"
   ClientHeight    =   8010
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   13350
   LinkTopic       =   "Form1"
   ScaleHeight     =   8010
   ScaleWidth      =   13350
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkUtilizarChequesReservados 
      Caption         =   "Utilizar Cheques Reservados"
      Height          =   285
      Left            =   45
      TabIndex        =   24
      Top             =   7470
      Width           =   2580
   End
   Begin VB.Frame FraAdicional 
      Caption         =   "Glosa Adicional"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2055
      Left            =   2280
      TabIndex        =   20
      Top             =   5520
      Visible         =   0   'False
      Width           =   7935
      Begin VB.TextBox TxtGlosaAdicional 
         Height          =   855
         Left            =   1560
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   21
         Top             =   360
         Width           =   6255
      End
      Begin FunctionsButtons.FunctButt FunctButt4 
         Height          =   510
         Left            =   2880
         TabIndex        =   23
         Top             =   1320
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
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Ingrese Glosa"
         Height          =   195
         Left            =   120
         TabIndex        =   22
         Top             =   360
         Width           =   975
      End
   End
   Begin VB.Frame FraGlosa 
      Caption         =   "Modificar Beneficiario"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2055
      Left            =   2280
      TabIndex        =   15
      Top             =   5520
      Visible         =   0   'False
      Width           =   7935
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   510
         Left            =   2880
         TabIndex        =   18
         Top             =   1320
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
      Begin VB.TextBox TxtGlosa 
         Height          =   855
         Left            =   1560
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   17
         Top             =   360
         Width           =   6255
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Ingrese Beneficiario"
         Height          =   195
         Left            =   120
         TabIndex        =   16
         Top             =   360
         Width           =   1395
      End
   End
   Begin VB.CheckBox ChkSeleccionar 
      Alignment       =   1  'Right Justify
      Caption         =   "Selecionar Todas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   11400
      TabIndex        =   14
      Top             =   7440
      Value           =   1  'Checked
      Width           =   1935
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   540
      Left            =   3480
      TabIndex        =   13
      Top             =   7440
      Width           =   7800
      _ExtentX        =   13758
      _ExtentY        =   953
      Custom          =   $"FrmShowChequesEmision.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1200
      ControlHeigth   =   520
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   1095
      Left            =   0
      TabIndex        =   8
      Top             =   0
      Width           =   13335
      Begin VB.TextBox TxtUlt_Numero 
         Enabled         =   0   'False
         Height          =   285
         Left            =   8880
         TabIndex        =   6
         Top             =   600
         Width           =   735
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   10920
         TabIndex        =   7
         Top             =   360
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   900
         Custom          =   "0~0~BUSCAR~True~True~Buscar~0~0~1~~0~False~False~Buscar~"
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.TextBox TxtSerie 
         Enabled         =   0   'False
         Height          =   285
         Left            =   6960
         TabIndex        =   5
         Top             =   600
         Width           =   735
      End
      Begin VB.TextBox TxtSec_Chequera 
         Height          =   285
         Left            =   6240
         TabIndex        =   4
         Top             =   600
         Width           =   615
      End
      Begin VB.TextBox TxtCod_Cuenta 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1680
         TabIndex        =   3
         Top             =   600
         Width           =   3615
      End
      Begin VB.TextBox TxtSec_Cuenta_Banco 
         Height          =   285
         Left            =   1080
         TabIndex        =   2
         Top             =   600
         Width           =   615
      End
      Begin VB.TextBox TxtDes_Banco 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1680
         TabIndex        =   1
         Top             =   240
         Width           =   3975
      End
      Begin VB.TextBox TxtCod_Banco 
         Height          =   285
         Left            =   840
         TabIndex        =   0
         Top             =   240
         Width           =   855
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Ult. Cheque"
         Height          =   195
         Left            =   7920
         TabIndex        =   19
         Top             =   720
         Width           =   840
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Chequera"
         Height          =   195
         Left            =   5400
         TabIndex        =   12
         Top             =   690
         Width           =   690
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta"
         Height          =   195
         Left            =   360
         TabIndex        =   11
         Top             =   690
         Width           =   510
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Banco"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   120
         TabIndex        =   10
         Top             =   330
         Width           =   555
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6180
      Left            =   0
      TabIndex        =   9
      Top             =   1200
      Width           =   13320
      _ExtentX        =   23495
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
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmShowChequesEmision.frx":01E8
      Column(2)       =   "FrmShowChequesEmision.frx":02B0
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmShowChequesEmision.frx":0354
      FormatStyle(2)  =   "FrmShowChequesEmision.frx":048C
      FormatStyle(3)  =   "FrmShowChequesEmision.frx":053C
      FormatStyle(4)  =   "FrmShowChequesEmision.frx":05F0
      FormatStyle(5)  =   "FrmShowChequesEmision.frx":06C8
      FormatStyle(6)  =   "FrmShowChequesEmision.frx":0780
      FormatStyle(7)  =   "FrmShowChequesEmision.frx":0860
      FormatStyle(8)  =   "FrmShowChequesEmision.frx":090C
      ImageCount      =   0
      PrinterProperties=   "FrmShowChequesEmision.frx":09BC
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   240
      Top             =   6600
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmShowChequesEmision"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public Codigo As String, Descripcion As String, TipoAdd As String
Dim I As Long
Dim vFila As Long

Private Sub ChkSeleccionar_Click()
GridEX1.Row = 1
For I = 1 To GridEX1.RowCount
    If ChkSeleccionar.Value Then
        GridEX1.Value(GridEX1.Columns("Sel.").Index) = "1"
    Else
        GridEX1.Value(GridEX1.Columns("Sel.").Index) = "0"
    End If
    GridEX1.MoveNext
Next
GridEX1.Row = 1
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Call Buscar
ChkSeleccionar.Value = Checked
End Sub

Sub BUSCA_BANCO(ByVal Tipo As String)
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me

'If tipo = "1" Then
oTipo.SQuery = "exec Fi_Muestra_Bancos_Disponibles"
'Else
'    oTipo.SQuery = "SELECT Cod_LinPro as Codigo, Descripcion from cf_lineas_produccion where cod_secconf ='" & Trim(TxtCod_Sector.Text) & "' and descripcion like '%" & Trim(TxtDes_Linea.Text) & "%'  and flg_sector_externo ='' order by Descripcion"
'End If

oTipo.Caption = "Buscar Banco"

oTipo.CARGAR_DATOS

oTipo.gexLista.Columns("Cod_banco").Width = 900
oTipo.gexLista.Columns("nom_banco").Width = 2500
oTipo.gexLista.Columns("Cod_banco").Caption = "Codigo"
oTipo.gexLista.Columns("nom_banco").Caption = "Descripcion"

If oTipo.gexLista.RowCount > 1 Then
    oTipo.Show vbModal
Else
    Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("cod_banco").Index)
    Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("nom_banco").Index)
End If

If Trim(Codigo) <> "" Then
    TxtCod_Banco.Text = Codigo
    TxtDes_Banco.Text = Descripcion
    Codigo = "": Descripcion = "": TipoAdd = ""
    TxtSec_Cuenta_Banco.SetFocus
End If
Unload oTipo
Set oTipo = Nothing
Set rs = Nothing
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "CHEQUES"
    If GridEX1.RowCount = 0 Then Exit Sub
    GridEX1.Row = 1
    For I = 1 To Me.GridEX1.RowCount
        If GridEX1.Value(GridEX1.Columns("SEL.").Index) <> 0 Then
            Call REPORTE
        End If
        GridEX1.MoveNext
    Next
    Call Buscar
Case "GLOSA"
    If GridEX1.RowCount = 0 Then Exit Sub
    vFila = GridEX1.Row
    FraGlosa.Visible = True
    TxtGlosa.Text = GridEX1.Value(GridEX1.Columns("Glosa_emision_cheque").Index)
    TxtGlosa.SetFocus
Case "ADICIONAL"
    If GridEX1.RowCount = 0 Then Exit Sub
    vFila = GridEX1.Row
    FraAdicional.Visible = True
    TxtGlosaAdicional.Text = GridEX1.Value(GridEX1.Columns("Glosa_adicional").Index)
    TxtGlosaAdicional.SetFocus
Case "REVERTIRPAGO"
    RevertirPago GridEX1.Value(GridEX1.Columns("num_transaccion").Index)
Case "RESERVARCHEQUES"
    'If GridEX1.RowCount = 0 Then Exit Sub
    Load frmReservarCheques
    frmReservarCheques.sCod_Banco = TxtCod_Banco.Text
    frmReservarCheques.sSec_Cuenta_BAnco = TxtSec_Cuenta_Banco.Text
    frmReservarCheques.sSec_Chequera = TxtSec_Chequera.Text
    frmReservarCheques.Buscar
    frmReservarCheques.Show vbModal
    Set frmReservarCheques = Nothing
Case "SALIR"
    Unload Me
End Select
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACEPTAR"
    Call Actualiza_glosa
Case "CANCELAR"
    FraGlosa.Visible = False
End Select
End Sub

Private Sub FunctButt4_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACEPTAR"
    Call Actualiza_Adicional
Case "CANCELAR"
    FraAdicional.Visible = False
End Select
End Sub

Private Sub GridEX1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
If GridEX1.Columns("Sel.").Index = ColIndex Then
    Cancel = False
Else
    Cancel = True
End If
End Sub

Private Sub TxtCod_Banco_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCA_BANCO(1)
End If
End Sub

Private Sub txtGlosa_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    SendKeys "{TAB}"
End If
End Sub

Private Sub TxtGlosaAdicional_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    SendKeys "{TAB}"
End If
End Sub

Private Sub TxtSec_Chequera_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Busca_Chequera(1)
End If
End Sub

Private Sub TxtSec_Cuenta_Banco_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Busca_Secuencia(1)
End If
End Sub

Sub Busca_Secuencia(ByVal Tipo As String)
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me

'If tipo = "1" Then
oTipo.SQuery = "exec Fi_Muestra_Bancos_Cuentas '" & Trim(TxtCod_Banco.Text) & "'"
'Else
'    oTipo.SQuery = "SELECT Cod_LinPro as Codigo, Descripcion from cf_lineas_produccion where cod_secconf ='" & Trim(TxtCod_Sector.Text) & "' and descripcion like '%" & Trim(TxtDes_Linea.Text) & "%'  and flg_sector_externo ='' order by Descripcion"
'End If

oTipo.Caption = "Buscar Secuencia Banco"

oTipo.CARGAR_DATOS

oTipo.gexLista.Columns("Sec_Cuenta_Banco").Width = 1000
oTipo.gexLista.Columns("Cod_Cuenta").Width = 2500
oTipo.gexLista.Columns("cod_Moneda").Width = 800
oTipo.gexLista.Columns("Ano_Conciliacion").Width = 1000
oTipo.gexLista.Columns("Mes_Conciliacion").Width = 1000
oTipo.gexLista.Columns("cod_Moneda").Caption = "Moneda"
oTipo.gexLista.Columns("Sec_Cuenta_Banco").Caption = "Secuencia"
oTipo.gexLista.Columns("Ano_Conciliacion").Caption = "Ano.Conciliac."
oTipo.gexLista.Columns("Mes_Conciliacion").Caption = "Mes.Conciliac."

If oTipo.gexLista.RowCount > 1 Then
    oTipo.Show vbModal
Else
    Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Sec_Cuenta_Banco").Index)
    Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("Cod_Cuenta").Index)
End If

If Trim(Codigo) <> "" Then
    TxtSec_Cuenta_Banco.Text = Trim(Codigo)
    TxtCod_Cuenta.Text = Trim(Descripcion)
    Codigo = "": Descripcion = "": TipoAdd = ""
    TxtSec_Chequera.SetFocus
End If
Unload oTipo
Set oTipo = Nothing
Set rs = Nothing
End Sub

Sub Busca_Chequera(ByVal Tipo As String)
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

Set oTipo.oParent = Me

'If tipo = "1" Then
oTipo.SQuery = "exec Fi_Muestra_Bancos_Cuentas_Chequeras '" & Trim(TxtCod_Banco.Text) & "','" & Trim(TxtSec_Cuenta_Banco.Text) & "'"
'Else
'    oTipo.SQuery = "SELECT Cod_LinPro as Codigo, Descripcion from cf_lineas_produccion where cod_secconf ='" & Trim(TxtCod_Sector.Text) & "' and descripcion like '%" & Trim(TxtDes_Linea.Text) & "%'  and flg_sector_externo ='' order by Descripcion"
'End If

oTipo.Caption = "Buscar Chequera"

oTipo.CARGAR_DATOS

oTipo.gexLista.Columns("Sec_Chequera").Width = 1000
oTipo.gexLista.Columns("Serie").Width = 650
oTipo.gexLista.Columns("Ult_Numero").Width = 800
oTipo.gexLista.Columns("flg_diferido").Width = 900

If oTipo.gexLista.RowCount > 1 Then
    oTipo.Show vbModal
Else
    Codigo = oTipo.gexLista.Value(oTipo.gexLista.Columns("Sec_Chequera").Index)
    Descripcion = oTipo.gexLista.Value(oTipo.gexLista.Columns("serie").Index)
    TipoAdd = oTipo.gexLista.Value(oTipo.gexLista.Columns("ult_numero").Index)
End If

If Trim(Codigo) <> "" Then
    TxtSec_Chequera.Text = Trim(Codigo)
    TxtSerie.Text = Trim(Descripcion)
    TxtUlt_Numero.Text = Trim(TipoAdd)
    Codigo = "": Descripcion = "": TipoAdd = ""
    FunctButt1.SetFocus
End If
Unload oTipo
Set oTipo = Nothing
Set rs = Nothing
End Sub

Sub Buscar()
On Error GoTo ErrBuscar
strSQL = "Fi_Muestra_Cheques_por_Emitir '" & Trim(TxtCod_Banco.Text) & "','" & Trim(TxtSec_Cuenta_Banco.Text) & "','" & Trim(TxtSec_Chequera.Text) & "'"
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX1.Columns("Fec_operacion").Width = 1200
GridEX1.Columns("Sec_Operacion").Width = 500
GridEX1.Columns("Sec_Operacion").Caption = "Secu."
GridEX1.Columns("Anexo").Width = 600
GridEX1.Columns("Anexo_Contable").Width = 2970
GridEX1.Columns("cod_Moneda").Width = 650
GridEX1.Columns("Glosa_Emision_Cheque").Width = 2100
GridEX1.Columns("Glosa_Emision_Cheque").Caption = "Beneficiario"
GridEX1.Columns("Importe").Width = 1100
GridEX1.Columns("Status_Impresion").Width = 700
GridEX1.Columns("Status_Impresion").Caption = "Stat.Imp."
GridEX1.Columns("num_transaccion").Width = 800
GridEX1.Columns("num_transaccion").Caption = "Transacc"
GridEX1.Columns("cod_Moneda").Caption = "Moneda"
GridEX1.Columns("Glosa_Adicional").Width = 1800
'GridEX1.FrozenColumns = 2

GridEX1.Columns("SEL.").ColumnType = jgexCheckBox
GridEX1.Columns("SEL.").Visible = True
GridEX1.Columns("SEL.").EditType = jgexEditCheckBox
GridEX1.Columns("SEL.").Width = 500

chkUtilizarChequesReservados.Value = 0

Exit Sub
ErrBuscar:
    MsgBox err.Description, vbCritical, "Busqueda"
End Sub

Sub REPORTE()
Dim oo As Object
Dim Ruta As String
Dim sFlg_Usar_Cheques_Reservados As String

On Error GoTo errReporte

If chkUtilizarChequesReservados.Value = "1" Then
    sFlg_Usar_Cheques_Reservados = "S"
Else
    sFlg_Usar_Cheques_Reservados = "N"
End If

strSQL = "FI_Cambia_Status_Cheque_a_Emitido " & Val(GridEX1.Value(GridEX1.Columns("num_transaccion").Index)) & ",'" & sFlg_Usar_Cheques_Reservados & "'"
ExecuteCommandSQL cCONNECT, strSQL

strSQL = "Fi_Emite_Voucher_Cheque " & Val(GridEX1.Value(GridEX1.Columns("num_transaccion").Index)) & ",'" & UCase(EnLetras(Format(GridEX1.Value(GridEX1.Columns("Importe").Index), "#######0.00"))) & "'"

Ruta = vRuta & "\RptVoucherCheque.XLT"
Set oo = CreateObject("excel.application")
oo.Workbooks.Open Ruta
oo.Visible = True
oo.DisplayAlerts = False
oo.Run "Reporte", cCONNECT, strSQL
'oo.Workbooks.Close(SaveChanges:=False)
Set oo = Nothing
Exit Sub
errReporte:
    MsgBox err.Description, vbCritical, "Emision Cheques"
End Sub

Sub Actualiza_glosa()
On Error GoTo errActualiza

strSQL = "Fi_Actualiza_Glosa_Cheque " & Val(GridEX1.Value(GridEX1.Columns("num_transaccion").Index)) & ",'" & Trim(TxtGlosa.Text) & "'"
ExecuteCommandSQL cCONNECT, strSQL

Call Buscar
GridEX1.Row = vFila
FraGlosa.Visible = False
Exit Sub
errActualiza:
    MsgBox err.Description, vbCritical, "Actualiza"
End Sub

Private Sub RevertirPago(lNum_Transaccion As Long)
Dim strSQL As String

Dim vResp As Variant

vResp = MsgBox("Confirma Reversión de Pago Generado ? ", vbYesNo, "Confirmación")
If vResp = vbYes Then

    strSQL = "FI_Revierte_Movimiento_Bancario1 " & lNum_Transaccion & ",'" & vusu & "','" & ComputerName() & "'"
    ExecuteCommandSQL cCONNECT, strSQL
    Buscar
    Mensaje KMESSAGE_INF_PROCESS_SATISFACTO
End If

Exit Sub
errorx:
    errores err.Number
End Sub

Sub Actualiza_Adicional()
On Error GoTo errActualiza

strSQL = "Fi_Actualiza_Glosa_Adicional " & Val(GridEX1.Value(GridEX1.Columns("num_transaccion").Index)) & ",'" & Trim(TxtGlosaAdicional.Text) & "'"
ExecuteCommandSQL cCONNECT, strSQL

Call Buscar
GridEX1.Row = vFila
FraAdicional.Visible = False
Exit Sub
errActualiza:
    MsgBox err.Description, vbCritical, "Actualiza"
End Sub

