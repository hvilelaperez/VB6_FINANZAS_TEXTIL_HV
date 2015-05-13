VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmRegChequesAnulados 
   Caption         =   "Registro de Cheques Anulados"
   ClientHeight    =   8445
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9090
   LinkTopic       =   "Form1"
   ScaleHeight     =   8445
   ScaleWidth      =   9090
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraMant 
      Caption         =   "Ingreso de Datos"
      Height          =   2265
      Left            =   930
      TabIndex        =   22
      Top             =   4170
      Visible         =   0   'False
      Width           =   7170
      Begin VB.Frame fraDatos 
         BorderStyle     =   0  'None
         Caption         =   "Frame2"
         Height          =   1260
         Left            =   105
         TabIndex        =   23
         Top             =   270
         Width           =   6885
         Begin VB.TextBox txtObservacion 
            Height          =   285
            Left            =   870
            MaxLength       =   100
            TabIndex        =   9
            Top             =   780
            Width           =   5970
         End
         Begin VB.TextBox txtNum_Cheque 
            Height          =   285
            Left            =   2580
            MaxLength       =   15
            TabIndex        =   7
            Top             =   45
            Width           =   2190
         End
         Begin VB.TextBox txtSer_Cheque 
            Height          =   285
            Left            =   870
            MaxLength       =   3
            TabIndex        =   6
            Top             =   75
            Width           =   615
         End
         Begin MSComCtl2.DTPicker dtpFecha 
            Height          =   315
            Left            =   870
            TabIndex        =   8
            Top             =   420
            Width           =   1425
            _ExtentX        =   2514
            _ExtentY        =   556
            _Version        =   393216
            Format          =   58654721
            CurrentDate     =   37543
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Glosa"
            Height          =   195
            Left            =   135
            TabIndex        =   27
            Top             =   870
            Width           =   405
         End
         Begin VB.Label Label8 
            Caption         =   "Desde :"
            Height          =   180
            Left            =   120
            TabIndex        =   26
            Top             =   495
            Width           =   615
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Número"
            Height          =   195
            Left            =   1725
            TabIndex        =   25
            Top             =   135
            Width           =   555
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Serie"
            Height          =   195
            Left            =   120
            TabIndex        =   24
            Top             =   150
            Width           =   360
         End
      End
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   510
         Left            =   2295
         TabIndex        =   10
         Top             =   1515
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   "7~0~ACEPTAR~True~True~&Aceptar~0~0~4~~0~True~False~&Ok~~8~0~CANCELAR~True~True~&Cancelar~0~0~3~~0~False~True~&Cancel~"
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1410
      Left            =   45
      TabIndex        =   12
      Top             =   0
      Width           =   8940
      Begin VB.TextBox TxtCod_Banco 
         Height          =   285
         Left            =   975
         TabIndex        =   0
         Top             =   240
         Width           =   855
      End
      Begin VB.TextBox TxtDes_Banco 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1830
         TabIndex        =   15
         Top             =   240
         Width           =   5085
      End
      Begin VB.TextBox TxtSec_Cuenta_Banco 
         Height          =   285
         Left            =   975
         TabIndex        =   1
         Top             =   615
         Width           =   615
      End
      Begin VB.TextBox TxtCod_Cuenta 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1830
         TabIndex        =   14
         Top             =   615
         Width           =   5070
      End
      Begin VB.TextBox TxtSec_Chequera 
         Height          =   285
         Left            =   975
         TabIndex        =   2
         Top             =   975
         Width           =   615
      End
      Begin VB.TextBox TxtSerie 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1830
         TabIndex        =   13
         Top             =   975
         Width           =   735
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   510
         Left            =   7410
         TabIndex        =   5
         Top             =   390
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
      Begin MSComCtl2.DTPicker txtFec_Fin 
         Height          =   315
         Left            =   5490
         TabIndex        =   4
         Top             =   975
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         _Version        =   393216
         Format          =   58654721
         CurrentDate     =   37543
      End
      Begin MSComCtl2.DTPicker txtFec_Ini 
         Height          =   315
         Left            =   3390
         TabIndex        =   3
         Top             =   975
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         _Version        =   393216
         Format          =   58654721
         CurrentDate     =   37543
      End
      Begin VB.Label Label6 
         Caption         =   "Hasta :"
         Height          =   240
         Left            =   4905
         TabIndex        =   21
         Top             =   1065
         Width           =   615
      End
      Begin VB.Label Label4 
         Caption         =   "Desde :"
         Height          =   180
         Left            =   2715
         TabIndex        =   20
         Top             =   1080
         Width           =   615
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Banco"
         Height          =   195
         Left            =   165
         TabIndex        =   18
         Top             =   330
         Width           =   465
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta"
         Height          =   195
         Left            =   150
         TabIndex        =   17
         Top             =   705
         Width           =   510
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Chequera"
         Height          =   195
         Left            =   150
         TabIndex        =   16
         Top             =   1065
         Width           =   690
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   540
      Left            =   1958
      TabIndex        =   11
      Top             =   7800
      Width           =   5175
      _ExtentX        =   9128
      _ExtentY        =   953
      Custom          =   $"frmRegChequesAnulados.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1200
      ControlHeigth   =   520
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6180
      Left            =   60
      TabIndex        =   19
      Top             =   1500
      Width           =   8895
      _ExtentX        =   15690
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
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmRegChequesAnulados.frx":0104
      Column(2)       =   "frmRegChequesAnulados.frx":01CC
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmRegChequesAnulados.frx":0270
      FormatStyle(2)  =   "frmRegChequesAnulados.frx":03A8
      FormatStyle(3)  =   "frmRegChequesAnulados.frx":0458
      FormatStyle(4)  =   "frmRegChequesAnulados.frx":050C
      FormatStyle(5)  =   "frmRegChequesAnulados.frx":05E4
      FormatStyle(6)  =   "frmRegChequesAnulados.frx":069C
      FormatStyle(7)  =   "frmRegChequesAnulados.frx":077C
      FormatStyle(8)  =   "frmRegChequesAnulados.frx":0828
      ImageCount      =   0
      PrinterProperties=   "frmRegChequesAnulados.frx":08D8
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   300
      Top             =   6600
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmRegChequesAnulados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public Codigo As String, DESCRIPCION As String, TipoAdd As String
Dim i As Long
Dim vFila As Long
Dim sAccion As String

Private Sub dtpFecha_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        txtObservacion.SetFocus
    End If

End Sub

Private Sub Form_Load()
    txtFec_Fin = Date
    txtFec_Ini = Date
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Call Buscar
End Sub

Sub BUSCA_BANCO(ByVal Tipo As String)
Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset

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
    DESCRIPCION = oTipo.gexLista.Value(oTipo.gexLista.Columns("nom_banco").Index)
End If

If Trim(Codigo) <> "" Then
    TxtCod_Banco.Text = Codigo
    TxtDes_Banco.Text = DESCRIPCION
    Codigo = "": DESCRIPCION = "": TipoAdd = ""
    TxtSec_Cuenta_Banco.SetFocus
End If
Unload oTipo
Set oTipo = Nothing
Set Rs = Nothing
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ADICIONAR"
    sAccion = "I"
    LimpiarDatos
    Me.fraMant.Visible = True
    Me.fraDatos.Enabled = True
    Me.txtSer_Cheque.SetFocus
Case "MODIFICAR"
    CargarDatos
    sAccion = "U"
    txtSer_Cheque.Enabled = False
    txtNum_Cheque.Enabled = False
    Me.fraMant.Visible = True
    Me.fraDatos.Enabled = True
    Me.txtObservacion.SetFocus
Case "ELIMINAR"
    CargarDatos
    sAccion = "D"
    Me.fraMant.Visible = True
    Me.fraDatos.Enabled = False
    
Case "SALIR"
    Unload Me
End Select
End Sub



Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            grabar
        Case "CANCELAR"
            Me.fraMant.Visible = False
    End Select
End Sub

Private Sub Text2_Change()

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

Private Sub txtNum_Cheque_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        dtpFecha.SetFocus
    End If
End Sub

Private Sub txtObservacion_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        FunctButt3.SetFocus
    End If
End Sub

Private Sub txtSec_Chequera_KeyPress(KeyAscii As Integer)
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
Dim Rs As New ADODB.Recordset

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
    DESCRIPCION = oTipo.gexLista.Value(oTipo.gexLista.Columns("Cod_Cuenta").Index)
End If

If Trim(Codigo) <> "" Then
    TxtSec_Cuenta_Banco.Text = Trim(Codigo)
    TxtCod_Cuenta.Text = Trim(DESCRIPCION)
    Codigo = "": DESCRIPCION = "": TipoAdd = ""
    TxtSec_Chequera.SetFocus
End If
Unload oTipo
Set oTipo = Nothing
Set Rs = Nothing
End Sub

Sub Busca_Chequera(ByVal Tipo As String)
Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset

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
    DESCRIPCION = oTipo.gexLista.Value(oTipo.gexLista.Columns("serie").Index)
    TipoAdd = oTipo.gexLista.Value(oTipo.gexLista.Columns("ult_numero").Index)
End If

If Trim(Codigo) <> "" Then
    TxtSec_Chequera.Text = Trim(Codigo)
    TxtSerie.Text = Trim(DESCRIPCION)

    Codigo = "": DESCRIPCION = "": TipoAdd = ""
    FunctButt1.SetFocus
End If
Unload oTipo
Set oTipo = Nothing
Set Rs = Nothing
End Sub

Sub Buscar()
On Error GoTo ErrBuscar
strSQL = "FI_MUESTRA_CHEQUES_ANULADOS '" & Trim(TxtCod_Banco.Text) & "','" & Trim(TxtSec_Cuenta_Banco.Text) & "','" & Trim(TxtSec_Chequera.Text) & "','" & txtFec_Ini.Value & "','" & txtFec_Fin & "'"
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX1.Columns("Ser_Cheque").Width = 500
GridEX1.Columns("Num_Cheque").Width = 1500
GridEX1.Columns("Fec_Transaccion").Width = 1500
GridEX1.Columns("Observaciones").Width = 5000
GridEX1.Columns("Fec_Transaccion").Caption = "F/Anulacion"
GridEX1.Columns("Ser_Cheque").Caption = "Serie"
GridEX1.Columns("Num_Cheque").Caption = "Numero de Cheque"
GridEX1.Columns("Observaciones").Caption = "Observaciones"

Exit Sub
ErrBuscar:
    MsgBox err.Description, vbCritical, "Busqueda"
End Sub



Private Sub LimpiarDatos()
    Me.txtSer_Cheque = ""
    Me.txtNum_Cheque = ""
    Me.dtpFecha.Value = Date
    Me.txtObservacion.Text = ""
    Me.txtSer_Cheque.Enabled = True
    Me.txtNum_Cheque.Enabled = True
End Sub


Private Sub CargarDatos()
    Me.txtSer_Cheque = GridEX1.Value(GridEX1.Columns("SER_CHEQUE").Index)
    Me.txtNum_Cheque = GridEX1.Value(GridEX1.Columns("NUM_CHEQUE").Index)
    Me.dtpFecha.Value = GridEX1.Value(GridEX1.Columns("FEC_TRANSACCION").Index)
    Me.txtObservacion.Text = GridEX1.Value(GridEX1.Columns("OBSERVACIONES").Index)
End Sub

Private Sub grabar()
On Error GoTo errx
Dim sSQl As String
sSQl = "FI_MAN_CHEQUES_ANULADOS '$','$','$','$','$','$','$','$','$' "
sSQl = VBsprintf(sSQl, sAccion, TxtCod_Banco, TxtSec_Cuenta_Banco, TxtSec_Chequera, txtSer_Cheque, txtNum_Cheque, dtpFecha, txtObservacion, sAnoPeriodoContableVigente)
ExecuteCommandSQL cCONNECT, sSQl
Me.fraMant.Visible = False
Buscar

Exit Sub
errx:
    Aviso err.Description, 3
End Sub

Private Sub txtSer_Cheque_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If txtSer_Cheque.Text <> "" Then
            txtSer_Cheque = StrZero(txtSer_Cheque, 3)
        End If
        txtNum_Cheque.SetFocus
    End If
End Sub
