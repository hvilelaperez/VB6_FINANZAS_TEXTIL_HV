VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form Frm_Control_Cheques 
   Caption         =   "Control De Cheques"
   ClientHeight    =   7725
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12255
   LinkTopic       =   "Form1"
   ScaleHeight     =   7725
   ScaleWidth      =   12255
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   510
      Left            =   7200
      TabIndex        =   10
      Top             =   7200
      Width           =   4995
      _ExtentX        =   8811
      _ExtentY        =   900
      Custom          =   $"Frm_Control_Cheques.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame2 
      Height          =   1455
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   12135
      Begin VB.OptionButton optConciliados 
         Caption         =   "Cobrados"
         Height          =   255
         Left            =   5760
         TabIndex        =   27
         Top             =   1095
         Width           =   1455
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
         Left            =   3705
         TabIndex        =   26
         Top             =   1005
         Width           =   1935
      End
      Begin VB.Frame Fra_Fecha 
         BorderStyle     =   0  'None
         Height          =   495
         Left            =   6960
         TabIndex        =   17
         Top             =   120
         Width           =   4815
         Begin MSComCtl2.DTPicker Dtinicio 
            Height          =   300
            Left            =   1080
            TabIndex        =   19
            Top             =   200
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   529
            _Version        =   393216
            Format          =   23986177
            CurrentDate     =   38716
         End
         Begin MSComCtl2.DTPicker DtFin 
            Height          =   300
            Left            =   3360
            TabIndex        =   21
            Top             =   195
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   529
            _Version        =   393216
            Format          =   23986177
            CurrentDate     =   38716
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "FechaFin"
            Height          =   195
            Left            =   2520
            TabIndex        =   20
            Top             =   240
            Width           =   660
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "FechaInicio"
            Height          =   195
            Left            =   120
            TabIndex        =   18
            Top             =   240
            Width           =   825
         End
      End
      Begin VB.OptionButton Option2 
         Caption         =   "Por Conciliar"
         Height          =   255
         Left            =   5760
         TabIndex        =   16
         Top             =   840
         Width           =   1455
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Por Entregar"
         Height          =   255
         Left            =   5760
         TabIndex        =   15
         Top             =   600
         Width           =   1455
      End
      Begin VB.OptionButton Emitidos 
         Caption         =   "Emitidos"
         Height          =   255
         Left            =   5760
         TabIndex        =   14
         Top             =   360
         Value           =   -1  'True
         Width           =   1215
      End
      Begin VB.TextBox TxtSec_Cuenta_Banco 
         Height          =   285
         Left            =   1320
         TabIndex        =   3
         Top             =   600
         Width           =   855
      End
      Begin VB.TextBox TxtCod_Cuenta 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2160
         TabIndex        =   4
         Top             =   600
         Width           =   3495
      End
      Begin VB.TextBox TxtSec_Chequera 
         Height          =   285
         Left            =   1320
         TabIndex        =   5
         Top             =   960
         Width           =   855
      End
      Begin VB.TextBox TxtSerie 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2160
         TabIndex        =   6
         Top             =   960
         Width           =   735
      End
      Begin VB.TextBox TxtCod_Banco 
         Height          =   285
         Left            =   1320
         TabIndex        =   1
         Top             =   240
         Width           =   855
      End
      Begin VB.TextBox TxtDes_Banco 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2160
         TabIndex        =   2
         Top             =   240
         Width           =   3495
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   495
         Left            =   10800
         TabIndex        =   9
         Top             =   840
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   873
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta"
         Height          =   195
         Left            =   120
         TabIndex        =   13
         Top             =   600
         Width           =   510
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Chequera"
         Height          =   195
         Left            =   120
         TabIndex        =   12
         Top             =   960
         Width           =   690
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
         TabIndex        =   11
         Top             =   240
         Width           =   555
      End
   End
   Begin VB.Frame Frame1 
      Height          =   5775
      Left            =   0
      TabIndex        =   0
      Top             =   1440
      Width           =   12255
      Begin VB.Frame Frame3 
         Caption         =   "Entregar Cheque"
         Height          =   1935
         Left            =   4440
         TabIndex        =   22
         Top             =   2400
         Visible         =   0   'False
         Width           =   3735
         Begin FunctionsButtons.FunctButt FunctButt3 
            Height          =   510
            Left            =   480
            TabIndex        =   25
            Top             =   1200
            Width           =   2460
            _ExtentX        =   4339
            _ExtentY        =   900
            Custom          =   $"Frm_Control_Cheques.frx":0146
            Orientacion     =   0
            Style           =   0
            Language        =   0
            TypeImageList   =   0
            ControlWidth    =   1155
            ControlHeigth   =   490
            ControlSeparator=   110
         End
         Begin MSComCtl2.DTPicker DTPicker1 
            Height          =   300
            Left            =   1440
            TabIndex        =   23
            Top             =   480
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   529
            _Version        =   393216
            Format          =   23986177
            CurrentDate     =   38716
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Fecha"
            Height          =   195
            Left            =   720
            TabIndex        =   24
            Top             =   480
            Width           =   450
         End
      End
      Begin GridEX20.GridEX GridEX1 
         Height          =   5535
         Left            =   60
         TabIndex        =   8
         Top             =   120
         Width           =   12135
         _ExtentX        =   21405
         _ExtentY        =   9763
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm_Control_Cheques.frx":01D0
         Column(2)       =   "Frm_Control_Cheques.frx":0298
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Control_Cheques.frx":033C
         FormatStyle(2)  =   "Frm_Control_Cheques.frx":0474
         FormatStyle(3)  =   "Frm_Control_Cheques.frx":0524
         FormatStyle(4)  =   "Frm_Control_Cheques.frx":05D8
         FormatStyle(5)  =   "Frm_Control_Cheques.frx":06B0
         FormatStyle(6)  =   "Frm_Control_Cheques.frx":0768
         ImageCount      =   0
         PrinterProperties=   "Frm_Control_Cheques.frx":0848
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   870
      Top             =   7290
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_Control_Cheques"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Public Sopcion As String
Public strSQL As String
Public stipo As String
Public Rst As New ADODB.Recordset


Private Sub Emitidos_Click()
Fra_Fecha.Visible = True
Sopcion = "1"
stipo = "Emitidos"
End Sub

Private Sub Form_Load()
DtFin.Value = Date
Dtinicio.Value = Date
DTPicker1.Value = Date
Sopcion = "1"
stipo = "Emitidos"
FunctButt2.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)

End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Buscar
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "IMPRIMIR"
    If GridEX1.RowCount = 0 Then Exit Sub
    REPORTE
Case "ENTREGAR"
    If GridEX1.RowCount = 0 Then Exit Sub
        Frame3.Visible = True
Case "REVERTIR"
    If GridEX1.RowCount = 0 Then Exit Sub
    Revertir
Case "SALIR"
    Unload Me

End Select
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "GRABAR"
       Grabar
Case "SALIR"
    Frame3.Visible = False
End Select
End Sub

Private Sub GridEX1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
If GridEX1.Columns("Sel.").Index = ColIndex Then
    Cancel = False
Else
    Cancel = True
End If

End Sub

Private Sub optConciliados_Click()
Fra_Fecha.Visible = True
Sopcion = "4"
stipo = "Cobrados"
End Sub

Private Sub Option1_Click()
Fra_Fecha.Visible = False
Sopcion = "2"
stipo = "Por Entregar"
End Sub

Private Sub Option2_Click()
Fra_Fecha.Visible = False
Sopcion = "3"
stipo = "Por Conciliar"
End Sub

Private Sub TxtCod_Banco_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call BUSCA_BANCO(1)
End If

End Sub
Sub BUSCA_BANCO(ByVal Tipo As String)
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

Set oTipo.oPARENT = Me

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
    txtCod_Banco.Text = Codigo
    TxtDes_Banco.Text = Descripcion
    Codigo = "": Descripcion = "": TipoAdd = ""
    TxtSec_Cuenta_Banco.SetFocus
End If
Unload oTipo
Set oTipo = Nothing
Set rs = Nothing
End Sub


Private Sub TxtSec_Chequera_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Busca_Chequera(1)
End If
End Sub

Sub Busca_Chequera(ByVal Tipo As String)
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

Set oTipo.oPARENT = Me

'If tipo = "1" Then
oTipo.SQuery = "exec Fi_Muestra_Bancos_Cuentas_Chequeras '" & Trim(txtCod_Banco.Text) & "','" & Trim(TxtSec_Cuenta_Banco.Text) & "'"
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
    txtSec_Chequera.Text = Trim(Codigo)
    TxtSerie.Text = Trim(Descripcion)
    'TxtUlt_Numero.Text = Trim(TipoAdd)
    Codigo = "": Descripcion = "": TipoAdd = ""
    txtSec_Chequera.SetFocus
End If
Unload oTipo
Set oTipo = Nothing
Set rs = Nothing
End Sub

Private Sub TxtSec_Cuenta_Banco_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Busca_Secuencia(1)
End If
End Sub

Sub Busca_Secuencia(ByVal Tipo As String)
Dim oTipo As New frmBusqGeneral3
Dim rs As New ADODB.Recordset

Set oTipo.oPARENT = Me

'If tipo = "1" Then
oTipo.SQuery = "exec Fi_Muestra_Bancos_Cuentas '" & Trim(txtCod_Banco.Text) & "'"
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
    txtCod_Cuenta.Text = Trim(Descripcion)
    Codigo = "": Descripcion = "": TipoAdd = ""
    txtSec_Chequera.SetFocus
End If
Unload oTipo
Set oTipo = Nothing
Set rs = Nothing
End Sub


Sub Buscar()
On Error GoTo ErrBuscar
strSQL = "Fi_Muestra_Cheques '" & Sopcion & "','" & Trim(txtCod_Banco.Text) & "','" & Trim(TxtSec_Cuenta_Banco.Text) & "','" & Trim(txtSec_Chequera.Text) & "','" & Dtinicio & "','" & DtFin & "'"

Set Rst = CargarRecordSetDesconectado(strSQL, cCONNECT)

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)

GridEX1.FrozenColumns = 7

GridEX1.Columns("ser_cheque").Width = 500
GridEX1.Columns("ser_cheque").Caption = "Serie"

GridEX1.Columns("num_cheque").Width = 1800
GridEX1.Columns("num_cheque").Caption = "Numero"

GridEX1.Columns("Fec_Operacion").Width = 1300
GridEX1.Columns("Fec_Operacion").Caption = "FecOperacion"

GridEX1.Columns("Fec_CobroPrevista").Width = 1300
GridEX1.Columns("Fec_CobroPrevista").Caption = "FecCobroPrevista"

GridEX1.Columns("Sec_Operacion").Width = 500
GridEX1.Columns("Sec_Operacion").Caption = "Sec"

GridEX1.Columns("Anexo").Width = 1000
GridEX1.Columns("Anexo").Caption = "Anexo"

GridEX1.Columns("Anexo_Contable").Width = 2500
GridEX1.Columns("Anexo_Contable").Caption = "Descripcion"


GridEX1.Columns("Cod_Moneda").Width = 800
GridEX1.Columns("Cod_Moneda").Caption = "Moneda"


GridEX1.Columns("Glosa_Emision_Cheque").Width = 3000
GridEX1.Columns("Glosa_Emision_Cheque").Caption = "Glosa Emision Cheque"

GridEX1.Columns("Importe").Width = 1000
GridEX1.Columns("Importe").Caption = "Importe"



GridEX1.Columns("Glosa_Adicional").Width = 2000
GridEX1.Columns("Glosa_Adicional").Caption = "Glosa Adicional"


GridEX1.Columns("Importe").Width = 1000
GridEX1.Columns("Importe").Caption = "Importe"


GridEX1.Columns("Num_Transaccion").Width = 1000
GridEX1.Columns("Num_Transaccion").Caption = "NºTransaccion"


GridEX1.Columns("fec_entrega_cheque").Width = 1000
GridEX1.Columns("fec_entrega_cheque").Caption = "Fentrega cheque"


GridEX1.Columns("SEL.").ColumnType = jgexCheckBox
GridEX1.Columns("SEL.").Visible = True
GridEX1.Columns("SEL.").EditType = jgexEditCheckBox
GridEX1.Columns("SEL.").Width = 500

Exit Sub
ErrBuscar:
    MsgBox err.Description, vbCritical, "Busqueda"
End Sub



Sub Revertir()
On Error GoTo errActualiza
If GridEX1.RowCount = 0 Then Exit Sub
GridEX1.Row = 1
For i = 1 To Me.GridEX1.RowCount
    If GridEX1.Value(GridEX1.Columns("SEL.").Index) <> 0 Then
        strSQL = "FI_Revierte_Fecha_Entrega_Cheque   " & Val(GridEX1.Value(GridEX1.Columns("num_transaccion").Index)) & ""
        ExecuteCommandSQL cCONNECT, strSQL
    End If
    GridEX1.MoveNext
Next
Call Buscar
GridEX1.Row = vFila
Frame3.Visible = False
Exit Sub
errActualiza:
    MsgBox err.Description, vbCritical, "Actualiza"
End Sub


Sub Grabar()
On Error GoTo errActualiza
If GridEX1.RowCount = 0 Then Exit Sub
GridEX1.Row = 1
For i = 1 To Me.GridEX1.RowCount
    If GridEX1.Value(GridEX1.Columns("SEL.").Index) <> 0 Then
        strSQL = " FI_Actualiza_Fecha_Entrega_Cheque  " & Val(GridEX1.Value(GridEX1.Columns("num_transaccion").Index)) & ",'" & vusu & "','" & DTPicker1 & "'"
        ExecuteCommandSQL cCONNECT, strSQL
    End If
    GridEX1.MoveNext
Next
Call Buscar
GridEX1.Row = vFila
Frame3.Visible = False
Exit Sub
errActualiza:
    MsgBox err.Description, vbCritical, "Actualiza"
End Sub

Sub Grabar1()
On Error GoTo errActualiza
If GridEX1.RowCount = 0 Then Exit Sub
GridEX1.Row = 1
For i = 1 To Me.GridEX1.RowCount
    If GridEX1.Value(GridEX1.Columns("SEL.").Index) <> 0 Then
        
        strSQL = "FI_Revierte_Fecha_Entrega_Cheque    " & Val(GridEX1.Value(GridEX1.Columns("num_transaccion").Index)) & ""
        ExecuteCommandSQL cCONNECT, strSQL
    End If
    GridEX1.MoveNext
Next
Call Buscar
GridEX1.Row = vFila
Frame3.Visible = False
Exit Sub
errActualiza:
    MsgBox err.Description, vbCritical, "Actualiza"
End Sub





Sub REPORTE()
Dim oo As Object
Dim Ruta As String
On Error GoTo errReporte
If Option1 Then
    Ruta = vRuta & "\ChequesPendientesEntrega.XLT"
Else
    Ruta = vRuta & "\ControlCheques.XLT"
End If
Set oo = CreateObject("excel.application")
oo.Workbooks.Open Ruta
oo.Visible = True
oo.DisplayAlerts = False
oo.Run "Reporte", strSQL, stipo, cCONNECT
'oo.Workbooks.Close(SaveChanges:=False)
Set oo = Nothing
Exit Sub
errReporte:
    MsgBox err.Description, vbCritical, "Emision Cheques"
End Sub


Private Sub ChkSeleccionar_Click()
'GridEX1.Row = 1
Rst.MoveFirst
GridEX1.MoveFirst

For i = 1 To Rst.RecordCount
    If ChkSeleccionar.Value = "1" Then
        GridEX1.Value(GridEX1.Columns("Sel.").Index) = "1"
    Else
        GridEX1.Value(GridEX1.Columns("Sel.").Index) = "0"
    End If
    Rst.MoveNext
    GridEX1.MoveNext
    'GridEX1.MoveNext
Next
'GridEX1.Row = 1
End Sub

