VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{144A86C7-1AF0-44BA-9AA8-AF3AAF6043B8}#1.0#0"; "NumBox.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form frmDocumAutorizxGenerar 
   Caption         =   "Documentos Autorizados por Pagar"
   ClientHeight    =   9075
   ClientLeft      =   1200
   ClientTop       =   1410
   ClientWidth     =   13590
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9075
   ScaleWidth      =   13590
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraAplicacion 
      Caption         =   "Aplicación de Documentos"
      Height          =   1980
      Left            =   4140
      TabIndex        =   22
      Top             =   5580
      Visible         =   0   'False
      Width           =   5205
      Begin VB.TextBox txtConcepto_Cod 
         Height          =   285
         Left            =   1245
         MaxLength       =   4
         TabIndex        =   24
         Top             =   825
         Width           =   825
      End
      Begin VB.TextBox txtConcepto_Des 
         Height          =   285
         Left            =   2085
         TabIndex        =   25
         Top             =   825
         Width           =   2865
      End
      Begin VB.TextBox txtNum_Transaccion 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1290
         TabIndex        =   23
         Text            =   "0"
         Top             =   330
         Width           =   1185
      End
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   510
         Left            =   1365
         TabIndex        =   27
         Top             =   1275
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmDocumAutorizxPagar.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label5 
         Caption         =   "Concepto  :"
         Height          =   255
         Left            =   165
         TabIndex        =   32
         Top             =   825
         Width           =   855
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Transacción :"
         Height          =   195
         Left            =   135
         TabIndex        =   26
         Top             =   375
         Width           =   975
      End
   End
   Begin VB.Frame fraCanjedeServicios 
      Caption         =   "Asociar Canje de Servicios"
      Height          =   1620
      Left            =   4380
      TabIndex        =   16
      Top             =   3765
      Visible         =   0   'False
      Width           =   4800
      Begin VB.TextBox txtSecuencia 
         Height          =   285
         Left            =   3420
         TabIndex        =   17
         Top             =   315
         Width           =   750
      End
      Begin NumBoxProject.NumBox inpFec_Emi 
         Height          =   285
         Left            =   1185
         TabIndex        =   18
         Top             =   300
         Width           =   1380
         _ExtentX        =   2434
         _ExtentY        =   503
         TypeVal         =   3
         Mask            =   "99/99/9999"
         Formato         =   "dd/MM/yyyy"
         AllowedMask     =   -1
         MaskLen         =   10
         Aling           =   2
         Text            =   ""
         CanEmpty        =   -1
         ShowError       =   0
         Locked          =   0   'False
         Enabled         =   -1  'True
         BackColor       =   -2147483633
         ForeColor       =   -2147483630
         DecimalNumber   =   0
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   1155
         TabIndex        =   21
         Top             =   840
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmDocumAutorizxPagar.frx":00AC
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         Caption         =   "Sec. :"
         Height          =   195
         Left            =   2775
         TabIndex        =   20
         Top             =   345
         Width           =   420
      End
      Begin VB.Label Label2 
         Caption         =   "Fecha"
         Height          =   255
         Left            =   540
         TabIndex        =   19
         Top             =   330
         Width           =   525
      End
   End
   Begin VB.Frame FraBuscar 
      Caption         =   "Argumentos de Búsqueda"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1980
      Left            =   75
      TabIndex        =   1
      Top             =   0
      Width           =   13440
      Begin VB.CheckBox chkExcluyeDetracciones 
         Caption         =   "Excluye Detracciones"
         Height          =   210
         Left            =   8460
         TabIndex        =   31
         Top             =   345
         Width           =   2220
      End
      Begin VB.CheckBox ChkSeleccionar 
         Alignment       =   1  'Right Justify
         Caption         =   "Selecionar Todos"
         Height          =   255
         Left            =   4125
         TabIndex        =   30
         Top             =   1575
         Width           =   1935
      End
      Begin VB.TextBox txtNum_Paquete 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1935
         TabIndex        =   29
         Top             =   1545
         Width           =   720
      End
      Begin VB.OptionButton optPaquete 
         Caption         =   "Por Paquete de Deposito Efectuado"
         Height          =   420
         Left            =   210
         TabIndex        =   28
         Top             =   1470
         Width           =   1710
      End
      Begin VB.TextBox Txtcod_Area 
         Height          =   285
         Left            =   7695
         TabIndex        =   14
         Top             =   1095
         Width           =   495
      End
      Begin VB.TextBox TxtDes_Area 
         Height          =   285
         Left            =   8295
         TabIndex        =   13
         Top             =   1095
         Width           =   3315
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Fecha Autorización"
         Height          =   285
         Left            =   180
         TabIndex        =   10
         Top             =   1050
         Width           =   1725
      End
      Begin VB.OptionButton optProveedor 
         Caption         =   "Proveedor/Grupo"
         Height          =   285
         Left            =   180
         TabIndex        =   9
         Top             =   300
         Value           =   -1  'True
         Width           =   1725
      End
      Begin VB.TextBox txtCod_TipAne 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1950
         MaxLength       =   2
         TabIndex        =   4
         Top             =   315
         Width           =   360
      End
      Begin VB.TextBox txtDes_Anexo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2940
         MaxLength       =   30
         TabIndex        =   3
         Top             =   315
         Width           =   5235
      End
      Begin VB.TextBox txtCod_Anexo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2325
         MaxLength       =   4
         TabIndex        =   2
         Top             =   315
         Width           =   600
      End
      Begin FunctionsButtons.FunctButt FunctBuscar 
         Height          =   435
         Left            =   12105
         TabIndex        =   5
         Top             =   315
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   767
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   430
         ControlSeparator=   110
      End
      Begin MSComCtl2.DTPicker DtFecVencimiento 
         Height          =   315
         Left            =   4335
         TabIndex        =   6
         Top             =   675
         Width           =   2025
         _ExtentX        =   3572
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   120651777
         CurrentDate     =   37543
      End
      Begin MSComCtl2.DTPicker dtpFecIni_Autorizacion 
         Height          =   315
         Left            =   1950
         TabIndex        =   11
         Top             =   1095
         Width           =   2025
         _ExtentX        =   3572
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   120651777
         CurrentDate     =   37543
      End
      Begin MSComCtl2.DTPicker dtpFecFin_Autorizacion 
         Height          =   315
         Left            =   4095
         TabIndex        =   12
         Top             =   1095
         Width           =   2025
         _ExtentX        =   3572
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   120651777
         CurrentDate     =   37543
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Area Responsable"
         Height          =   195
         Left            =   6240
         TabIndex        =   15
         Top             =   1125
         Width           =   1305
      End
      Begin VB.Label Label9 
         Caption         =   "Maxima Fecha de Vencimiento:"
         Height          =   225
         Left            =   1950
         TabIndex        =   7
         Top             =   675
         Width           =   2355
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   6150
      Left            =   12240
      TabIndex        =   0
      Top             =   2040
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   10583
      Custom          =   $"frmDocumAutorizxPagar.frx":013F
      Orientacion     =   1
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   650
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6975
      Left            =   75
      TabIndex        =   8
      Top             =   2040
      Width           =   12090
      _ExtentX        =   21325
      _ExtentY        =   12303
      Version         =   "2.0"
      HoldSortSettings=   -1  'True
      DefaultGroupMode=   1
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      GroupByBoxVisible=   0   'False
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmDocumAutorizxPagar.frx":043F
      Column(2)       =   "frmDocumAutorizxPagar.frx":0507
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmDocumAutorizxPagar.frx":05AB
      FormatStyle(2)  =   "frmDocumAutorizxPagar.frx":06E3
      FormatStyle(3)  =   "frmDocumAutorizxPagar.frx":0793
      FormatStyle(4)  =   "frmDocumAutorizxPagar.frx":0847
      FormatStyle(5)  =   "frmDocumAutorizxPagar.frx":091F
      FormatStyle(6)  =   "frmDocumAutorizxPagar.frx":09D7
      FormatStyle(7)  =   "frmDocumAutorizxPagar.frx":0AB7
      FormatStyle(8)  =   "frmDocumAutorizxPagar.frx":0B63
      ImageCount      =   0
      PrinterProperties=   "frmDocumAutorizxPagar.frx":0C13
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   12510
      Top             =   8325
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmDocumAutorizxGenerar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Codigo, DESCRIPCION As String, TipoAdd As String

Dim bClickColSelec As Boolean
Dim bCargaGRid As Boolean
Dim bCancelarDoc  As Boolean
Dim bRevertirCancelDoc As Boolean
Dim bRevertirAutorizacion As Boolean

Dim strSQL As String, sCod_TipAnex As String, sCod_Anxo As String, _
    sProveedor As String, sFlag_Moneda As String
Public sOpcion As String
Dim sSQlBuscar As String
Dim sTipoDocAutorizar As String
Dim Rst As ADODB.Recordset

Private Sub Form_Load()
    Dim sSeguridad As String
    
    sOpcion = "1"
    DtFecVencimiento.Value = ""
    dtpFecIni_Autorizacion.Value = Date - 7
    dtpFecFin_Autorizacion.Value = Date
    
    sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
    FunctButt1.FunctionsUser = sSeguridad
    
    iLanguage = CInt(GetSetting("Visuales", "Settings", "Language", "1"))
            
    CargarTipoDocumentoaAutorizar
    txtCod_TipAne.Text = DevuelveCampo("select cod_tipanex from CN_TipoAnexoContable where flg_default = '*'", cCONNECT)
    
    If InStr(sSeguridad, "GENERARPAGOS") <> 0 Or InStr(sSeguridad, "ANULAUTDETRACC") <> 0 Then
        GridEX1.AllowEdit = True
    Else
        GridEX1.AllowEdit = False
    End If
    
End Sub

Private Sub Form_Unload(Cancel As Integer)
If Not oMDIParent Is Nothing Then oMDIParent.DropWindowList Me.Tag
End Sub

Private Sub FunctBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "BUSCAR"
            Buscar
    End Select
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim oRow As JSRowData
    Select Case ActionName
    Case "GENERARPAGOS"
        If GridEX1.RowCount > 0 Then
            Load frmDatosGenerarPago
            Set frmDatosGenerarPago.oParent = Me
            frmDatosGenerarPago.txtCod_Banco_Externo.Text = DevuelveCampo("SELECT Cod_Banco_Default FROM CN_ANEXOSCONTABLES WHERE COD_TIPANEX ='" & GridEX1.Value(GridEX1.Columns("COD_TIPANEX").Index) & "' AND COD_ANXO = '" & GridEX1.Value(GridEX1.Columns("COD_ANXO").Index) & "'", cCONNECT)
            frmDatosGenerarPago.sCod_TipAnex = sCod_TipAnex
            frmDatosGenerarPago.sCod_Anxo = sCod_Anxo
            frmDatosGenerarPago.txtBeneficiario = sProveedor
            frmDatosGenerarPago.sFlag_Moneda = sFlag_Moneda
            frmDatosGenerarPago.txtGlosa = "CANCELACION BANCOS"
            If optPaquete Then
                frmDatosGenerarPago.dNum_Paquete_Detracciones = txtNum_Paquete.Text
            End If
            If RTrim(frmDatosGenerarPago.txtCod_Banco_Externo.Text) <> "" Then
                frmDatosGenerarPago.txtNom_Banco_Externo.Text = DevuelveCampo("SELECT DES_BANCO_EXTERNO FROM TG_BANCO_EXTERNO WHERE COD_BANCO_EXTERNO ='" & frmDatosGenerarPago.txtCod_Banco_Externo.Text & "'", cCONNECT)
                frmDatosGenerarPago.txtSec_CtaCte_Externo.Clear
                frmDatosGenerarPago.txtSec_CtaCte_Externo.AddItem RTrim(DevuelveCampo("SELECT Sec_CtaCte_Default FROM CN_ANEXOSCONTABLES WHERE COD_TIPANEX ='" & GridEX1.Value(GridEX1.Columns("COD_TIPANEX").Index) & "' AND COD_ANXO = '" & GridEX1.Value(GridEX1.Columns("COD_ANXO").Index) & "'", cCONNECT))
                frmDatosGenerarPago.txtSec_CtaCte_Externo.AddItem RTrim(DevuelveCampo("SELECT Sec_CtaCte_Default_Soles FROM CN_ANEXOSCONTABLES WHERE COD_TIPANEX ='" & GridEX1.Value(GridEX1.Columns("COD_TIPANEX").Index) & "' AND COD_ANXO = '" & GridEX1.Value(GridEX1.Columns("COD_ANXO").Index) & "'", cCONNECT))
                frmDatosGenerarPago.txtSec_CtaCte_Externo.AddItem RTrim(DevuelveCampo("SELECT Sec_CtaCte_Default_Otros FROM CN_ANEXOSCONTABLES WHERE COD_TIPANEX ='" & GridEX1.Value(GridEX1.Columns("COD_TIPANEX").Index) & "' AND COD_ANXO = '" & GridEX1.Value(GridEX1.Columns("COD_ANXO").Index) & "'", cCONNECT))
            End If
            frmDatosGenerarPago.Show vbModal
            Set frmDatosGenerarPago = Nothing
        End If
    Case "ELIMAUTCEN"
        If GridEX1.RowCount > 0 Then
            Set oRow = GridEX1.GetRowData(GridEX1.Row)
            If oRow.RowType = jgexRowTypeRecord Then
                EliminaAutorizacionCentral
            End If
        End If
    Case "ANULARAUTORIZACION"
        If GridEX1.RowCount > 0 Then
            Set oRow = GridEX1.GetRowData(GridEX1.Row)
            If oRow.RowType = jgexRowTypeRecord Then
                AnularAutorizacion "N"
            End If
        End If
    Case "IMPRIMIR"
        Reporte
    Case "ASOCIARCANJE"
        inpFec_Emi.Text = ""
        txtSecuencia.Text = ""
        Me.fraCanjedeServicios.Visible = True
    Case "APLICAR"
        Me.fraAplicacion.Visible = True
    Case "ANULAUTDETRACC"
        If GridEX1.RowCount > 0 Then
            Set oRow = GridEX1.GetRowData(GridEX1.Row)
            If oRow.RowType = jgexRowTypeRecord Then
                AnularAutorizacion "S"
            End If
        End If
    Case "SALIR"
        Unload Me
    End Select
End Sub

Private Sub optDocCancelados_Click()
    GridEX1.ClearFields
    
    If bCancelarDoc Then
        FunctButt1.ChangeProperty "ENABLED", 0, False
    Else
        FunctButt1.ChangeProperty "ENABLED", 0, False
    End If
    
    If bRevertirCancelDoc Then
       FunctButt1.ChangeProperty "ENABLED", 1, True
    Else
       FunctButt1.ChangeProperty "ENABLED", 1, False
    End If

    If bRevertirAutorizacion Then
        FunctButt1.ChangeProperty "ENABLED", 2, False
    Else
        FunctButt1.ChangeProperty "ENABLED", 2, False
    End If
End Sub

Private Sub optPorCancelar_Click()
    GridEX1.ClearFields
    
    If bCancelarDoc Then
        FunctButt1.ChangeProperty "ENABLED", 0, True
    Else
        FunctButt1.ChangeProperty "ENABLED", 0, False
    End If
    
    If bRevertirCancelDoc Then
       FunctButt1.ChangeProperty "ENABLED", 1, False
    Else
       FunctButt1.ChangeProperty "ENABLED", 1, False
    End If
        
    If bRevertirAutorizacion Then
        FunctButt1.ChangeProperty "ENABLED", 2, True
    Else
        FunctButt1.ChangeProperty "ENABLED", 2, False
    End If
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "GRABAR"
            AsociarCanje
        Case "CANCELAR"
            Me.fraCanjedeServicios.Visible = False
    End Select
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "APLICAR"
            Aplicar
        Case "CANCELAR"
            Me.fraAplicacion.Visible = False
    End Select
        
End Sub

Private Sub inpFec_Emi_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtSecuencia.SetFocus
    End If
End Sub

Private Sub optDetraccionesDepositadas_Click()
  sOpcion = "4"
End Sub

Private Sub Option1_Click()
    sOpcion = "3"
End Sub

Private Sub Option5_Click()
    
End Sub

Private Sub optPaquete_Click()
    sOpcion = "5"
    If Me.Visible Then
        txtNum_Paquete.SetFocus
    End If
End Sub

Private Sub optProveedor_Click()
    sOpcion = "1"
End Sub

Private Sub txtCod_Anexo_KeyPress(KeyAscii As Integer)
    GridEX1.ClearFields
    If KeyAscii = vbKeyReturn Then
        If Trim(txtCod_Anexo.Text) <> "" Then
            Call BUSCA_ANEXO(1, 1)
        End If
    End If
End Sub

Private Sub txtCod_TipAne_KeyPress(KeyAscii As Integer)
    GridEX1.ClearFields
    If KeyAscii = vbKeyReturn Then
        If Trim(txtCod_TipAne.Text) <> "" Then
            Call BUSCA_TIPO_ANEXO(1, 1)
        Else
            Call BUSCA_TIPO_ANEXO(2, 1)
        End If
    End If
End Sub

Private Sub txtDes_Anexo_KeyPress(KeyAscii As Integer)
    GridEX1.ClearFields
    If KeyAscii = vbKeyReturn Then
        If Trim(txtDes_Anexo.Text) <> "" Then
            If Len(Trim(txtDes_Anexo)) > 2 Then
                Call BUSCA_ANEXO(2, 1)
            Else
                Aviso "Debe ingresar al menos 3 caracteres del Nombre requerido", 1
                Exit Sub
            End If
        Else
            Aviso "Debe ingresar al menos 3 caracteres del Nombre requerido", 1
            Exit Sub
        End If
    End If
End Sub

Sub BUSCA_TIPO_ANEXO(Tipo As Integer, Ubic As Integer)
    Select Case Tipo
        Case 1:
                If Ubic = 1 Then
                    strSQL = "SELECT DES_TIPANEX FROM CN_TipoAnexoContable WHERE COD_TIPANEX = '" & txtCod_TipAne.Text & "'"
                    txtCod_Anexo.SetFocus
                Else
                End If
        Case 2:
                Dim oTipo As New frmBusqGeneral
                Dim Rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                If Ubic = 1 Then
                    oTipo.SQuery = "SELECT COD_TIPANEX as Código, DES_TIPANEX as Descripción FROM CN_TipoAnexoContable "
                Else
                End If
                oTipo.CARGAR_DATOS
                oTipo.Show 1
                If Codigo <> "" Then
                    If Ubic = 1 Then
                        txtCod_TipAne.Text = Trim(Codigo)
                        txtCod_Anexo.SetFocus
                    Else
                    End If
                End If
                Set oTipo = Nothing
                Set Rs = Nothing
                
    End Select
End Sub


Sub BUSCA_ANEXO(Tipo As Integer, Ubic As Integer)
Dim iLen As Integer
    Select Case Tipo
        Case 1:
                If Ubic = 1 Then
                    strSQL = "SELECT MIN(DATALENGTH(COD_ANXO)) FROM CN_AnexosContables"
                    iLen = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
                    txtCod_Anexo.Text = Right(Repl("0", iLen) & txtCod_Anexo, iLen)
                    
                     strSQL = "SELECT Des_Anexo FROM CN_AnexosContables WHERE Cod_TipAnEX = '" & txtCod_TipAne.Text & "' AND Cod_Anxo = '" & txtCod_Anexo.Text & "'"
                     txtDes_Anexo.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                     FunctBuscar.SetFocus
                Else
                End If
        Case 2:
                Dim oTipo As New frmBusqGeneral
                Dim Rs As New ADODB.Recordset
                Set oTipo.oParent = Me
                If Ubic = 1 Then
                    oTipo.SQuery = "SELECT Cod_Anxo as Código, Des_Anexo as Descripción FROM CN_AnexosContables WHERE Cod_TipAnEX = '" & txtCod_TipAne.Text & "' AND Des_Anexo like '%" & Trim(txtDes_Anexo.Text) & "%'"
                Else
                End If
                oTipo.CARGAR_DATOS
                oTipo.Top = txtDes_Anexo.Top + txtDes_Anexo.Height
                oTipo.Left = txtDes_Anexo.Left
                oTipo.DGridLista.Columns(1).Width = 4000
                oTipo.Show 1
                If Codigo <> "" Then
                    If Ubic = 1 Then
                        txtCod_Anexo.Text = Trim(Codigo)
                        txtDes_Anexo.Text = Trim(DESCRIPCION)
                        FunctBuscar.SetFocus
                    Else
                    End If
                End If
                Set oTipo = Nothing
                Set Rs = Nothing
                
    End Select
End Sub



Public Function LPad(InString As String, _
                        NumChar As Integer, _
                        Optional Char As Variant) As String
                        
    Dim WithThisChar As String
    Dim StringChar As String
    Dim iIndex As Integer
    
    StringChar = ""
    WithThisChar = IIf(IsMissing(Char), Space$(1), Char)
    
    For iIndex = 1 To NumChar - Len(InString)
        StringChar = StringChar + WithThisChar
    Next
    
    LPad = StringChar + InString

End Function
Public Function RPad(ByVal InString As Variant, _
                        ByVal iNumChar As Integer, _
                        Optional Char As Variant) As String
                        
    Dim WithThisChar As String
    Dim StringChar As String
    Dim iIndex As Integer
    
    If IsNull(InString) Then
        InString = ""
    Else
        InString = CStr(InString)
    End If
    
    StringChar = ""
    WithThisChar = IIf(IsMissing(Char), Space$(1), Char)
    
    For iIndex = 1 To iNumChar - Len(InString)
        StringChar = StringChar + WithThisChar
    Next
    
    RPad = Left(InString + StringChar, iNumChar)

End Function


Function Repl(cCar As String, nVeces As Integer)
    Dim cTotal As String, i As Integer
    cTotal = ""
    For i = 1 To nVeces
      cTotal = cTotal + cCar
    Next i
    Repl = cTotal
End Function



Public Sub Buscar()
Dim oGroup As GridEX20.JSGroup
Dim oFormat As JSFormatStyle
Dim sTipAnexo As String
Dim sCodAnexo As String

If txtCod_Anexo.Text = "" Then
    sTipAnexo = ""
    sCodAnexo = ""
Else
    sTipAnexo = txtCod_TipAne.Text
    sCodAnexo = txtCod_Anexo.Text
End If


    sSQlBuscar = "SM_MUESTRA_DOCUMENTOS_AUTORIZADOS_POR_ENVIAR_AL_PAGO '$', '$', '$','$',$, '$' ,$ , $ , '$','$' , '$','$', '$' , '$'"
    sSQlBuscar = VBsprintf(sSQlBuscar, sTipoDocAutorizar, sOpcion, sTipAnexo, _
                            sCodAnexo, _
                            IIf(FixNulos(DtFecVencimiento.Value, vbString) = "", "NULL", Chr(39) & FixNulos(DtFecVencimiento.Value, vbString) & Chr(39)), _
                            "", _
                            IIf(FixNulos(dtpFecIni_Autorizacion.Value, vbString) = "", "NULL", Chr(39) & FixNulos(dtpFecIni_Autorizacion.Value, vbString) & Chr(39)), _
                            IIf(FixNulos(dtpFecFin_Autorizacion.Value, vbString) = "", "NULL", Chr(39) & FixNulos(dtpFecFin_Autorizacion.Value, vbString) & Chr(39)), _
                            Txtcod_Area.Text, ComputerName(), 0, "N", txtNum_Paquete.Text, IIf(chkExcluyeDetracciones.Value = "1", "S", "N"))
GridEX1.ClearFields
  

GridEX1.DefaultGroupMode = jgexDGMCollapsed


bCargaGRid = False
Set Rst = CargarRecordSetDesconectado(sSQlBuscar, cCONNECT)

Set GridEX1.ADORecordset = Rst ' CargarRecordSetDesconectado(sSQlBuscar, cCONNECT)

Set oGroup = GridEX1.Groups.Add(GridEX1.Columns("NOMBRE_PROVEEDOR").Index, jgexSortAscending)

MuestraSubTotales
GridEX1.BackColorRowGroup = &H80000005


'numMontoSolesAPagar.DecimalNumber = 2
'numMontoSolesAPagarProv.DecimalNumber = 2
'numMontoDolaresAPagar.DecimalNumber = 2
'numMontoDolaresAPagarProv.DecimalNumber = 2
'
'numSaldoDolares.DecimalNumber = 2
'numSaldoDolaresProv.DecimalNumber = 2
'numSaldoSoles.DecimalNumber = 2
'numSaldoSolesProv.DecimalNumber = 2
'numTotal.DecimalNumber = 2
'numTotalProv.DecimalNumber = 2

GridEX1.Columns("SEL.").ColumnType = jgexCheckBox
GridEX1.Columns("SEL.").Visible = True
GridEX1.Columns("SEL.").EditType = jgexEditCheckBox
GridEX1.Columns("SEL.").Width = 500

GridEX1.Columns("Nueva_Mod_Detrac").Width = 400


GridEX1.Columns("NUM_CORRE").Visible = False
GridEX1.Columns("COD_TIPANEX").Visible = False
GridEX1.Columns("COD_ANXO").Visible = False
'GridEX1.Columns("FEC_AUTORIZACION").Visible = False
GridEX1.Columns("COD_USUARIO_AUTORIZO").Visible = False
GridEX1.Columns("FLG_TIPMONDOC").Visible = False

GridEX1.Columns("NUM_CORRE").Width = 0
GridEX1.Columns("NUM_AUTORIZACION_PAGO").Width = 800
GridEX1.Columns("FECHA_AUTORIZACION").Width = 800


GridEX1.Columns("SECUENCIA").Width = 500
GridEX1.Columns("FECHA_AUTORIZACION").Width = 1000
GridEX1.Columns("FECHA_VENCIMIENTO").Width = 1000
GridEX1.Columns("FECHA_EMISION").Width = 1000
GridEX1.Columns("COD_TIPANEX").Width = 0
GridEX1.Columns("COD_ANXO").Width = 0
GridEX1.Columns("FLG_TIPMONDOC").Width = 0

GridEX1.Columns("NOMBRE_PROVEEDOR").Width = 0
GridEX1.Columns("FACTURA").Width = 2000

GridEX1.Columns("TOTAL").Width = 1200
GridEX1.Columns("SOLES_AUTORIZADOS").Width = 1200
GridEX1.Columns("DOLARES_AUTORIZADOS").Width = 1200
GridEX1.Columns("SOLES_SELECCIONADOS").Width = 1200
GridEX1.Columns("DOLARES_SELECCIONADOS").Width = 1200

GridEX1.Columns("SOLES_AUTORIZADOS").Format = "#######0.00"
GridEX1.Columns("DOLARES_AUTORIZADOS").Format = "#######0.00"
GridEX1.Columns("SOLES_SELECCIONADOS").Format = "#######0.00"
GridEX1.Columns("DOLARES_SELECCIONADOS").Format = "#######0.00"


If RTrim(txtCod_Anexo.Text) = "" Then
    GridEX1.DefaultGroupMode = jgexDGMCollapsed
    GridEX1.CollapseAll
Else
    GridEX1.DefaultGroupMode = jgexDGMExpanded
    GridEX1.ExpandAll
End If

If optPaquete.Value = True Then
    GridEX1.DefaultGroupMode = jgexDGMExpanded
    GridEX1.ExpandAll
End If

SetColores

GridEX1.ContinuousScroll = True

End Sub

Private Sub SetColores()
Dim fmtCon As JSFmtCondition

Set fmtCon = GridEX1.FmtConditions.Add(GridEX1.Columns("SEL.").Index, jgexEqual, -1)
    
    With GridEX1.FmtConditions
            .ApplyGroupCondition = True
            .ShowGroupConditionCount = True
            .GroupConditionCountTitle = "Documento(s) Seleccionado(s)"
            Set fmtCon = .GroupCondition
    End With
    fmtCon.SetCondition GridEX1.Columns("SEL.").Index, jgexEqual, -1
    fmtCon.FormatStyle.FontBold = True
    fmtCon.FormatStyle.BackColor = &HFFFFC0   '&HC0FFC0    ' &HC0E0FF    ' '&HC0FFFF
    
GridEX1.Columns("SOLES_AUTORIZADOS").CellStyle = "SOLES"
GridEX1.Columns("SOLES_SELECCIONADOS").CellStyle = "SOLES"

GridEX1.Columns("DOLARES_AUTORIZADOS").CellStyle = "DOLARES"
GridEX1.Columns("DOLARES_SELECCIONADOS").CellStyle = "DOLARES"

   
End Sub


Private Sub MuestraSubTotales()
Dim colTemp As JSColumn

GridEX1.GroupFooterStyle = jgexTotalsGroupFooter
Set colTemp = GridEX1.Columns("TOTAL")
colTemp.AggregateFunction = jgexAggregateNone
colTemp.TotalRowPrefix = "SUB TOTAL "

GridEX1.GroupFooterStyle = jgexTotalsGroupFooter
Set colTemp = GridEX1.Columns("SOLES_AUTORIZADOS")
colTemp.AggregateFunction = jgexSum
colTemp.TotalRowPrefix = ""

GridEX1.GroupFooterStyle = jgexTotalsGroupFooter
Set colTemp = GridEX1.Columns("DOLARES_AUTORIZADOS")
colTemp.AggregateFunction = jgexSum
colTemp.TotalRowPrefix = ""

GridEX1.GroupFooterStyle = jgexTotalsGroupFooter

Set colTemp = GridEX1.Columns("SOLES_SELECCIONADOS")
colTemp.AggregateFunction = jgexSum
colTemp.TotalRowPrefix = ""

Set colTemp = GridEX1.Columns("DOLARES_SELECCIONADOS")
colTemp.AggregateFunction = jgexSum
colTemp.TotalRowPrefix = ""

End Sub


Private Sub GridEX1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
    If ColIndex <> GridEX1.Columns("SEL.").Index Then
        Cancel = True
    End If
    
End Sub


Private Sub GridEX1_RowFormat(RowBuffer As GridEX20.JSRowData)
Dim strGroupCaption As String

    If RowBuffer.RowType = jgexRowTypeGroupHeader Then
        strGroupCaption = RTrim(RowBuffer.GroupCaption) & " (" & RowBuffer.RecordCount & " Documentos " & "" & ") "
        RowBuffer.GroupCaption = strGroupCaption
    End If
    
End Sub


Public Sub AnularAutorizacion(ByVal sDetraccion As String)
On Error GoTo Errox
    'Dim sProveedor As String
    Dim vCurrentRow  As Variant
    Dim bFind As Boolean
    Dim iRow As Long
    Dim sSQl  As String
    
    Dim sCod_TipPago As String
    Dim sFec_PAgo As String
    Dim sCod_Banco As String
    Dim sCod_SecBAnco As String
    Dim sSer_Cheque As String
    Dim sNum_Cheque As String
    Dim sNum_Corre As String
    Dim sSecuencia As String
    Dim bOk As Boolean
    Dim oMensaje As clsMessages
    Dim aMess(4)
    Dim vResp As Variant
        
    vResp = MsgBox("Confirma Anular Autorización ? ", vbYesNo, "Confirma Proceso")
    If vResp = vbNo Then
        Exit Sub
    End If
    
    GridEX1.Redraw = False
    sProveedor = GridEX1.Value(GridEX1.Columns("NOMBRE_PROVEEDOR").Index)
    
    vCurrentRow = GridEX1.Row
    
    bFind = GridEX1.Find(GridEX1.Columns("NOMBRE_PROVEEDOR").Index, jgexEqual, sProveedor)
    iRow = GridEX1.Row
    
    Do While sProveedor = GridEX1.Value(GridEX1.Columns("NOMBRE_PROVEEDOR").Index)
        If GridEX1.Value(GridEX1.Columns("SEL.").Index) = -1 Then
        
            sNum_Corre = GridEX1.Value(GridEX1.Columns("NUM_CORRE").Index)
            sSecuencia = GridEX1.Value(GridEX1.Columns("SECUENCIA").Index)
            
            If sDetraccion = "N" Or (sDetraccion = "S" And RTrim(UCase(GridEX1.Value(GridEX1.Columns("COD_USUARIO_AUTORIZO").Index))) = "DETRACCIONES") Then
                sSQl = "UP_CN_Docum_PAGOS_ESTADOS '$' , '$' , '$' , '$' , '$' , '$' ,'$' ,'$','$', '$' , '$' , $  , $"
                sSQl = VBsprintf(sSQl, sNum_Corre, sSecuencia, "A", sFec_PAgo, sCod_TipPago, sCod_Banco, sCod_SecBAnco, sSer_Cheque, sNum_Cheque, vusu, "", 0, 0)
                ExecuteCommandSQL cCONNECT, sSQl
            End If
            
        End If
        
        iRow = iRow + 1
        If GridEX1.Row = GridEX1.RowCount Then
            Exit Sub
        End If
        GridEX1.Row = iRow
    Loop
    
    GridEX1.RowExpanded(GridEX1.Row) = True
           
    GridEX1.Row = vCurrentRow
    GridEX1.Redraw = True
    MuestraSubTotales
    Buscar
    
    Exit Sub
Errox:
    GridEX1.Redraw = True
    errores err.Number
End Sub


Sub Busca_Area(Tipo As Integer)
Dim oTipo As New frmBusqGeneral3
Dim Rs As New ADODB.Recordset

Set oTipo.oParent = Me
If Tipo = 1 Then
    oTipo.SQuery = "select Cod_AreaResponsable as Codigo, Des_AreaResponsable as Descripcion, Flg_EstadoUbicacion from cn_AreasResponsables"
Else
    oTipo.SQuery = "select Cod_AreaResponsable as Codigo, Des_AreaResponsable as Descripcion, Flg_EstadoUbicacion from cn_AreasResponsables where des_arearesponsable like '%" & Trim(TxtDes_Area.Text) & "'"
End If

oTipo.Caption = "Buscar Area"
oTipo.CARGAR_DATOS

oTipo.gexLista.Columns("Codigo").Width = 900
oTipo.gexLista.Columns("Descripcion").Width = 4000
oTipo.gexLista.Columns("Flg_EstadoUbicacion").Width = 800

If oTipo.gexLista.RowCount > 0 Then oTipo.Show vbModal

If Trim(Codigo) <> "" Then
    Me.Txtcod_Area.Text = Codigo
    Me.TxtDes_Area.Text = DESCRIPCION
    Codigo = "": DESCRIPCION = "": TipoAdd = ""
End If
Unload oTipo
Set oTipo = Nothing
End Sub


Public Sub Reporte()
On Error GoTo Errox
Dim sSQl As String
Dim oo As Object
Dim Ruta As String
Dim oMensaje As clsMessages
Dim aMess(4)

    If GridEX1.RowCount > 0 Then
        Set oMensaje = New clsMessages
        oMensaje.Codigo = MESSAGECODE.kMESSAGE_ASK_PRINT_FILE
        LoadMessage aMess, oMensaje.Codigo
        
        If oMensaje.ShowMesage(iLanguage) Then
            Ruta = vRuta & "\DOC_AUTORIZ_X_PAGAR.xlt"
            
            Set oo = CreateObject("excel.application")
            oo.Workbooks.Open Ruta
            oo.Visible = True
            oo.DisplayAlerts = False
            
            oo.Run "Reporte", cCONNECT, vemp, sOpcion, txtCod_TipAne, txtCod_Anexo, txtDes_Anexo, "", "", FixNulos(DtFecVencimiento.Value, vbString), CStr(dtpFecIni_Autorizacion.Value), CStr(dtpFecFin_Autorizacion.Value), Txtcod_Area.Text, TxtDes_Area.Text, sTipoDocAutorizar
            Set oo = Nothing
        End If
    End If
    Exit Sub
Errox:
    errores err.Number
    GridEX1.Redraw = True
End Sub

Private Sub CargarTipoDocumentoaAutorizar()
On Error GoTo errorx
    Dim sSQl As String
    
    sSQl = "select cod_tipdoc from CN_SegLetNC where cod_opcion = '$'"
    sSQl = VBsprintf(sSQl, gsCod_Opcion)
    sTipoDocAutorizar = RTrim(DevuelveCampo(sSQl, cCONNECT))
    
Exit Sub
errorx:
    errores err.Number
End Sub

Private Sub GridEX1_AfterColUpdate(ByVal ColIndex As Integer)
'Dim sProveedor As String
Dim vCurrentRow  As Variant
Dim sSQl As String
Dim bFind As Boolean
Dim oRowData As JSRowData
Dim oGroup As JSGroup
Dim MRS As ADODB.Recordset
    
    GridEX1.Redraw = False
    sProveedor = GridEX1.Value(GridEX1.Columns("NOMBRE_PROVEEDOR").Index)
    sCod_TipAnex = GridEX1.Value(GridEX1.Columns("Cod_TipAnex").Index)
    sCod_Anxo = GridEX1.Value(GridEX1.Columns("Cod_Anxo").Index)
    sFlag_Moneda = IIf(GridEX1.Value(GridEX1.Columns("SOLES_AUTORIZADOS").Index) > 0, "N", "S")
    vCurrentRow = GridEX1.Row
    
    bFind = GridEX1.Find(GridEX1.Columns("NOMBRE_PROVEEDOR").Index, jgexEqual, sProveedor)
    GridEX1.Row = GridEX1.Row - 1
    GridEX1.RowExpanded(GridEX1.Row) = True
    
    GridEX1.Row = vCurrentRow
    GridEX1.Redraw = True
    
End Sub

Private Sub GridEX1_Click()
On Error GoTo errx
    Dim ColIndex As Long
    Dim oRowData As JSRowData
    Dim sGrupo As String
    Dim iRow As Long
    Dim i As Long
    Dim sCaptionGroup As String
    
    bCargaGRid = True
    
    'If GridEX1.RowCount > 0 And (((RTrim(sTipoDocAutorizar) = "" Or RTrim(sTipoDocAutorizar) = "LE") And vemp = "01") Or (vemp = "02")) Then
    If GridEX1.RowCount > 0 And (((RTrim(sTipoDocAutorizar) = "" Or RTrim(sTipoDocAutorizar) = "LE"))) Then
        ColIndex = GridEX1.Col
        
        If Not GridEX1.IsGroupItem(GridEX1.Row) Then
            If UCase(GridEX1.Columns(ColIndex).Key) = "SEL." Then
                bClickColSelec = True
                If GridEX1.Value(ColIndex) = -1 Then
                    If GridEX1.Value(GridEX1.Columns("FLG_TIPMONDOC").Index) = "1" Then
                        GridEX1.Value(GridEX1.Columns("A_PAGAR").Index) = GridEX1.Value(GridEX1.Columns("SOLES_AUTORIZADOS").Index)
                    End If
                    If GridEX1.Value(GridEX1.Columns("FLG_TIPMONDOC").Index) = "2" Then
                        GridEX1.Value(GridEX1.Columns("A_PAGAR").Index) = GridEX1.Value(GridEX1.Columns("DOLARES_AUTORIZADOS").Index)
                    End If
                    If RTrim(GridEX1.Value(GridEX1.Columns("FLG_TIPMONDOC").Index)) = "" Then
                        GridEX1.Value(GridEX1.Columns("A_PAGAR").Index) = GridEX1.Value(GridEX1.Columns("OTRA_MONEDA_AUTORIZADOS").Index)
                    End If
                    
                Else
                    If GridEX1.Value(GridEX1.Columns("FLG_TIPMONDOC").Index) = "1" Then
                        GridEX1.Value(GridEX1.Columns("A_PAGAR").Index) = 0
                    End If
                    If GridEX1.Value(GridEX1.Columns("FLG_TIPMONDOC").Index) = "2" Then
                        GridEX1.Value(GridEX1.Columns("A_PAGAR").Index) = 0
                    End If
                    If RTrim(GridEX1.Value(GridEX1.Columns("FLG_TIPMONDOC").Index)) = "" Then
                        GridEX1.Value(GridEX1.Columns("A_PAGAR").Index) = 0
                    End If

                End If
                SendKeys "{ENTER}"
            End If
            
        Else
            If GridEX1.IsGroupItem(GridEX1.Row) Then
            End If
        End If
    End If
    Exit Sub
errx:
    Resume Next
End Sub

Private Sub GridEX1_BeforeColUpdate(ByVal Row As Long, ByVal ColIndex As Integer, ByVal OldValue As String, ByVal Cancel As GridEX20.JSRetBoolean)
    On Error GoTo errorx
    Dim iRow As Long
    Dim oRowGroup As JSRowData
    Dim bFind As Boolean
    'Dim sProveedor As String
    Dim vVAlue As Double
    Dim bSoles As Double
    Dim sSQl As String
    Dim MRS As ADODB.Recordset
    
    If ColIndex = GridEX1.Columns("A_PAGAR").Index Then
       vVAlue = GridEX1.Value(GridEX1.Columns("A_PAGAR").Index)
       If vVAlue < 0 Then
            Cancel = True
       End If
              
       
        sSQl = "EXEC FI_MAN_Temp_DocumMovim '$', '$','$', $"
        sSQl = VBsprintf(sSQl, ComputerName(), GridEX1.Value(GridEX1.Columns("NUM_CORRE").Index), GridEX1.Value(GridEX1.Columns("SECUENCIA").Index), _
                                   GridEX1.Value(GridEX1.Columns("A_PAGAR").Index))

        ExecuteCommandSQL cCONNECT, sSQl
        
    End If
    
    Exit Sub
errorx:
    Cancel = True
    If ColIndex = GridEX1.Columns("A_PAGAR").Index Then
        GridEX1.Value(GridEX1.Columns("A_PAGAR").Index) = OldValue
    End If
    errores err.Number
    
End Sub


Private Sub AsociarCanje()
On Error GoTo errx
Dim sSQl As String

sSQl = "FI_Asociar_Canje '$',$,'$','$','$'"
sSQl = VBsprintf(sSQl, inpFec_Emi.Text, txtSecuencia.Text, ComputerName(), GridEX1.Value(GridEX1.Columns("cod_tipanex").Index), GridEX1.Value(GridEX1.Columns("cod_anxo").Index))

ExecuteCommandSQL cCONNECT, sSQl
Me.fraCanjedeServicios.Visible = False

Exit Sub
errx:
    errores err.Number
End Sub

Private Sub txtNum_Transaccion_GotFocus()
    SelectionText txtNum_Transaccion
End Sub

Private Sub txtNum_Transaccion_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtConcepto_Cod.SetFocus
    End If
End Sub

Private Sub txtSecuencia_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        FunctButt2.SetFocus
    End If
End Sub


Private Sub Aplicar()
On Error GoTo errx
Dim sSQl As String
Dim vResp As Variant

vResp = MsgBox("Confirma Aplicación de Documentos seleccionados en el número de Tranasacción " & txtNum_Transaccion.Text, vbYesNo + vbQuestion, "Confirmar Proceso")
If vResp = vbNo Then
    Exit Sub
End If

If Val(txtNum_Transaccion.Text) <= 0 Then
    Aviso "Número de Transacción es Obligatoria. Verificar", 2
    Exit Sub
End If

sSQl = "FI_Procesa_Movimientos_Bancarios1 '', '', '',0,0,'','','','','$','','','',$"
sSQl = VBsprintf(sSQl, ComputerName(), txtNum_Transaccion.Text)

ExecuteCommandSQL cCONNECT, sSQl
Mensaje kMESSAGE_INF_PROCESS_SATISFACTO
Me.fraAplicacion.Visible = False

Buscar

Exit Sub
errx:
    errores err.Number
End Sub

Public Sub EliminaAutorizacionCentral()
On Error GoTo Errox
    'Dim sProveedor As String
    Dim vCurrentRow  As Variant
    Dim bFind As Boolean
    Dim iRow As Long
    Dim sSQl  As String
    
    Dim sCod_TipPago As String
    Dim sFec_PAgo As String
    Dim sCod_Banco As String
    Dim sCod_SecBAnco As String
    Dim sSer_Cheque As String
    Dim sNum_Cheque As String
    Dim sNum_Corre As String
    Dim sSecuencia As String
    Dim bOk As Boolean
    Dim oMensaje As clsMessages
    Dim aMess(4)
    Dim vResp As Variant
        
    vResp = MsgBox("Confirma Anular Autorización ? ", vbYesNo, "Confirma Proceso")
    If vResp = vbNo Then
        Exit Sub
    End If
    
    GridEX1.Redraw = False
    sProveedor = GridEX1.Value(GridEX1.Columns("NOMBRE_PROVEEDOR").Index)
    
    vCurrentRow = GridEX1.Row
    
    bFind = GridEX1.Find(GridEX1.Columns("NOMBRE_PROVEEDOR").Index, jgexEqual, sProveedor)
    iRow = GridEX1.Row
    
    Do While sProveedor = GridEX1.Value(GridEX1.Columns("NOMBRE_PROVEEDOR").Index)
        If GridEX1.Value(GridEX1.Columns("SEL.").Index) = -1 Then
        
            sNum_Corre = GridEX1.Value(GridEX1.Columns("NUM_CORRE").Index)
            sSecuencia = GridEX1.Value(GridEX1.Columns("SECUENCIA").Index)
            

            sSQl = "UP_CN_Docum_PAGOS_ESTADOS '$' , '$' , '$'"
            sSQl = VBsprintf(sSQl, sNum_Corre, sSecuencia, "D")
            ExecuteCommandSQL cCONNECT, sSQl
            
        End If
        
        iRow = iRow + 1
        If GridEX1.Row = GridEX1.RowCount Then
            Exit Sub
        End If
        GridEX1.Row = iRow
    Loop
    
    GridEX1.RowExpanded(GridEX1.Row) = True
           
    GridEX1.Row = vCurrentRow
    GridEX1.Redraw = True
    MuestraSubTotales
    Buscar
    
    Exit Sub
Errox:
    GridEX1.Redraw = True
    errores err.Number
End Sub

Private Sub txtNum_Paquete_GotFocus()
    SelectionText txtNum_Paquete
End Sub

Private Sub txtNum_Paquete_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        FunctBuscar.SetFocus
    End If
End Sub

Private Sub ChkSeleccionar_Click()
Dim i As Long
Rst.MoveFirst
GridEX1.MoveFirst
For i = 1 To GridEX1.RowCount
    GridEX1.Row = i
    GridEX1.Col = GridEX1.Columns("SEL.").Index
    
    If ChkSeleccionar.Value = 1 Then
        GridEX1.Value(GridEX1.Columns("Sel.").Index) = -1
    Else
        GridEX1.Value(GridEX1.Columns("Sel.").Index) = 0
    End If
    GridEX1_Click
    
    'Rst.MoveNext
    'GridEX1.MoveNext
Next

End Sub


Private Sub txtConcepto_Cod_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
        If Trim(Me.txtConcepto_Cod.Text) = "" Then
            Call Me.BuscaConcepto(3)
        Else
            Call Me.BuscaConcepto(1)
        End If
    End If
End Sub

Private Sub txtConcepto_Des_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    Call Busca_Opcion("Cod_Concepto_Finanzas", "Des_Concepto_Finanzas", "Fi_Conceptos where ", txtConcepto_Cod, txtConcepto_Des, 2, Me)
  End If
End Sub



Public Sub BuscaConcepto(Opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = " SELECT RTRIM(Cod_Concepto_Finanzas) as 'Codigo' , RTRIM(Des_Concepto_Finanzas) AS 'Descripción' FROM Fi_Conceptos WHERE "
    Me.txtConcepto_Cod = Trim(txtConcepto_Cod)
    Me.txtConcepto_Des = Trim(txtConcepto_Des)
    
    Select Case Opcion
    Case 1: strSQL = strSQL & " Cod_Concepto_Finanzas   like '%" & Trim(Me.txtConcepto_Cod.Text) & "%'  "
    Case 2: strSQL = strSQL & " txtConcepto_Des  like '%" & Trim(Me.txtConcepto_Des.Text) & "%' "
    Case 3: strSQL = " SELECT RTRIM(Cod_Concepto_Finanzas) as 'Codigo' , RTRIM(Des_Concepto_Finanzas) AS 'Descripción' FROM Fi_Conceptos  "
    End Select
    
    
    txtConcepto_Cod = ""
    txtConcepto_Des = ""
    With frmBusqGeneral
        Set .oParent = Me
        .SQuery = strSQL
        .CARGAR_DATOS
        
        Codigo = ""
        DESCRIPCION = ""
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            Codigo = .DGridLista.Value(.DGridLista.Columns("CODIGO").Index)
            DESCRIPCION = .DGridLista.Value(.DGridLista.Columns("DESCRIPCIóN").Index)
        End If
        
        If Codigo <> "" Then
            txtConcepto_Cod = RTrim(Codigo)
            txtConcepto_Des = RTrim(DESCRIPCION)
        End If
        
            FunctButt1.SetFocus
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub


