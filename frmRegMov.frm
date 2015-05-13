VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form frmRegMov 
   Caption         =   "Registro de Movimientos Bancarios"
   ClientHeight    =   9195
   ClientLeft      =   180
   ClientTop       =   540
   ClientWidth     =   14220
   Icon            =   "frmRegMov.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   9195
   ScaleWidth      =   14220
   Begin VB.Frame fraConciliacionBancariaMult 
      BackColor       =   &H00C0FFC0&
      Caption         =   "Conciliación Bancaria Múltiple"
      Height          =   2820
      Left            =   4860
      TabIndex        =   32
      Top             =   5625
      Visible         =   0   'False
      Width           =   4590
      Begin VB.CheckBox chkCertifReservados 
         BackColor       =   &H00C0FFC0&
         Caption         =   "Utilizar Certificados Reservados"
         Height          =   195
         Left            =   135
         TabIndex        =   62
         Top             =   1815
         Width           =   3210
      End
      Begin VB.OptionButton optNOAgrupa 
         BackColor       =   &H00C0FFC0&
         Caption         =   "NO Agrupa Cuentas Banco"
         Height          =   285
         Left            =   2205
         TabIndex        =   41
         Top             =   1395
         Width           =   2235
      End
      Begin VB.OptionButton optSIAgrupa 
         BackColor       =   &H00C0FFC0&
         Caption         =   "Agrupa Cuentas Banco"
         Height          =   285
         Left            =   105
         TabIndex        =   40
         Top             =   1395
         Value           =   -1  'True
         Width           =   2025
      End
      Begin VB.TextBox txtTipo_Cambio_OtrosMult 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2865
         TabIndex        =   34
         Text            =   "0"
         Top             =   1005
         Width           =   1185
      End
      Begin VB.TextBox txtTipo_CambioMult 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2865
         TabIndex        =   33
         Text            =   "0"
         Top             =   630
         Width           =   1185
      End
      Begin MSComCtl2.DTPicker dtpFec_ConciliacionMult 
         Height          =   315
         Left            =   945
         TabIndex        =   35
         Top             =   285
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         _Version        =   393216
         Format          =   85786625
         CurrentDate     =   37543
      End
      Begin FunctionsButtons.FunctButt FunctButtMult 
         Height          =   510
         Left            =   1065
         TabIndex        =   36
         Top             =   2145
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmRegMov.frx":030A
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label14 
         BackColor       =   &H00C0FFC0&
         Caption         =   "Fecha :"
         Height          =   255
         Left            =   195
         TabIndex        =   39
         Top             =   315
         Width           =   615
      End
      Begin VB.Label Label8 
         BackColor       =   &H00C0FFC0&
         Caption         =   "Tipo de Cambio Otra Moneda a $"
         Height          =   225
         Left            =   180
         TabIndex        =   38
         Tag             =   "Anexo Type"
         Top             =   1065
         Width           =   2610
      End
      Begin VB.Label Label7 
         BackColor       =   &H00C0FFC0&
         Caption         =   "Tipo de Cambio $ a S/.:"
         Height          =   225
         Left            =   180
         TabIndex        =   37
         Tag             =   "Anexo Type"
         Top             =   690
         Width           =   1800
      End
   End
   Begin VB.Frame fraAsiento 
      Caption         =   "Seleccione Asiento"
      Height          =   2130
      Left            =   5190
      TabIndex        =   28
      Top             =   2115
      Visible         =   0   'False
      Width           =   3915
      Begin VB.ListBox lstAsientos 
         Height          =   1035
         ItemData        =   "frmRegMov.frx":03A0
         Left            =   150
         List            =   "frmRegMov.frx":03A2
         TabIndex        =   29
         Top             =   285
         Width           =   3600
      End
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   510
         Left            =   720
         TabIndex        =   30
         Top             =   1425
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmRegMov.frx":03A4
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
   End
   Begin VB.Frame fraConciliacionBancaria 
      Caption         =   "Conciliación Bancaria"
      Height          =   2265
      Left            =   4987
      TabIndex        =   20
      Top             =   4290
      Visible         =   0   'False
      Width           =   4320
      Begin VB.TextBox txtTipo_Cambio 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2865
         TabIndex        =   24
         Text            =   "0"
         Top             =   630
         Width           =   1185
      End
      Begin VB.TextBox txtTipo_Cambio_Otros 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   2865
         TabIndex        =   23
         Text            =   "0"
         Top             =   1005
         Width           =   1185
      End
      Begin MSComCtl2.DTPicker dtpFec_Conciliacion 
         Height          =   315
         Left            =   945
         TabIndex        =   21
         Top             =   285
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         _Version        =   393216
         Format          =   85786625
         CurrentDate     =   37543
      End
      Begin FunctionsButtons.FunctButt FuncConciliacion 
         Height          =   510
         Left            =   960
         TabIndex        =   27
         Top             =   1530
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmRegMov.frx":043A
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label13 
         Caption         =   "Tipo de Cambio $ a S/.:"
         Height          =   225
         Left            =   180
         TabIndex        =   26
         Tag             =   "Anexo Type"
         Top             =   690
         Width           =   1800
      End
      Begin VB.Label Label11 
         Caption         =   "Tipo de Cambio Otra Moneda a $"
         Height          =   225
         Left            =   180
         TabIndex        =   25
         Tag             =   "Anexo Type"
         Top             =   1065
         Width           =   2610
      End
      Begin VB.Label Label10 
         Caption         =   "Fecha :"
         Height          =   255
         Left            =   195
         TabIndex        =   22
         Top             =   315
         Width           =   615
      End
   End
   Begin VB.Frame fraAnulacion 
      Caption         =   "Anulación"
      Height          =   1635
      Left            =   5767
      TabIndex        =   16
      Top             =   6585
      Visible         =   0   'False
      Width           =   2910
      Begin FunctionsButtons.FunctButt FunctButt4 
         Height          =   510
         Left            =   210
         TabIndex        =   17
         Top             =   825
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmRegMov.frx":04D0
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin MSComCtl2.DTPicker dtpFec_Anulacion 
         Height          =   315
         Left            =   1245
         TabIndex        =   18
         Top             =   345
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         _Version        =   393216
         Format          =   85786625
         CurrentDate     =   37543
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha Anulación:"
         Height          =   375
         Left            =   270
         TabIndex        =   19
         Top             =   315
         Width           =   975
      End
   End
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
      Height          =   1965
      Left            =   75
      TabIndex        =   11
      Top             =   -15
      Width           =   14040
      Begin GridEX20.GridEX GrdSaldo 
         Height          =   600
         Left            =   9495
         TabIndex        =   63
         TabStop         =   0   'False
         Top             =   240
         Visible         =   0   'False
         Width           =   4440
         _ExtentX        =   7832
         _ExtentY        =   1058
         Version         =   "2.0"
         HoldSortSettings=   -1  'True
         DefaultGroupMode=   1
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         Enabled         =   0   'False
         HeaderStyle     =   3
         MethodHoldFields=   -1  'True
         SelectionStyle  =   1
         Options         =   8
         AllowColumnDrag =   0   'False
         RecordsetType   =   1
         AutomaticArrange=   0   'False
         AllowEdit       =   0   'False
         BorderStyle     =   2
         GroupByBoxVisible=   0   'False
         DataMode        =   1
         ColumnHeaderHeight=   285
         ColumnsCount    =   2
         Column(1)       =   "frmRegMov.frx":0566
         Column(2)       =   "frmRegMov.frx":062E
         FormatStylesCount=   8
         FormatStyle(1)  =   "frmRegMov.frx":06D2
         FormatStyle(2)  =   "frmRegMov.frx":080A
         FormatStyle(3)  =   "frmRegMov.frx":08BA
         FormatStyle(4)  =   "frmRegMov.frx":096E
         FormatStyle(5)  =   "frmRegMov.frx":0A46
         FormatStyle(6)  =   "frmRegMov.frx":0AFE
         FormatStyle(7)  =   "frmRegMov.frx":0BDE
         FormatStyle(8)  =   "frmRegMov.frx":0C8A
         ImageCount      =   0
         PrinterProperties=   "frmRegMov.frx":0D3A
      End
      Begin VB.Frame Frame1 
         BorderStyle     =   0  'None
         Height          =   615
         Left            =   255
         TabIndex        =   54
         Top             =   1260
         Width           =   5760
         Begin VB.OptionButton optFec_Conciliacion 
            Caption         =   "F/ Conciliación"
            Height          =   225
            Left            =   4350
            TabIndex        =   60
            Top             =   420
            Width           =   1425
         End
         Begin VB.OptionButton optFec_Movimiento 
            Caption         =   "F/ Movimiento"
            Height          =   225
            Left            =   4350
            TabIndex        =   59
            Top             =   165
            Value           =   -1  'True
            Width           =   1425
         End
         Begin MSComCtl2.DTPicker txtFec_Ini 
            Height          =   315
            Left            =   750
            TabIndex        =   55
            Top             =   210
            Width           =   1425
            _ExtentX        =   2514
            _ExtentY        =   556
            _Version        =   393216
            Format          =   85786625
            CurrentDate     =   37543
         End
         Begin MSComCtl2.DTPicker txtFec_Fin 
            Height          =   315
            Left            =   2850
            TabIndex        =   56
            Top             =   210
            Width           =   1425
            _ExtentX        =   2514
            _ExtentY        =   556
            _Version        =   393216
            Format          =   85786625
            CurrentDate     =   37543
         End
         Begin VB.Label Label1 
            Caption         =   "Desde :"
            Height          =   255
            Left            =   75
            TabIndex        =   58
            Top             =   240
            Width           =   615
         End
         Begin VB.Label Label2 
            Caption         =   "Hasta :"
            Height          =   255
            Left            =   2265
            TabIndex        =   57
            Top             =   240
            Width           =   615
         End
      End
      Begin VB.TextBox txtTansac_Cod 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   8835
         MaxLength       =   11
         TabIndex        =   53
         Top             =   915
         Width           =   600
      End
      Begin VB.TextBox txtTansac_Des 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   9495
         MaxLength       =   30
         TabIndex        =   52
         Top             =   915
         Width           =   2970
      End
      Begin VB.TextBox txtNum_Transaccion 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   8835
         TabIndex        =   51
         Text            =   "0"
         Top             =   285
         Width           =   615
      End
      Begin VB.OptionButton optNum_Transaccion 
         Caption         =   "Número de Transacción"
         Height          =   450
         Left            =   7380
         TabIndex        =   50
         Top             =   225
         Width           =   1185
      End
      Begin VB.TextBox TxtCod_TipoDiario 
         Height          =   285
         Left            =   8850
         TabIndex        =   49
         Text            =   "21"
         Top             =   1350
         Width           =   405
      End
      Begin VB.TextBox TxtDes_TipoDiario 
         Height          =   300
         Left            =   9300
         TabIndex        =   48
         Top             =   1335
         Width           =   1290
      End
      Begin VB.TextBox TxtNumReg 
         Height          =   345
         Left            =   11625
         TabIndex        =   47
         Top             =   1305
         Width           =   525
      End
      Begin VB.TextBox TxtMesReg 
         BackColor       =   &H80000014&
         Height          =   315
         Left            =   11205
         MaxLength       =   2
         TabIndex        =   46
         Top             =   1320
         Width           =   360
      End
      Begin VB.TextBox TxtAnioReg 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   10620
         MaxLength       =   4
         TabIndex        =   45
         Top             =   1335
         Width           =   540
      End
      Begin VB.OptionButton OptAMN 
         Caption         =   "SubDiario/Año/ Mes/ Nro Registro"
         Height          =   390
         Left            =   7395
         TabIndex        =   44
         Top             =   1365
         Width           =   1620
      End
      Begin VB.OptionButton optTipo_Transaccion 
         Caption         =   "Tipo Transacción"
         Height          =   450
         Left            =   7395
         TabIndex        =   43
         Top             =   855
         Width           =   1185
      End
      Begin VB.OptionButton optBanco 
         Caption         =   "Banco"
         Height          =   300
         Left            =   75
         TabIndex        =   42
         Top             =   255
         Value           =   -1  'True
         Width           =   885
      End
      Begin VB.CheckBox ChkSeleccionar 
         Alignment       =   1  'Right Justify
         Caption         =   "Marcar Todos"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   6105
         TabIndex        =   31
         Top             =   1380
         Value           =   1  'Checked
         Width           =   1005
      End
      Begin VB.TextBox txtNum_Docum 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   5700
         MaxLength       =   8
         TabIndex        =   7
         Top             =   975
         Width           =   1440
      End
      Begin VB.TextBox txtSer_Docum 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   4395
         MaxLength       =   3
         TabIndex        =   6
         Top             =   975
         Width           =   510
      End
      Begin VB.TextBox txtCod_TipDoc 
         Height          =   285
         Left            =   1020
         MaxLength       =   4
         TabIndex        =   4
         Top             =   975
         Width           =   720
      End
      Begin VB.TextBox txtDes_TipDoc 
         Height          =   285
         Left            =   1860
         TabIndex        =   5
         Top             =   975
         Width           =   1905
      End
      Begin VB.TextBox txtCuenta_Cod 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1020
         MaxLength       =   11
         TabIndex        =   2
         Top             =   615
         Width           =   720
      End
      Begin VB.TextBox txtCuenta_Des 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1860
         MaxLength       =   30
         TabIndex        =   3
         Top             =   615
         Width           =   5295
      End
      Begin VB.TextBox txtBanco_Cod 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1020
         MaxLength       =   11
         TabIndex        =   0
         Top             =   255
         Width           =   720
      End
      Begin VB.TextBox txtBanco_Des 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1860
         MaxLength       =   30
         TabIndex        =   1
         Top             =   255
         Width           =   5295
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   615
         Left            =   12450
         TabIndex        =   8
         Top             =   1170
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   1085
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1255
         ControlHeigth   =   590
         ControlSeparator=   110
      End
      Begin VB.Label Label5 
         Caption         =   "Tipo Doc :"
         Height          =   255
         Left            =   315
         TabIndex        =   15
         Top             =   990
         Width           =   855
      End
      Begin VB.Label Label3 
         Caption         =   "Número :"
         Height          =   195
         Left            =   4995
         TabIndex        =   14
         Tag             =   "Number"
         Top             =   1005
         Width           =   645
      End
      Begin VB.Label Label12 
         Caption         =   "Serie :"
         Height          =   255
         Left            =   3855
         TabIndex        =   13
         Top             =   990
         Width           =   495
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Cuenta :"
         Height          =   195
         Left            =   315
         TabIndex        =   12
         Top             =   630
         Width           =   600
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   -15
      TabIndex        =   9
      Top             =   7920
      Width           =   13530
      _ExtentX        =   23865
      _ExtentY        =   1191
      Custom          =   $"frmRegMov.frx":0F12
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   650
      ControlSeparator=   40
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5940
      Left            =   45
      TabIndex        =   10
      TabStop         =   0   'False
      Top             =   1980
      Width           =   14040
      _ExtentX        =   24765
      _ExtentY        =   10478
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
      Column(1)       =   "frmRegMov.frx":1429
      Column(2)       =   "frmRegMov.frx":14F1
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmRegMov.frx":1595
      FormatStyle(2)  =   "frmRegMov.frx":16CD
      FormatStyle(3)  =   "frmRegMov.frx":177D
      FormatStyle(4)  =   "frmRegMov.frx":1831
      FormatStyle(5)  =   "frmRegMov.frx":1909
      FormatStyle(6)  =   "frmRegMov.frx":19C1
      FormatStyle(7)  =   "frmRegMov.frx":1AA1
      FormatStyle(8)  =   "frmRegMov.frx":1B4D
      ImageCount      =   0
      PrinterProperties=   "frmRegMov.frx":1BFD
   End
   Begin FunctionsButtons.FunctButt FunctButt5 
      Height          =   510
      Left            =   5520
      TabIndex        =   61
      Top             =   8625
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   900
      Custom          =   $"frmRegMov.frx":1DD5
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   3960
      Top             =   8640
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmRegMov"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim sOpcion As String
Dim iRowAnterior As Long
Dim iColAnterior As Long
Dim bClickColSelec As Boolean
Dim bCargaGRid As Boolean
Dim bPuedeAutorizar  As Boolean
Dim sTipoDocAutorizar As String
Dim strOpcion As String
Dim sFlg_ChequeDiversos As String
Public Codigo As String, DESCRIPCION As String, strCod_Anxo_Banco As String, strCod_Transaccion As String
Public TipoAdd As String
Dim lvSW As Boolean
Dim sCod_TipoDiario As String, sAno As String, sMes As String, lNum_Registro As Long

Private Sub dtpFec_Conciliacion_CallbackKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer, ByVal CallbackField As String, CallbackDate As Date)
    If KeyCode Then
        txtTipo_Cambio.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_Transaccion (" & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index) & ",'" & dtpFec_Conciliacion.Value & "')", cCONNECT)
        txtTipo_Cambio_Otros.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_Otros_Transaccion (" & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index) & ",'" & dtpFec_Conciliacion.Value & "','EUR')", cCONNECT)
    End If
End Sub

Private Sub dtpFec_Conciliacion_Change()
        txtTipo_Cambio.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_Transaccion (" & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index) & ",'" & dtpFec_Conciliacion.Value & "')", cCONNECT)
        txtTipo_Cambio_Otros.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_Otros_Transaccion (" & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index) & ",'" & dtpFec_Conciliacion.Value & "','EUR')", cCONNECT)
End Sub

Private Sub dtpFec_Conciliacion_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtTipo_Cambio.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_Transaccion (" & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index) & ",'" & dtpFec_Conciliacion.Value & "')", cCONNECT)
        txtTipo_Cambio_Otros.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_Otros_Transaccion (" & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index) & ",'" & dtpFec_Conciliacion.Value & "','EUR')", cCONNECT)
    End If
    
End Sub

Private Sub dtpFec_Conciliacion_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        txtTipo_Cambio.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_Transaccion (" & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index) & ",'" & dtpFec_Conciliacion.Value & "')", cCONNECT)
        txtTipo_Cambio_Otros.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_Otros_Transaccion (" & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index) & ",'" & dtpFec_Conciliacion.Value & "','EUR')", cCONNECT)
    End If

End Sub

Private Sub dtpFec_Conciliacionmult_CallbackKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer, ByVal CallbackField As String, CallbackDate As Date)
    If KeyCode Then
        txtTipo_CambioMult.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_Transaccion (" & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index) & ",'" & dtpFec_ConciliacionMult.Value & "')", cCONNECT)
        txtTipo_Cambio_OtrosMult.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_Otros_Transaccion (" & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index) & ",'" & dtpFec_ConciliacionMult.Value & "','EUR')", cCONNECT)
    End If
End Sub

Private Sub dtpFec_ConciliacionMult_Change()
        txtTipo_CambioMult.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_Transaccion (" & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index) & ",'" & dtpFec_ConciliacionMult.Value & "')", cCONNECT)
        txtTipo_Cambio_OtrosMult.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_Otros_Transaccion (" & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index) & ",'" & dtpFec_ConciliacionMult.Value & "','EUR')", cCONNECT)
End Sub

Private Sub dtpFec_ConciliacionMult_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtTipo_CambioMult.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_Transaccion (" & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index) & ",'" & dtpFec_ConciliacionMult.Value & "')", cCONNECT)
        txtTipo_Cambio_OtrosMult.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_Otros_Transaccion (" & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index) & ",'" & dtpFec_ConciliacionMult.Value & "','EUR')", cCONNECT)
    End If
    
End Sub

Private Sub Form_Load()

  lvSW = True
  txtFec_Ini.Value = Date
  txtFec_Fin.Value = Date
  dtpFec_Conciliacion.Value = Date
  dtpFec_Anulacion.Value = Date
  dtpFec_ConciliacionMult.Value = Date
  sOpcion = "1"
  TxtAnioReg.Text = Year(Date)
  TxtMesReg.Text = StrZero(Month(Date), 2)
  
  FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name) & "/SALIR"
  FunctButt5.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)
  
  strOpcion = "C"
  
  iLanguage = CInt(GetSetting("Visuales", "Settings", "Language", "1"))

End Sub

Public Sub Buscar()

On Error GoTo dprDepurar

Dim sSQL As String
Dim sTipo_Fecha As String
Dim iNum_Transaccion As Long

If optFec_Movimiento.Value Then
    sTipo_Fecha = "M"
Else
    sTipo_Fecha = "C"
End If

If GridEX1.RowCount > 0 And RTrim(GridEX1.Columns(1).Key) <> "" Then
    iNum_Transaccion = GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index)
End If

GrdSaldo.Visible = False
If sOpcion = "1" Then
    GrdSaldo.Visible = True
    sSQL = "exec FI_Muestra_Saldos_Bancarios_a_Fecha_Especifica '" & txtBanco_Cod & "','" & txtCuenta_Cod & "','" & Format(Date, "dd/mm/yyyy") & "','S'"
    Set GrdSaldo.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)
    
    GrdSaldo.Columns("Cod_Banco").Width = 0
    GrdSaldo.Columns("Nom_Banco").Width = 0
    GrdSaldo.Columns("Sec_Cuenta_Banco").Width = 0
    GrdSaldo.Columns("Cod_Cuenta").Width = 0
    GrdSaldo.Columns("Cod_Moneda").Width = 0
    GrdSaldo.Columns("Saldo_Bancario").Width = 1210
    GrdSaldo.Columns("Por_Conciliar_Cargo").Width = 1060
    GrdSaldo.Columns("Por_Conciliar_Abono").Width = 1060
    GrdSaldo.Columns("Saldo_Final").Width = 1060
    
    GrdSaldo.Columns("Saldo_Bancario").Caption = "Saldo Bancario"
    GrdSaldo.Columns("Por_Conciliar_Cargo").Caption = "Pend. Cargo"
    GrdSaldo.Columns("Por_Conciliar_Abono").Caption = "Pend. Abono"
    GrdSaldo.Columns("Saldo_Final").Caption = "Saldo Final"
    
    GrdSaldo.Columns("Saldo_Bancario").HeaderAlignment = jgexAlignCenter
    GrdSaldo.Columns("Por_Conciliar_Cargo").HeaderAlignment = jgexAlignCenter
    GrdSaldo.Columns("Por_Conciliar_Abono").HeaderAlignment = jgexAlignCenter
    GrdSaldo.Columns("Saldo_Final").HeaderAlignment = jgexAlignCenter
    
    GrdSaldo.Columns("Saldo_Bancario").Format = "###,###.00"
    GrdSaldo.Columns("Por_Conciliar_Cargo").Format = "###,###.00"
    GrdSaldo.Columns("Por_Conciliar_Abono").Format = "###,###.00"
    GrdSaldo.Columns("Saldo_Final").Format = "###,###.00"
End If

sSQL = "Fi_Muestra_Mov_Bancarios '" & txtBanco_Cod & "','" & txtCuenta_Cod & "','" & txtFec_Ini & "','" & txtFec_Fin & "','" & txtCod_TipDoc & "','" & txtSer_Docum & "','" & txtNum_Docum & "','" & sOpcion & "','" & sTipo_Fecha & "'," & txtNum_Transaccion & ",'" & txtTansac_Cod.Text & "','" & TxtCod_TipoDiario.Text & "','" & TxtAnioReg.Text & "','" & TxtMesReg.Text & "','" & TxtNumReg.Text & "'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)

GridEX1.Columns("Sec_Operacion").Width = 300
GridEX1.Columns("Sec_Operacion").Caption = "Sec"
GridEX1.Columns("Fec_Operacion").Width = 1230
GridEX1.Columns("Transaccion").Width = 2250
GridEX1.Columns("Importe").Width = 1080
GridEX1.Columns("Importe").Format = "###,###.00"
GridEX1.Columns("Banco_Destino").Width = 1500
GridEX1.Columns("Cuenta_Destino").Width = 2065
GridEX1.Columns("Anexo").Width = 2340
GridEX1.Columns("Nro_Cheque").Width = 1710
GridEX1.Columns("Nro_Carta").Width = 1185
GridEX1.Columns("Conciliado").Width = 870
GridEX1.Columns("Tip_DocCancel").Width = 1245
GridEX1.Columns("Stat_DocCancel").Width = 1305

GridEX1.Columns("Num_Transaccion").Visible = True
GridEX1.Columns("Cod_Transaccion").Visible = False
GridEX1.Columns("Cod_Banco").Visible = False
GridEX1.Columns("Fec_Carta").Visible = False
GridEX1.Columns("Destinatario").Visible = False
GridEX1.Columns("Parrafo1").Visible = False
GridEX1.Columns("Parrafo2").Visible = False
GridEX1.Columns("Parrafo3").Visible = False

GridEX1.Columns("SEL.").ColumnType = jgexCheckBox
GridEX1.Columns("SEL.").Visible = True
GridEX1.Columns("SEL.").EditType = jgexEditCheckBox
GridEX1.Columns("SEL.").Width = 500

ChkSeleccionar.Value = "0"

If sOpcion <> 1 Then
    GridEX1.Columns("Nom_Banco_Origen").Visible = True
    GridEX1.Columns("Cuenta_Origen").Visible = True
    
    GridEX1.Columns("Nom_Banco_Origen").Width = 1500
    GridEX1.Columns("Cuenta_Origen").Width = 1606
    
Else
    GridEX1.Columns("Nom_Banco_Origen").Visible = False
    GridEX1.Columns("Cuenta_Origen").Visible = False

End If
GridEX1.ContinuousScroll = True


Call GridEX1.Find(GridEX1.Columns("Num_Transaccion").Index, jgexEqual, iNum_Transaccion)

Exit Sub

dprDepurar:

errores err.Number
  
End Sub

Private Sub Form_Unload(Cancel As Integer)
If Not oMDIParent Is Nothing Then oMDIParent.DropWindowList Me.Tag
End Sub

Private Sub FuncConciliacion_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            Conciliacion
        Case "CANCELAR"
            Me.fraConciliacionBancaria.Visible = False
    End Select
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo HandlerError

    Dim Msg As Variant
    
    Select Case ActionName
      
    Case "ADICIONAR"
      With frmRegMovSelTrans
        .strTransaccion = ""
        .Show 1
        strCod_Transaccion = .strTransaccion
        Select Case DevuelveCampo("Select Flg_Formulario From FI_Tipo_Transaccion Where Cod_Transaccion = '" & strCod_Transaccion & "'", cCONNECT)
        Case Is = "1"
          Carga_Form_Mov frmRegMovMantTrans
        Case Is = "2"
          Carga_Form_Mov frmRegMovMantFinan
        Case Is = "3"
          Carga_Form_Mov frmRegMovMantTransPago
        Case Is = "4"
          Carga_Form_Mov frmRegMovMantTransPagoOtro
        Case Is = "5"
          Carga_Form_Mov frmRegMovMantDiversos
        Case Is = "6"
          Carga_Form_Mov frmRegMovChequesDiversos
        Case Is = "7"
          Carga_Form_Mov frmRegMovChequesDiversosAll
        End Select
      End With
      
    Case "DETALLE"
      If GridEX1.RowCount = 0 Then Exit Sub
      
      With frmRegMovDetalle
         If DevuelveCampo("select Flg_Planilla_Letra From FI_Tipo_Transaccion Where Cod_Transaccion = " & GridEX1.Value(GridEX1.Columns("Cod_Transaccion").Index), cCONNECT) = "N" Then .FunctButt1.ChangeProperty "VISIBLE", 3, "FALSE"
         
         If DevuelveCampo("select Flg_Modificable from Fi_Tipo_Transaccion Where Cod_Transaccion = '" & GridEX1.Value(GridEX1.Columns("Cod_Transaccion").Index) & "'", cCONNECT) = "N" Then
            .FunctButt1.ChangeProperty "VISIBLE", 0, "FALSE"
            .FunctButt1.ChangeProperty "VISIBLE", 1, "FALSE"
            .FunctButt1.ChangeProperty "VISIBLE", 2, "FALSE"
            .FunctButt1.ChangeProperty "VISIBLE", 3, "FALSE"
          End If
         
        .Caption = txtBanco_Des & " Cuenta " & txtCuenta_Des & " - " & GridEX1.Value(GridEX1.Columns("Transaccion").Index)
        .strSQL = "Fi_Muestra_Detalle_Mov_Bancarios " & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index)
        .intNum_Transaccion = GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index)
        .strCod_Transaccion = GridEX1.Value(GridEX1.Columns("Cod_Transaccion").Index)
        .sFlg_ChequeDiversos = GridEX1.Value(GridEX1.Columns("Flg_ChequeDiversos").Index)
        .Buscar
        .Show 1
        Buscar
        Call GridEX1.Find(GridEX1.Columns("Num_Transaccion").Index, jgexEqual, .intNum_Transaccion)
      End With
    Case "GENCARTA"
        If GridEX1.RowCount = 0 Then Exit Sub
        If GridEX1.Value(GridEX1.Columns("Cod_Transaccion").Index) <> "014" Then
          Carga_Carta frmGeneraCarta
        Else
          Carga_Carta frmGeneraCartaDocs
        End If
    Case "IMPRIMECARTA"
        If GridEX1.RowCount = 0 Then Exit Sub
        If Val(GridEX1.Value(GridEX1.Columns("num_carta").Index)) = 0 Then Exit Sub
        Call Imprime_Cartas
    Case "REVERSION"
        If GridEX1.RowCount = 0 Then Exit Sub
        Reversion
    Case "ANULACION"
        If GridEX1.RowCount = 0 Then Exit Sub
        Me.fraAnulacion.Visible = True
    Case "CONCILIACION"
        If GridEX1.RowCount = 0 Then Exit Sub
        If GridEX1.Value(GridEX1.Columns("Num_Transaccion_Conciliacion").Index) <> 0 Then
            Aviso "Transacción ha sido marcada como múltiple. Verificar", 1
            Exit Sub
        End If
        
        txtTipo_Cambio.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_Transaccion (" & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index) & ",'" & dtpFec_Conciliacion.Value & "')", cCONNECT)
        txtTipo_Cambio_Otros.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_Otros_Transaccion (" & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index) & ",'" & dtpFec_Conciliacion.Value & "','EUR')", cCONNECT)
        
        Me.fraConciliacionBancaria.Visible = True
    Case "REVCONCILIACION"
        If GridEX1.RowCount = 0 Then Exit Sub
        RevConciliacion
    Case "VOUCHER"
        If GridEX1.RowCount = 0 Then Exit Sub

        MuestraVoucher
    Case "CONCILMULTIPLE"
        If GridEX1.RowCount = 0 Then Exit Sub
        chkCertifReservados.Value = "0"
        
        If UCase(GridEX1.Value(GridEX1.Columns("SEL.").Index)) = 0 Then
            Aviso "Conciliación múltiple exige que transacción Principal se encuetre Marcada.Verificar", 1
            Exit Sub
        End If
        
        If UCase(GridEX1.Value(GridEX1.Columns("Flg_ConciliacionMultiple").Index)) = "S" Then
            txtTipo_CambioMult.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_Transaccion (" & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index) & ",'" & dtpFec_ConciliacionMult.Value & "')", cCONNECT)
            txtTipo_Cambio_OtrosMult.Text = DevuelveCampo("SELECT dbo.FI_ObtieneTipoCambio_Otros_Transaccion (" & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index) & ",'" & dtpFec_ConciliacionMult.Value & "','EUR')", cCONNECT)
            Me.optSIAgrupa.Value = True
            Me.fraConciliacionBancariaMult.Visible = True
        End If
    Case "DESMARCARMULT"
        If GridEX1.RowCount = 0 Then Exit Sub
        If UCase(GridEX1.Value(GridEX1.Columns("Flg_ConciliacionMultiple").Index)) = "S" Then
            DesMarcarConciliacionMultiple
        End If
    Case "REEMPLAZACERTIF"
        If GridEX1.RowCount = 0 Then Exit Sub
        ReemplazaCertificadoRetencionIGV
    Case "SALIR"
       Unload Me
    End Select
Exit Sub
Resume
HandlerError:
  errores err.Number
End Sub

Sub Carga_Form_Mov(frmMov As Form)
Dim sFlg_Gererar_Pago_Directamente As String

  Load frmMov
  With frmMov
    .StrOption = "I"
    .strCod_Transaccion = strCod_Transaccion
    .intNum_Transaccion = 0
    .Caption = "Adicion Movimiento " & DevuelveCampo("Select Descripcion From FI_Tipo_Transaccion Where Cod_Transaccion = '" & strCod_Transaccion & "'", cCONNECT)
    .txtFec_Operacion.Text = DevuelveCampo("Select Getdate()", cCONNECT)
    .txtTipo_Cambio = DevuelveCampo("Select dbo.SM_OBTIENE_TIPO_CAMBIO('" & .txtFec_Operacion.Text & "')", cCONNECT)
    .txtOtro_Tipo_Cambio = DevuelveCampo("Select dbo.SM_OBTIENE_TIPO_CAMBIO_EUROS('" & .txtFec_Operacion.Text & "')", cCONNECT)
    sFlg_Gererar_Pago_Directamente = DevuelveCampo("Select Flg_Gererar_Pago_Directamente FROM CN_CONTROL_ADICIONAL ", cCONNECT)
    .txtFec_Operacion.Text = txtFec_Ini.Value
    
    If UCase(frmMov.Name) = "FRMREGMOVCHEQUESDIVERSOS" Or UCase(frmMov.Name) = "FRMREGMOVCHEQUESDIVERSOSALL" Then
        If sFlg_Gererar_Pago_Directamente = "S" Then
            .fraCheque.Visible = True
        Else
            .fraCheque.Visible = False
        End If
    End If
    Set .oParent = Me
    .txtBanco_Origen_Cod = txtBanco_Cod
    .txtBanco_Origen_Des = txtBanco_Des
    .txtCuenta_Origen_Cod = txtCuenta_Cod
    .txtCuenta_Origen_Des = txtCuenta_Des
    If .txtBanco_Origen_Cod.Enabled Then
        .txtBanco_Origen_Cod.TabIndex = 0
    End If
    .Show 1
    If .intNum_Transaccion <> 0 Then
      Buscar
      Call GridEX1.Find(GridEX1.Columns("Num_Transaccion").Index, jgexEqual, .intNum_Transaccion)
    End If
  End With
End Sub

Sub Carga_Form_Mov_Upd(frmMov As Form, strTipo As String)

Dim Rs As New ADODB.Recordset
Dim sFlg_Gererar_Pago_Directamente  As String
Set Rs = CargarRecordSetDesconectado("Fi_Muestra_Mov_Bancario " & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index), cCONNECT)

  Load frmMov
  With frmMov
    .Caption = "Modifica Movimiento " & DevuelveCampo("Select Descripcion From FI_Tipo_Transaccion Where Cod_Transaccion = '" & strCod_Transaccion & "'", cCONNECT)
    .StrOption = "U"
    
    .txtBanco_Origen_Cod.Enabled = False
    .txtBanco_Origen_Des.Enabled = False
    .txtCuenta_Origen_Cod.Enabled = False
    .txtCuenta_Origen_Des.Enabled = False
    .txtFec_Operacion.Enabled = False
    .txtTipo_Cambio.Enabled = False
    .txtOtro_Tipo_Cambio.Enabled = False
    
    .strCod_Transaccion = Rs!Cod_Transaccion
    .intNum_Transaccion = Rs!Num_Transaccion
    .txtFec_Operacion.Text = Rs!Fec_Creacion
    .txtTipo_Cambio.Text = Rs!Tipo_Cambio
    .txtOtro_Tipo_Cambio.Text = Rs!Tipo_Cambio
    .txtBanco_Origen_Cod.Text = Rs!Cod_Banco
    .txtBanco_Origen_Des.Text = Rs!Banco_Origen
    .txtCuenta_Origen_Cod.Text = Rs!Sec_Cuenta_Banco
    .txtCuenta_Origen_Des.Text = Rs!Cuenta_Origen
    .txtObservacion.Text = Rs!Observaciones
    
    If UCase(frmMov.Name) = "FRMREGMOVMANTTRANS" Then
      .txtSec_Chequera = GridEX1.Value(GridEX1.Columns("SEC_CHEQUERA").Index)
      .txtSer_Cheque = GridEX1.Value(GridEX1.Columns("SER_CHEQUE").Index)
      .txtNum_Cheque = GridEX1.Value(GridEX1.Columns("NUM_CHEQUE").Index)
    End If
    sFlg_Gererar_Pago_Directamente = DevuelveCampo("Select Flg_Gererar_Pago_Directamente FROM CN_CONTROL_ADICIONAL ", cCONNECT)
    
    
    Select Case strTipo
    Case Is = 1
      .txtBanco_Destino_Cod.Text = Rs!Cod_Banco_Destino
      .txtBanco_Destino_Des.Text = Rs!Banco_Destino
      .txtCuenta_Destino_Cod.Text = Rs!Sec_Cuenta_Banco_Destino
      .txtCuenta_Destino_Des.Text = Rs!Cuenta_Destino
      .txt_Importe.Text = Rs!Importe
      
      .txtBanco_Destino_Cod.Enabled = False
      .txtBanco_Destino_Des.Enabled = False
      .txtCuenta_Destino_Cod.Enabled = False
      .txtCuenta_Destino_Des.Enabled = False
      .txt_Importe.Enabled = False
    Case Is = 3
      .txt_Importe.Text = Rs!Importe
      .txtCod_TipAne.Text = Rs!Cod_TipAnex
      .txtDes_TipAne.Text = Rs!Cliente
      .txtNum_Ruc.Text = Rs!Ruc
      .txtCuenta_Destino.Text = Rs!Nro_Cuenta_Pagador
      .txt_Importe.Text = Rs!Importe
      
      .txtCod_TipAne.Enabled = False
      .txtDes_TipAne.Enabled = False
      .txtNum_Ruc.Enabled = False
      .txtCuenta_Destino.Enabled = False
      .txt_Importe.Enabled = False
    Case Is = 4
      .txt_Importe.Text = Rs!Importe
      .txtCod_TipAne.Text = Rs!Cod_TipAnex
      .txtDes_TipAne.Text = Rs!Cliente
      .txtNum_Ruc.Text = Rs!Ruc
      .txt_Importe.Text = Rs!Importe
      .txtInter_Banco.Text = Rs!Nom_Banco_Intermediario
      .txtInter_Cuenta.Text = Rs!Nro_Cuenta_Intermediario
      .txtInter_Codigos.Text = Rs!Cod_Banco_Intermediario
      .txtPaga_Banco.Text = Rs!Nom_Banco_Pagador
      .txtPaga_Cuenta.Text = Rs!Nro_Cuenta_Pagador
      .txtPaga_Codigos.Text = Rs!Cod_Banco_Pagador
      
      .txtCod_TipAne.Enabled = False
      .txtDes_TipAne.Enabled = False
      .txtNum_Ruc.Enabled = False
      .txt_Importe.Enabled = False
    
    Case Is = 5
      .txtCod_TipAne.Text = Rs!Cod_TipAnex
      .txtDes_TipAne.Text = Rs!Cliente
      .txtNum_Ruc.Text = Rs!Ruc
      
      .txtCod_TipAne.Enabled = False
      .txtDes_TipAne.Enabled = False
      .txtNum_Ruc.Enabled = False
    Case Is = 6
      .txtCod_TipAne.Text = Rs!Cod_TipAnex
      .txtDes_TipAne.Text = Rs!Cliente
      .txtNum_Ruc.Text = Rs!Ruc
      .txtSec_Chequera.Text = Rs!Sec_Chequera
      .txtDes_Chequera.Text = Rs!Chequera
      .strCod_Anxo = Rs!Cod_Anxo
      .txtCod_TipAne.Enabled = False
      .txtDes_TipAne.Enabled = False
      .txtNum_Ruc.Enabled = False
      .txtSec_Chequera.Enabled = False
      .txtDes_Chequera.Enabled = False


    
        If sFlg_Gererar_Pago_Directamente = "S" Then
            .fraCheque.Visible = True
        Else
            .fraCheque.Visible = False
        End If
        
        .txtSer_Cheque = RTrim(Rs!Ser_Cheque)
        .txtNum_Cheque = RTrim(Rs!Num_Cheque)
    Case Is = 7
      .txtCod_TipAne.Text = Rs!Cod_TipAnex
      .txtDes_TipAne.Text = Rs!Cliente
      .txtNum_Ruc.Text = Rs!Ruc
      .txtSec_Chequera.Text = Rs!Sec_Chequera
      .txtDes_Chequera.Text = Rs!Chequera
      .strCod_Anxo = Rs!Cod_Anxo
'      .txtCod_TipAne.Enabled = False
'      .txtDes_TipAne.Enabled = False
''      .txtNum_Ruc.Enabled = False
      .txtSec_Chequera.Enabled = False
      .txtDes_Chequera.Enabled = False


    
        If sFlg_Gererar_Pago_Directamente = "S" Then
            .fraCheque.Visible = True
        Else
            .fraCheque.Visible = False
        End If
        
        .txtSer_Cheque = RTrim(Rs!Ser_Cheque)
        .txtNum_Cheque = RTrim(Rs!Num_Cheque)
    
    End Select
    Set .oParent = Me
    .Show 1
    If .intNum_Transaccion <> 0 Then
      Buscar
      Call GridEX1.Find(GridEX1.Columns("Num_Transaccion").Index, jgexEqual, .intNum_Transaccion)
    End If
  End With
End Sub

Sub Carga_Carta(frmMov As Form)

  If GridEX1.RowCount = 0 Then Exit Sub
  If Trim(GridEX1.Value(GridEX1.Columns("Nro_Carta").Index)) <> "" Then
    MsgBox "Esta Movimiento ya tiene generado una carta", vbInformation, "AVISO"
    Exit Sub
  End If
  Load frmMov
  With frmMov
    .Caption = txtBanco_Des & " Cuenta " & txtCuenta_Des & " - " & GridEX1.Value(GridEX1.Columns("Transaccion").Index)
    .intNum_Transaccion = GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index)
    .txtFec_Operacion.Text = GridEX1.Value(GridEX1.Columns("Fec_Operacion").Index)
    .txtDestinatario = DevuelveCampo("Select Contacto From Tg_Banco Where Cod_Banco = '" & GridEX1.Value(GridEX1.Columns("Cod_Banco").Index) & "'", cCONNECT)
    .Show 1
    Buscar
    Call GridEX1.Find(GridEX1.Columns("Num_Transaccion").Index, jgexEqual, .intNum_Transaccion)
  End With
  
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
  Buscar
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            MuestraVoucher2
        Case "CANCELAR"
            Me.fraAsiento.Visible = False
    End Select
End Sub

Private Sub FunctButt4_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            Anulacion
        Case "CANCELAR"
            Me.fraAnulacion.Visible = False
    End Select
End Sub

Private Sub FunctButt5_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

On Error GoTo HandlerError

Dim Msg As Variant, intNum_Transaccion As Long


If GridEX1.RowCount = 0 Then Exit Sub

Select Case ActionName

Dim strTipo As String


  
Case "MODMOV"
  strTipo = DevuelveCampo("Select Flg_Formulario From FI_Tipo_Transaccion Where Cod_Transaccion = '" & GridEX1.Value(GridEX1.Columns("Cod_Transaccion").Index) & "'", cCONNECT)
  With frmRegMovSelTrans
    Select Case strTipo
    Case Is = "1"
      Carga_Form_Mov_Upd frmRegMovMantTrans, strTipo
      
    Case Is = "2"
      Carga_Form_Mov_Upd frmRegMovMantFinan, strTipo
    Case Is = "3"
      Carga_Form_Mov_Upd frmRegMovMantTransPago, strTipo
    Case Is = "4"
      Carga_Form_Mov_Upd frmRegMovMantTransPagoOtro, strTipo
    Case Is = "5"
      Carga_Form_Mov_Upd frmRegMovMantDiversos, strTipo
    Case Is = "6"
      Carga_Form_Mov_Upd frmRegMovChequesDiversos, strTipo
    Case Is = "7"
      Carga_Form_Mov_Upd frmRegMovChequesDiversosAll, strTipo
    End Select
  End With
  
Case "MODCARTA"
  If Val(GridEX1.Value(GridEX1.Columns("num_carta").Index)) = 0 Then Exit Sub
  If GridEX1.Value(GridEX1.Columns("Cod_Transaccion").Index) <> "014" And GridEX1.Value(GridEX1.Columns("Nro_Carta").Index) <> "" Then
    Load frmGeneraCarta
    With frmGeneraCarta
      .Caption = txtBanco_Des & " Cuenta " & txtCuenta_Des & " - " & GridEX1.Value(GridEX1.Columns("Transaccion").Index) & " Carta Nro :" & GridEX1.Value(GridEX1.Columns("Nro_Carta").Index)
      .intNum_Transaccion = GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index)
      .txtFec_Operacion.Text = GridEX1.Value(GridEX1.Columns("Fec_Carta").Index)
      .txtDestinatario = GridEX1.Value(GridEX1.Columns("Destinatario").Index)
      .txtObservacion = GridEX1.Value(GridEX1.Columns("Parrafo1").Index)
      .txtObservacion1 = GridEX1.Value(GridEX1.Columns("Parrafo2").Index)
      .txtObservacion2 = GridEX1.Value(GridEX1.Columns("Parrafo3").Index)
      .Show 1
      Buscar
      Call GridEX1.Find(GridEX1.Columns("Num_Transaccion").Index, jgexEqual, .intNum_Transaccion)
    End With
  End If
Case "ANULACARTA"
  If Val(GridEX1.Value(GridEX1.Columns("num_carta").Index)) = 0 Then Exit Sub
  If MsgBox("Esta Seguro de Anular la Carta de este Movimiento", vbYesNo, "IMPORTANTE") = vbYes Then
     ExecuteCommandSQL cCONNECT, "Fi_Anula_Carta_Movimiento " & GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index)
     intNum_Transaccion = GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index)
     Buscar
     Call GridEX1.Find(GridEX1.Columns("Num_Transaccion").Index, jgexEqual, intNum_Transaccion)
  End If
End Select

Exit Sub

Resume

HandlerError:
  errores err.Number
End Sub


Private Sub FunctButtMult_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            ConciliacionMultiple
        Case "CANCELAR"
            Me.fraConciliacionBancariaMult.Visible = False
    End Select
End Sub

Private Sub GridEX1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
    If GridEX1.Columns("Sel.").Index <> ColIndex Then
        Cancel = True
    Else
        If UCase(GridEX1.Value(GridEX1.Columns("Flg_TipoCambio_Negociado").Index)) = "S" Then
             Cancel = True
        Else
            Cancel = False
        End If
    End If
End Sub

Private Sub OptAMN_Click()
    sOpcion = "4"
    GrdSaldo.Visible = False
End Sub

Private Sub optBanco_Click()
    sOpcion = "1"
    GrdSaldo.Visible = False
End Sub

Private Sub optNum_Transaccion_Click()
    sOpcion = "2"
    GrdSaldo.Visible = False
End Sub

Private Sub optTipo_Transaccion_Click()
    sOpcion = "3"
    GrdSaldo.Visible = False
End Sub

Private Sub txtBanco_Cod_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
  Call Busca_Opcion("Cod_Banco", "Nom_Banco", " TG_Banco Where Flg_Operativo = '*' and ", txtBanco_Cod, txtBanco_Des, 1, Me)
    'txtCuenta_Cod = ""
    'txtCuenta_Des = ""
  End If
End Sub

Private Sub txtBanco_Des_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
      Call Busca_Opcion("Cod_Banco", "Nom_Banco", " TG_Banco Where Flg_Operativo = '*' and ", txtBanco_Cod, txtBanco_Des, 2, Me)
  'txtCuenta_Cod = ""
  'txtCuenta_Des = ""
End If
End Sub

Private Sub txtCod_TipDoc_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cod_TipDocCancelacion", "Des_TipDocCancelacion", "FI_TipDoc_Cancelacion where ", txtCod_TipDoc, txtDes_TipDoc, 1, Me)
End Sub

Private Sub TxtCod_TipoDiario_KeyPress(KeyAscii As Integer)
    OptAMN.Value = True
    If KeyAscii = 13 Then
        Call Busca_SubDiario("1")
    End If
    
End Sub

Private Sub txtCuenta_Cod_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    txtCuenta_Cod = Format(txtCuenta_Cod, "000")
    Call Busca_Opcion_Cuenta("Sec_Cuenta_Banco", "cod_cuenta", "Tg_Bancos_Cuentas where Cod_Banco ='" & txtBanco_Cod.Text & "' and ", txtCuenta_Cod, txtCuenta_Des, 1, Me)
  End If
End Sub

Private Sub txtCuenta_Cod_LostFocus()
  txtCuenta_Cod = Format(txtCuenta_Cod, "000")
End Sub

Private Sub txtCuenta_Des_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion_Cuenta("Sec_Cuenta_Banco", "cod_cuenta", "Tg_Bancos_Cuentas where Cod_Banco ='" & txtBanco_Cod & "' and ", txtCuenta_Cod, txtCuenta_Des, 2, Me)
End Sub

Private Sub txtDes_TipDoc_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cod_TipDocCancelacion", "Des_TipDocCancelacion", "FI_TipDoc_Cancelacion where ", txtCod_TipDoc, txtDes_TipDoc, 2, Me)
End Sub

Private Sub txtFec_Ini_Change()
  GridEX1.ClearFields
  txtFec_Fin.Value = txtFec_Ini.Value
End Sub

Private Sub txtNum_Docum_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtNum_Docum_LostFocus()
  'txtNum_Docum = Format(txtNum_Docum, "00000000")
End Sub

Private Sub txtNum_Transaccion_KeyPress(KeyAscii As Integer)
    optNum_Transaccion.Value = True
    If KeyAscii = vbKeyReturn Then
        FunctButt2.SetFocus
    End If
End Sub

Private Sub TxtNumReg_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        FunctButt2.SetFocus
    End If
End Sub

Private Sub txtSer_Docum_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtSer_Docum_LostFocus()
  'txtSer_Docum = Format(txtSer_Docum, "000")
End Sub

Private Sub Reversion()
On Error GoTo errx
Dim sSQL As String
Dim vConfirma As Variant

vConfirma = MsgBox("Confirma REVERSION DE MOVIMIENTO BANCARIO SELECCIONADO ?", vbYesNo + vbQuestion, "REVERSION")
If vConfirma = vbNo Then Exit Sub

sSQL = "FI_Revierte_Movimiento_Bancario1 '$' ,'$' ,'$'"
sSQL = VBsprintf(sSQL, GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index), vusu, ComputerName())
ExecuteCommandSQL cCONNECT, sSQL
Mensaje kMESSAGE_INF_PROCESS_SATISFACTO
Buscar
Exit Sub
errx:
    errores err.Number
End Sub

Private Sub Anulacion()
On Error GoTo errx
Dim sSQL As String
Dim vConfirma  As Variant

vConfirma = MsgBox("Confirma ANULACION DE MOVIMIENTO BANCARIO SELECCIONADO ?", vbYesNo + vbQuestion, "REVERSION")
If vConfirma = vbNo Then Exit Sub

sSQL = "FI_Anula_Movimiento_Bancario1 '$' , '$' ,'$' ,'$'"
sSQL = VBsprintf(sSQL, GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index), dtpFec_Anulacion.Value, vusu, ComputerName())
ExecuteCommandSQL cCONNECT, sSQL
Mensaje kMESSAGE_INF_PROCESS_SATISFACTO
Me.fraAnulacion.Visible = False
Buscar
Exit Sub
errx:
    errores err.Number
End Sub

Private Sub Conciliacion()
On Error GoTo errx
Dim sSQL As String
Dim iFila As Long
Dim i As Long
Dim vConfirma As Variant

If GridEX1.RowCount = 0 Then Exit Sub

iFila = GridEX1.Row

If UCase(GridEX1.Value(GridEX1.Columns("Flg_TipoCambio_Negociado").Index)) = "S" Then
    vConfirma = MsgBox("Confirma Conciliación Bancaria de este Movimiento Bancario ?", vbYesNo + vbQuestion, "CONFIRMACION")
    If vConfirma = vbNo Then Exit Sub
    
    sSQL = "FI_Conciliacion_Movimientos1 '$' , '$' ,'$' ,'$'"
    sSQL = VBsprintf(sSQL, GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index), dtpFec_Conciliacion.Value, txtTipo_Cambio.Text, txtTipo_Cambio_Otros.Text)
    ExecuteCommandSQL cCONNECT, sSQL
    
Else
    vConfirma = MsgBox("Confirma Conciliación Bancaria MULTIPLE (Todos los movimientos marcados)?", vbYesNo + vbQuestion, "CONFIRMACION")
    If vConfirma = vbNo Then Exit Sub

    GridEX1.Row = 1
    For i = 1 To Me.GridEX1.RowCount
        If GridEX1.Value(GridEX1.Columns("SEL.").Index) <> 0 Then
            sSQL = "FI_Conciliacion_Movimientos1 '$' , '$' ,'$' ,'$'"
            sSQL = VBsprintf(sSQL, GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index), dtpFec_Conciliacion.Value, txtTipo_Cambio.Text, txtTipo_Cambio_Otros.Text)
            ExecuteCommandSQL cCONNECT, sSQL
        End If
        GridEX1.MoveNext
    Next
End If
Call Buscar
GridEX1.Row = iFila

Mensaje kMESSAGE_INF_PROCESS_SATISFACTO
Me.fraConciliacionBancaria.Visible = False
Buscar
Exit Sub
errx:
    errores err.Number
End Sub

Private Sub RevConciliacion()
On Error GoTo errx
Dim sSQL As String

sSQL = "FI_Revierte_Conciliacion_Movimientos1 '$' "
sSQL = VBsprintf(sSQL, GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index))
ExecuteCommandSQL cCONNECT, sSQL
Mensaje kMESSAGE_INF_PROCESS_SATISFACTO

Buscar
Exit Sub

errx:
    errores err.Number
End Sub

Private Sub MuestraVoucher()
On Error GoTo errx
Dim sSQL As String
Dim rsAsientos As ADODB.Recordset

sSQL = "FI_Muestra_Data_Asientos $"
sSQL = VBsprintf(sSQL, GridEX1.Value(GridEX1.Columns("num_Transaccion").Index))

lstAsientos.Clear
Set rsAsientos = GetDataSet(cCONNECT, sSQL)
If Not rsAsientos Is Nothing Then
    If RTrim(rsAsientos!Cod_TipoDiario) <> "" Then
        lstAsientos.AddItem "Voucher Original" & Space(200) & "1"
    End If
    
    If RTrim(rsAsientos!Cod_tipoDiario_Diferido) <> "" Then
        lstAsientos.AddItem "Voucher Diferido" & Space(200) & "2"
    End If
    
    If RTrim(rsAsientos!Cod_tipoDiario_Extorno) <> "" Then
        lstAsientos.AddItem "Voucher Extorno" & Space(200) & "3"
    End If
    rsAsientos.Close
End If
Set rsAsientos = Nothing

If lstAsientos.ListCount = 1 Then
    lstAsientos.ListIndex = 0
    MuestraVoucher2
Else
    Me.fraAsiento.Visible = True
End If

Exit Sub
errx:
    errores err.Number
End Sub



Private Sub MuestraVoucher2()
On Error GoTo errx
Dim sSQL As String
Dim rsAsientos As ADODB.Recordset


sSQL = "FI_Muestra_Data_Asientos $"
sSQL = VBsprintf(sSQL, GridEX1.Value(GridEX1.Columns("num_Transaccion").Index))

Set rsAsientos = GetDataSet(cCONNECT, sSQL)

If lstAsientos.ListIndex <> -1 Then
    If Right(lstAsientos.List(lstAsientos.ListIndex), 1) = "1" Then
        sCod_TipoDiario = rsAsientos!Cod_TipoDiario
        sAno = rsAsientos!Ano_Contable
        sMes = rsAsientos!Mes_Contable
        lNum_Registro = rsAsientos!Num_Registro
                
    End If
    
    If Right(lstAsientos.List(lstAsientos.ListIndex), 1) = "2" Then
        sCod_TipoDiario = rsAsientos!Cod_tipoDiario_Diferido
        sAno = rsAsientos!Ano_contable_Diferido
        sMes = rsAsientos!Mes_Contable_Diferido
        lNum_Registro = rsAsientos!num_Registro_Diferido
        
        
    End If
    
    If Right(lstAsientos.List(lstAsientos.ListIndex), 1) = "3" Then
        sCod_TipoDiario = rsAsientos!Cod_tipoDiario_Extorno
        sAno = rsAsientos!Ano_contable_Extorno
        sMes = rsAsientos!Mes_Contable_Extorno
        lNum_Registro = rsAsientos!num_Registro_Extorno
                
    End If
    rsAsientos.Close
Else
    sCod_TipoDiario = ""
    sAno = ""
    sMes = ""
    lNum_Registro = 0
End If
Set rsAsientos = Nothing

    Load frmShowVoucher
    frmShowVoucher.sCod_TipoDiario = sCod_TipoDiario
    frmShowVoucher.sAno = sAno
    frmShowVoucher.sMes = sMes
    frmShowVoucher.lNum_Registro = lNum_Registro
    frmShowVoucher.sTipoAsiento = Right(lstAsientos.List(lstAsientos.ListIndex), 1)
    frmShowVoucher.lNum_Transaccion = GridEX1.Value(GridEX1.Columns("num_Transaccion").Index)
    frmShowVoucher.dImporte = GridEX1.Value(GridEX1.Columns("Importe").Index)
    frmShowVoucher.sFlg_Status = GridEX1.Value(GridEX1.Columns("Stat_DocCancel").Index)
    frmShowVoucher.CHEQUE = RTrim(GridEX1.Value(GridEX1.Columns("num_cheque").Index))
    frmShowVoucher.Buscar
    frmShowVoucher.Show vbModal
    Set frmShowVoucher = Nothing
    
    Me.fraAsiento.Visible = False


Exit Sub
errx:
    errores err.Number

End Sub

Private Sub Imprime_Cartas()
On Error GoTo Errox
Dim sSQL As String
Dim oo As Object
Dim Ruta As String

    
    If GridEX1.Value(GridEX1.Columns("Cod_Transaccion").Index) = "014" Then
        sSQL = "Fi_Muestra_Info_Carta_Letras " & Val(GridEX1.Value(GridEX1.Columns("num_carta").Index))
    Else
        sSQL = "Fi_Muestra_Info_Carta " & Val(GridEX1.Value(GridEX1.Columns("num_carta").Index))
    End If

    Ruta = vRuta & "\RptCartas.xlt"
    
    Set oo = CreateObject("excel.application")
    oo.workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    
    oo.run "Reporte", Val(GridEX1.Value(GridEX1.Columns("num_carta").Index)), sSQL, cCONNECT
    Set oo = Nothing
    
    Exit Sub
Errox:
    errores err.Number
    GridEX1.Redraw = True
End Sub

Private Sub ChkSeleccionar_Click()
GridEX1.Row = 1
Dim i As Long

For i = 1 To GridEX1.RowCount
   If UCase(GridEX1.Value(GridEX1.Columns("Flg_TipoCambio_Negociado").Index)) = "S" Then
        GridEX1.Value(GridEX1.Columns("Sel.").Index) = "0"
   Else
        If ChkSeleccionar.Value Then
            GridEX1.Value(GridEX1.Columns("Sel.").Index) = "1"
        Else
            GridEX1.Value(GridEX1.Columns("Sel.").Index) = "0"
        End If
   End If
   GridEX1.MoveNext
Next
GridEX1.Row = 1
End Sub

Private Sub ConciliacionMultiple()
On Error GoTo errx
Dim sSQL As String
Dim iFila As Long
Dim i As Long
Dim vConfirma As Variant
Dim lTransaccionPrincipal  As Long
Dim sFlg_Agrupado As String
Dim sUsarCertificadoReservados As String

If optSIAgrupa Then
    sFlg_Agrupado = "S"
Else
    sFlg_Agrupado = "N"
End If
If GridEX1.RowCount = 0 Then Exit Sub

If chkCertifReservados.Value = "1" Then
 sUsarCertificadoReservados = "S"
Else
 sUsarCertificadoReservados = "N"
End If

iFila = GridEX1.Row

If UCase(GridEX1.Value(GridEX1.Columns("Flg_TipoCambio_Negociado").Index)) = "S" Then
    Aviso "Transacción no permitida para este tipo de movimiento. Verificar ", 1
    Exit Sub
Else
    vConfirma = MsgBox("Confirma Conciliación Bancaria MULTIPLE (Todos los movimientos marcados)?", vbYesNo + vbQuestion, "CONFIRMACION")
    If vConfirma = vbNo Then Exit Sub
    lTransaccionPrincipal = GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index)
    
    GridEX1.Row = 1
    For i = 1 To Me.GridEX1.RowCount
        If GridEX1.Value(GridEX1.Columns("SEL.").Index) <> 0 Then
            sSQL = "FI_MarcaTransacConciliacionMultiple  $,$"
            sSQL = VBsprintf(sSQL, GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index), lTransaccionPrincipal)
            ExecuteCommandSQL cCONNECT, sSQL
        End If
        GridEX1.MoveNext
    Next
    sSQL = "FI_Conciliacion_Movimientos2  $,'$',$,$ ,'$', '$'"
    sSQL = VBsprintf(sSQL, lTransaccionPrincipal, dtpFec_ConciliacionMult.Value, txtTipo_CambioMult.Text, txtTipo_Cambio_OtrosMult.Text, sFlg_Agrupado, sUsarCertificadoReservados)
    
    ExecuteCommandSQL cCONNECT, sSQL
    
End If
Call Buscar
GridEX1.Row = iFila

Mensaje kMESSAGE_INF_PROCESS_SATISFACTO
Me.fraConciliacionBancariaMult.Visible = False
Buscar
Exit Sub
errx:
    errores err.Number
End Sub


Private Sub DesMarcarConciliacionMultiple()
On Error GoTo errx
Dim sSQL As String

sSQL = "FI_DesMarcaTransacConciliacionMultiple '$' "
sSQL = VBsprintf(sSQL, GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index))
ExecuteCommandSQL cCONNECT, sSQL
Mensaje kMESSAGE_INF_PROCESS_SATISFACTO
Buscar
Exit Sub
errx:
    errores err.Number
End Sub

Private Sub ReemplazaCertificadoRetencionIGV()
On Error GoTo errx
Dim sSQL As String
Dim vConfirma As Variant

vConfirma = MsgBox("Confirma ANULACION Y REEEMPLAZO DE LOS CERTIFICADOS DE RETENCION IGV DE ESTA TRANSACCION BANCARIA?", vbYesNo + vbQuestion, "CONFIRMACION")
If vConfirma = vbNo Then Exit Sub

vConfirma = MsgBox("ESTE PROCESO ES IRREVERSIBLE, Confirma CAMBIO DE TODOS LOS CERTIFICADOS INVOLUCRADOS ?", vbYesNo + vbQuestion, "CONFIRMACION")
If vConfirma = vbNo Then Exit Sub

sSQL = "FI_Reemplaza_Certificados_Retencion '$' ,'$'"
sSQL = VBsprintf(sSQL, GridEX1.Value(GridEX1.Columns("Num_Transaccion").Index), vusu)
ExecuteCommandSQL cCONNECT, sSQL
Mensaje kMESSAGE_INF_PROCESS_SATISFACTO
Buscar

Exit Sub
errx:
    errores err.Number
End Sub

Private Sub txtTansac_Cod_KeyPress(KeyAscii As Integer)
  optTipo_Transaccion.Value = True
  If KeyAscii = 13 Then
    Call Busca_Opcion("Cod_Transaccion", "Descripcion", " Fi_Tipo_Transaccion where ", txtTansac_Cod, txtTansac_Des, 1, Me)
    FunctButt2.SetFocus
  End If
End Sub

Private Sub txtTansac_Des_KeyPress(KeyAscii As Integer)
  optTipo_Transaccion.Value = True
  If KeyAscii = 13 Then
    Call Busca_Opcion("Cod_Transaccion", "Descripcion", " Fi_Tipo_Transaccion where ", txtTansac_Cod, txtTansac_Des, 2, Me)
    FunctButt2.SetFocus
  End If
End Sub


Private Sub TxtDes_TipoDiario_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Call Busca_SubDiario("2")
End If
End Sub

Sub Busca_SubDiario(Tipo As String)
Dim oTipo As New frmBusqGeneral3
Dim iCol As Long
Dim rstAux As ADODB.Recordset
Dim strSQL As String

Set oTipo.oParent = Me

If Tipo = "1" Then
    strSQL = "SELECT cod_tipodiario as Codigo, Des_TipoDiario as Descripcion, flg_canjefacturasporpagarconletras as Flg from cn_tipodiario where cod_tipodiario like '" & Trim(TxtCod_TipoDiario.Text) & "%'"
Else
    strSQL = "SELECT cod_tipodiario as Codigo, Des_TipoDiario as Descripcion, flg_canjefacturasporpagarconletras as Flg from cn_tipodiario where des_tipodiario like '%" & Trim(TxtDes_TipoDiario.Text) & "%'"
End If
With oTipo
    Set .oParent = Me
    .SQuery = strSQL
    .CARGAR_DATOS
    .Caption = "Selccionar SubDiario"
    Codigo = ".."
    Set rstAux = .gexLista.ADORecordset
    
    .gexLista.Columns("Codigo").Width = 700
    .gexLista.Columns("Descripcion").Width = 5000

'    For iCol = 3 To .gexLista.Columns.count
'        .gexLista.Columns(iCol).Visible = False
'    Next iCol
    
    If rstAux.RecordCount = 1 Then
        Codigo = Trim(rstAux!Codigo)
        DESCRIPCION = Trim(rstAux!DESCRIPCION)
        TipoAdd = Trim(rstAux!flg)
    End If
    
    If rstAux.RecordCount > 1 Then .Show vbModal
    
    If Codigo <> "" And rstAux.RecordCount > 0 Then
        TxtCod_TipoDiario = Codigo
        TxtDes_TipoDiario = DESCRIPCION
        TxtAnioReg.SetFocus
    End If
End With

Codigo = "": DESCRIPCION = ""
Unload oTipo
Set oTipo = Nothing
rstAux.Close
Set rstAux = Nothing
End Sub



Private Sub TxtAnioReg_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    TxtMesReg.SetFocus
End If
End Sub

Private Sub TxtMesReg_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Me.TxtNumReg.SetFocus
End If
End Sub

Private Sub TxtMesReg_LostFocus()
    TxtMesReg.Text = Format(Trim(TxtMesReg.Text), "00")
End Sub


Private Sub TxtNumReg_LostFocus()
    TxtNumReg.Text = Format(Trim(TxtNumReg.Text), "0000")
End Sub


