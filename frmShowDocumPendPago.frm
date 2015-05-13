VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{144A86C7-1AF0-44BA-9AA8-AF3AAF6043B8}#1.0#0"; "NumBox.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form frmShowDocumPendPago 
   Caption         =   "Autorización de Pago de Documentos"
   ClientHeight    =   9600
   ClientLeft      =   120
   ClientTop       =   1245
   ClientWidth     =   14985
   Icon            =   "frmShowDocumPendPago.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   9600
   ScaleWidth      =   14985
   WindowState     =   2  'Maximized
   Begin VB.Frame fraCanjedeServicios 
      Caption         =   "Asociar Canje de Servicios"
      Height          =   1620
      Left            =   5092
      TabIndex        =   32
      Top             =   5040
      Visible         =   0   'False
      Width           =   4800
      Begin VB.TextBox txtSecuencia 
         Height          =   285
         Left            =   3420
         TabIndex        =   34
         Top             =   315
         Width           =   750
      End
      Begin NumBoxProject.NumBox inpFec_Emi 
         Height          =   285
         Left            =   1185
         TabIndex        =   33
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
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   510
         Left            =   1140
         TabIndex        =   36
         Top             =   840
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmShowDocumPendPago.frx":030A
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label10 
         Caption         =   "Fecha"
         Height          =   255
         Left            =   540
         TabIndex        =   37
         Top             =   330
         Width           =   525
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         Caption         =   "Sec. :"
         Height          =   195
         Left            =   2775
         TabIndex        =   35
         Top             =   345
         Width           =   420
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
      Height          =   1365
      Left            =   60
      TabIndex        =   23
      Top             =   0
      Width           =   14880
      Begin VB.TextBox txtDes_TipAne 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   1245
         TabIndex        =   4
         Top             =   960
         Width           =   4185
      End
      Begin VB.TextBox txtDes_TipAnex 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   3000
         MaxLength       =   11
         TabIndex        =   29
         Top             =   960
         Visible         =   0   'False
         Width           =   1545
      End
      Begin VB.TextBox txtCod_TipAne 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   840
         MaxLength       =   4
         TabIndex        =   28
         Text            =   "P"
         Top             =   960
         Width           =   360
      End
      Begin VB.TextBox txtNum_Ruc 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   6240
         MaxLength       =   11
         TabIndex        =   5
         Top             =   960
         Width           =   1545
      End
      Begin VB.CommandButton cmdBuscar 
         Caption         =   "Buscar"
         Height          =   435
         Left            =   12660
         TabIndex        =   0
         Top             =   270
         Width           =   1545
      End
      Begin MSComCtl2.DTPicker DtFecVencimiento 
         Height          =   315
         Left            =   2415
         TabIndex        =   1
         Top             =   555
         Width           =   2025
         _ExtentX        =   3572
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   105578497
         CurrentDate     =   37543
      End
      Begin MSComCtl2.DTPicker dtpFecEmiIni 
         Height          =   315
         Left            =   6870
         TabIndex        =   2
         Top             =   555
         Width           =   2025
         _ExtentX        =   3572
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   105578497
         CurrentDate     =   37543
      End
      Begin MSComCtl2.DTPicker dtpFecEmiFin 
         Height          =   315
         Left            =   8910
         TabIndex        =   3
         Top             =   555
         Width           =   2025
         _ExtentX        =   3572
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   105578497
         CurrentDate     =   37543
      End
      Begin VB.Label Label28 
         Caption         =   "R.U.C."
         Height          =   255
         Left            =   5640
         TabIndex        =   31
         Top             =   975
         Width           =   615
      End
      Begin VB.Label Label26 
         AutoSize        =   -1  'True
         Caption         =   "Anexo :"
         Height          =   195
         Left            =   120
         TabIndex        =   30
         Top             =   1005
         Width           =   540
      End
      Begin VB.Label Label1 
         Caption         =   "Rango Fecha de Emisión:"
         Height          =   360
         Left            =   5010
         TabIndex        =   27
         Top             =   585
         Width           =   2355
      End
      Begin VB.Label Label7 
         Caption         =   "Autorización Nro :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   5085
         TabIndex        =   26
         Top             =   165
         Width           =   1605
      End
      Begin VB.Label lblNum_Autorizacion 
         Alignment       =   1  'Right Justify
         BackColor       =   &H8000000E&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   6870
         TabIndex        =   25
         Top             =   165
         Width           =   1770
      End
      Begin VB.Label Label9 
         Caption         =   "Maxima Fecha de Vencimiento:"
         Height          =   360
         Left            =   150
         TabIndex        =   24
         Top             =   585
         Width           =   2355
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   0
      TabIndex        =   6
      Top             =   8130
      Width           =   6240
      _ExtentX        =   11007
      _ExtentY        =   1191
      Custom          =   $"frmShowDocumPendPago.frx":039D
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   650
      ControlSeparator=   40
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6540
      Left            =   60
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   1545
      Width           =   14880
      _ExtentX        =   26247
      _ExtentY        =   11536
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
      Column(1)       =   "frmShowDocumPendPago.frx":064C
      Column(2)       =   "frmShowDocumPendPago.frx":0714
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmShowDocumPendPago.frx":07B8
      FormatStyle(2)  =   "frmShowDocumPendPago.frx":08F0
      FormatStyle(3)  =   "frmShowDocumPendPago.frx":09A0
      FormatStyle(4)  =   "frmShowDocumPendPago.frx":0A54
      FormatStyle(5)  =   "frmShowDocumPendPago.frx":0B2C
      FormatStyle(6)  =   "frmShowDocumPendPago.frx":0BE4
      FormatStyle(7)  =   "frmShowDocumPendPago.frx":0CC4
      FormatStyle(8)  =   "frmShowDocumPendPago.frx":0D70
      ImageCount      =   0
      PrinterProperties=   "frmShowDocumPendPago.frx":0E20
   End
   Begin NumBoxProject.NumBox numSaldoSoles 
      Height          =   330
      Left            =   8985
      TabIndex        =   9
      Top             =   9150
      Width           =   1440
      _ExtentX        =   2540
      _ExtentY        =   582
      TypeVal         =   1
      Mask            =   "9999999999"
      Formato         =   "#,###,###,###"
      AllowedMask     =   0
      MaskLen         =   10
      Aling           =   3
      Text            =   "0"
      CanEmpty        =   -1
      ShowError       =   0
      Locked          =   0   'False
      Enabled         =   -1  'True
      BackColor       =   -2147483633
      ForeColor       =   -2147483630
      DecimalNumber   =   0
   End
   Begin NumBoxProject.NumBox numSaldoDolares 
      Height          =   330
      Left            =   10500
      TabIndex        =   10
      Top             =   9150
      Width           =   1440
      _ExtentX        =   2540
      _ExtentY        =   582
      TypeVal         =   1
      Mask            =   "9999999999"
      Formato         =   "#,###,###,###"
      AllowedMask     =   0
      MaskLen         =   10
      Aling           =   3
      Text            =   "0"
      CanEmpty        =   -1
      ShowError       =   0
      Locked          =   0   'False
      Enabled         =   -1  'True
      BackColor       =   -2147483633
      ForeColor       =   -2147483630
      DecimalNumber   =   0
   End
   Begin NumBoxProject.NumBox numMontoSolesAPagar 
      Height          =   330
      Left            =   12030
      TabIndex        =   11
      Top             =   9150
      Width           =   1440
      _ExtentX        =   2540
      _ExtentY        =   582
      TypeVal         =   1
      Mask            =   "9999999999"
      Formato         =   "#,###,###,###"
      AllowedMask     =   0
      MaskLen         =   10
      Aling           =   3
      Text            =   "0"
      CanEmpty        =   -1
      ShowError       =   0
      Locked          =   0   'False
      Enabled         =   -1  'True
      BackColor       =   -2147483633
      ForeColor       =   -2147483630
      DecimalNumber   =   0
   End
   Begin NumBoxProject.NumBox numSaldoSolesProv 
      Height          =   330
      Left            =   8985
      TabIndex        =   17
      Top             =   8745
      Width           =   1440
      _ExtentX        =   2540
      _ExtentY        =   582
      TypeVal         =   1
      Mask            =   "9999999999"
      Formato         =   "#,###,###,###"
      AllowedMask     =   0
      MaskLen         =   10
      Aling           =   3
      Text            =   "0"
      CanEmpty        =   -1
      ShowError       =   0
      Locked          =   0   'False
      Enabled         =   -1  'True
      BackColor       =   -2147483633
      ForeColor       =   -2147483630
      DecimalNumber   =   0
   End
   Begin NumBoxProject.NumBox numSaldoDolaresProv 
      Height          =   330
      Left            =   10500
      TabIndex        =   18
      Top             =   8745
      Width           =   1440
      _ExtentX        =   2540
      _ExtentY        =   582
      TypeVal         =   1
      Mask            =   "9999999999"
      Formato         =   "#,###,###,###"
      AllowedMask     =   0
      MaskLen         =   10
      Aling           =   3
      Text            =   "0"
      CanEmpty        =   -1
      ShowError       =   0
      Locked          =   0   'False
      Enabled         =   -1  'True
      BackColor       =   -2147483633
      ForeColor       =   -2147483630
      DecimalNumber   =   0
   End
   Begin NumBoxProject.NumBox numMontoSolesAPagarProv 
      Height          =   330
      Left            =   12030
      TabIndex        =   19
      Top             =   8745
      Width           =   1440
      _ExtentX        =   2540
      _ExtentY        =   582
      TypeVal         =   1
      Mask            =   "9999999999"
      Formato         =   "#,###,###,###"
      AllowedMask     =   0
      MaskLen         =   10
      Aling           =   3
      Text            =   "0"
      CanEmpty        =   -1
      ShowError       =   0
      Locked          =   0   'False
      Enabled         =   -1  'True
      BackColor       =   -2147483633
      ForeColor       =   -2147483630
      DecimalNumber   =   0
   End
   Begin NumBoxProject.NumBox numMontoDolaresAPagar 
      Height          =   330
      Left            =   13515
      TabIndex        =   20
      Top             =   9150
      Width           =   1440
      _ExtentX        =   2540
      _ExtentY        =   582
      TypeVal         =   1
      Mask            =   "9999999999"
      Formato         =   "#,###,###,###"
      AllowedMask     =   0
      MaskLen         =   10
      Aling           =   3
      Text            =   "0"
      CanEmpty        =   -1
      ShowError       =   0
      Locked          =   0   'False
      Enabled         =   -1  'True
      BackColor       =   -2147483633
      ForeColor       =   -2147483630
      DecimalNumber   =   0
   End
   Begin NumBoxProject.NumBox numMontoDolaresAPagarProv 
      Height          =   330
      Left            =   13515
      TabIndex        =   21
      Top             =   8745
      Width           =   1440
      _ExtentX        =   2540
      _ExtentY        =   582
      TypeVal         =   1
      Mask            =   "9999999999"
      Formato         =   "#,###,###,###"
      AllowedMask     =   0
      MaskLen         =   10
      Aling           =   3
      Text            =   "0"
      CanEmpty        =   -1
      ShowError       =   0
      Locked          =   0   'False
      Enabled         =   -1  'True
      BackColor       =   -2147483633
      ForeColor       =   -2147483630
      DecimalNumber   =   0
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   675
      Left            =   0
      TabIndex        =   7
      Top             =   8865
      Width           =   7290
      _ExtentX        =   12859
      _ExtentY        =   1191
      Custom          =   $"frmShowDocumPendPago.frx":0FF8
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   650
      ControlSeparator=   40
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   7275
      Top             =   8265
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label8 
      Alignment       =   2  'Center
      BackColor       =   &H8000000E&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "AUTORIZADO $"
      ForeColor       =   &H00008000&
      Height          =   330
      Left            =   13515
      TabIndex        =   22
      Top             =   8340
      Width           =   1440
   End
   Begin VB.Label Label6 
      BackColor       =   &H8000000E&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "TOTALGENERAL"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   7260
      TabIndex        =   16
      Top             =   9150
      Width           =   1695
   End
   Begin VB.Label Label5 
      BackColor       =   &H8000000E&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "TOTAL PROVEEDOR"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   7260
      TabIndex        =   15
      Top             =   8640
      Width           =   1695
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      BackColor       =   &H8000000E&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "AUTORIZADO S/."
      ForeColor       =   &H00FF0000&
      Height          =   330
      Left            =   12030
      TabIndex        =   14
      Top             =   8340
      Width           =   1440
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H8000000E&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "SALDO $"
      ForeColor       =   &H00008000&
      Height          =   330
      Left            =   10485
      TabIndex        =   13
      Top             =   8340
      Width           =   1440
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackColor       =   &H8000000E&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "SALDO S/."
      ForeColor       =   &H00FF0000&
      Height          =   330
      Left            =   8985
      TabIndex        =   12
      Top             =   8340
      Width           =   1440
   End
End
Attribute VB_Name = "frmShowDocumPendPago"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim iRowAnterior As Long
Dim iColAnterior As Long
Dim bClickColSelec As Boolean
Dim bCargaGRid As Boolean
Dim bPuedeAutorizar  As Boolean
Public sTipoDocAutorizar As String
Public Codigo As String, DESCRIPCION As String
Public strCod_Anxo As String

Private Sub DtFecVencimiento_Change()
    GridEX1.ClearFields
    dtpFecEmiIni.Value = ""
    dtpFecEmiFin.Value = ""
End Sub

Private Sub dtpFecEmiIni_Change()
    GridEX1.ClearFields
    DtFecVencimiento.Value = ""
    
    dtpFecEmiFin.Value = Date
End Sub

Private Sub Form_Load()
    
    DtFecVencimiento.Value = Date
    DtFecVencimiento.Value = ""
    
    dtpFecEmiIni.Value = Date
    dtpFecEmiIni.Value = ""
    
    dtpFecEmiFin.Value = Date
    dtpFecEmiFin.Value = ""
    
    FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name) & "/SALIR"
    FunctButt2.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name) & "/SALIR"
    
    'InitMessages
    iLanguage = CInt(GetSetting("Visuales", "Settings", "Language", "1"))
    
    If InStr(FunctButt1.FunctionsUser, "AUTORIZARPAGO") <> 0 Or InStr(FunctButt1.FunctionsUser, "AUTORIZARYENVIARPAGO") <> 0 Then
        bPuedeAutorizar = True
    End If
    
    CargarTipoDocumentoaAutorizar
        
    numMontoSolesAPagar.DecimalNumber = 2
    numMontoSolesAPagarProv.DecimalNumber = 2
    numMontoDolaresAPagar.DecimalNumber = 2
    numMontoDolaresAPagarProv.DecimalNumber = 2
    
    numMontoSolesAPagar.ForeColor = &HFF0000
    numMontoSolesAPagarProv.ForeColor = &HFF0000
    
    numMontoDolaresAPagar.ForeColor = &H8000&
    numMontoDolaresAPagarProv.ForeColor = &H8000&
    
    numSaldoSoles.ForeColor = &HFF0000
    numSaldoSolesProv.ForeColor = &HFF0000
    
    numSaldoDolares.ForeColor = &H8000&
    numSaldoDolaresProv.ForeColor = &H8000&
    
    
    numSaldoDolares.DecimalNumber = 2
    numSaldoDolaresProv.DecimalNumber = 2
    numSaldoSoles.DecimalNumber = 2
    numSaldoSolesProv.DecimalNumber = 2
    
    
End Sub

Private Sub cmdBuscar_Click()
    Buscar
End Sub


Public Sub Buscar()

Dim sSQl As String
Dim oGroup As GridEX20.JSGroup
Dim oFormat As JSFormatStyle

sSQl = "SM_MUESTRA_DOCUMENTOS_PENDIENTES_CANCELACION_DETALLE '$','$',$, '$' ,'$' ,$,$"
sSQl = VBsprintf(sSQl, IIf(strCod_Anxo = "", "", txtCod_TipAne), strCod_Anxo, IIf(FixNulos(DtFecVencimiento.Value, vbString) = "", "NULL", Chr(39) & FixNulos(DtFecVencimiento.Value, vbString) & Chr(39)), sTipoDocAutorizar, vusu, _
       IIf(FixNulos(dtpFecEmiIni.Value, vbString) = "", "NULL", Chr(39) & FixNulos(dtpFecEmiIni.Value, vbString) & Chr(39)), _
       IIf(FixNulos(dtpFecEmiFin.Value, vbString) = "", "NULL", Chr(39) & FixNulos(dtpFecEmiFin.Value, vbString) & Chr(39)))

GridEX1.ClearFields

GridEX1.DefaultGroupMode = jgexDGMExpanded
bCargaGRid = False
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQl, cCONNECT)
lblNum_Autorizacion.Caption = GridEX1.Value(GridEX1.Columns("NUM_AUTORIZACION_PAGO").Index)

Set oGroup = GridEX1.Groups.Add(GridEX1.Columns("NOMBRE_PROVEEDOR").Index, jgexSortAscending)

MuestraSubTotales
GridEX1.BackColorRowGroup = &H80000005

numMontoSolesAPagar.DecimalNumber = 2
numMontoSolesAPagarProv.DecimalNumber = 2
numMontoDolaresAPagar.DecimalNumber = 2
numMontoDolaresAPagarProv.DecimalNumber = 2

numMontoSolesAPagar.ForeColor = &HFF0000
numMontoSolesAPagarProv.ForeColor = &HFF0000

numMontoDolaresAPagar.ForeColor = &H8000&
numMontoDolaresAPagarProv.ForeColor = &H8000&

numSaldoSoles.ForeColor = &HFF0000
numSaldoSolesProv.ForeColor = &HFF0000

numSaldoDolares.ForeColor = &H8000&
numSaldoDolaresProv.ForeColor = &H8000&


numSaldoDolares.DecimalNumber = 2
numSaldoDolaresProv.DecimalNumber = 2
numSaldoSoles.DecimalNumber = 2
numSaldoSolesProv.DecimalNumber = 2

GridEX1.Columns("SALDO_SOLES").Format = "#######0.00"
GridEX1.Columns("SALDO_DOLARES").Format = "#######0.00"
GridEX1.Columns("SALDO_OTRA_MONEDA").Format = "#######0.00"

GridEX1.Columns("SEL.").ColumnType = jgexCheckBox
GridEX1.Columns("SEL.").Visible = True
GridEX1.Columns("SEL.").EditType = jgexEditCheckBox
GridEX1.Columns("SEL.").Width = 500


GridEX1.Columns("NUM_CORRE").Visible = False
GridEX1.Columns("NUM_AUTORIZACION_PAGO").Visible = False
GridEX1.Columns("COD_TIPANEX").Visible = False
GridEX1.Columns("COD_ANXO").Visible = False

GridEX1.Columns("ESTADO").Visible = True
GridEX1.Columns("ESTADO").Width = 1290

GridEX1.Columns("SALDO_SOLES_GEN").Visible = False
GridEX1.Columns("SALDO_DOLARES_GEN").Visible = False
GridEX1.Columns("SALDO_OTRA_MONEDA_GEN").Visible = False
GridEX1.Columns("A_PAGAR_SOLES_GEN").Visible = False
GridEX1.Columns("A_PAGAR_DOLARES_GEN").Visible = False
GridEX1.Columns("A_PAGAR_OTRA_MONEDA_GEN").Visible = False
GridEX1.Columns("FLG_TIPMONDOC").Visible = False
GridEX1.Columns("FACTURAS ASOCIADAS").Visible = False

GridEX1.Columns("NUM_CORRE").Width = 0
GridEX1.Columns("NUM_AUTORIZACION_PAGO").Width = 0
GridEX1.Columns("COD_TIPANEX").Width = 0
GridEX1.Columns("COD_ANXO").Width = 0

GridEX1.Columns("NOMBRE_PROVEEDOR").Width = 0
GridEX1.Columns("FACTURA").Width = 2000

GridEX1.Columns("FECHA_VENCIMIENTO").Caption = "F/Vencimiento"
GridEX1.Columns("FECHA_VENCIMIENTO").Width = 1000

GridEX1.Columns("FEC_TRANSMISION").Caption = "FEC_Transmision"
GridEX1.Columns("FEC_TRANSMISION").Width = 1000

'If vemp = "01" Then
    GridEX1.Columns("FEC_CREACION").Caption = "F/Creación"
    GridEX1.Columns("FEC_CREACION").Width = 1000
'End If

GridEX1.Columns("FEC_EMIDOC").Caption = "F/Emision"
GridEX1.Columns("FEC_EMIDOC").Width = 1000


GridEX1.Columns("TOTAL").Width = 1200
GridEX1.Columns("SALDO_SOLES").Width = 1200
GridEX1.Columns("SALDO_DOLARES").Width = 1200
GridEX1.Columns("SALDO_OTRA_MONEDA").Width = 800
GridEX1.Columns("A_PAGAR_SOLES").Width = 1200
GridEX1.Columns("A_PAGAR_DOLARES").Width = 1200
GridEX1.Columns("A_PAGAR_OTRA_MONEDA").Width = 800
GridEX1.Columns("FLG_TIPMONDOC").Width = 0
GridEX1.Columns("FEC_VENDOCORG").Visible = False

'If sTipoDocAutorizar = "" Then
'    GridEX1.Columns("% A PAGAR").Visible = False
'Else
    GridEX1.Columns("% A PAGAR").Visible = True
    GridEX1.Columns("% A PAGAR").Width = 800
'End If

SetColores
GridEX1.DefaultGroupMode = jgexDGMCollapsed

numSaldoSoles.Text = FixNulos(GridEX1.Value(GridEX1.Columns("SALDO_SOLES_GEN").Index), vbDouble)
numSaldoDolares.Text = FixNulos(GridEX1.Value(GridEX1.Columns("SALDO_DOLARES_GEN").Index), vbDouble)
numMontoSolesAPagar.Text = FixNulos(GridEX1.Value(GridEX1.Columns("A_PAGAR_SOLES_GEN").Index), vbDouble)
numMontoDolaresAPagar.Text = FixNulos(GridEX1.Value(GridEX1.Columns("A_PAGAR_DOLARES_GEN").Index), vbDouble)

If dtpFecEmiIni.Value <> "" Then
    GridEX1.DefaultGroupMode = jgexDGMExpanded
End If

If strCod_Anxo <> "" Then
    GridEX1.DefaultGroupMode = jgexDGMExpanded
End If

GridEX1.ContinuousScroll = True
End Sub

Private Sub Form_Unload(Cancel As Integer)
If Not oMDIParent Is Nothing Then oMDIParent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Dim Msg As Variant
    Dim MRS As ADODB.Recordset
    Dim mSql As String
    Dim mid As String
    
    Select Case ActionName
    Case "AUTORIZARPAGO"
        Msg = MsgBox("¿Esta seguro de autorizar pago?", vbYesNo)
        If Msg = vbNo Then Exit Sub
        AUTORIZAR
    Case "AUTORIZARYENVIARPAGO"
        Msg = MsgBox("¿Esta seguro de autorizar pago?", vbYesNo)
        If Msg = vbNo Then Exit Sub
        AUTORIZARYENVIARALPAGO
    End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo errx
Dim oo As Object
Dim Ruta As String
Dim Msg As Variant

Select Case ActionName
Case "IMPPRELIMINAR"
    If lblNum_Autorizacion.Caption <> "" Then
        Ruta = vRuta & "\BORRADOR_AUTORIZACIONES_PAGOS.xlt"
        
        Set oo = CreateObject("excel.application")
        oo.Workbooks.Open Ruta
        oo.Visible = True
        oo.DisplayAlerts = False
        
        oo.Run "Reporte", CLng(lblNum_Autorizacion.Caption), cCONNECT, vemp
        Set oo = Nothing
    End If
Case "AUTORIZARCHEQUES"
    Load frmAutorizarCheques
    
    frmAutorizarCheques.Buscar
    
    frmAutorizarCheques.Show vbModal
    Set frmAutorizarCheques = Nothing
Case "CONFACESP"
Case "GENERARPAGO"
        Load frmDatosGenerarPago
        Set frmDatosGenerarPago.oParent = Me
        frmDatosGenerarPago.dNum_Autorizacion = lblNum_Autorizacion.Caption
        frmDatosGenerarPago.txtCod_Banco_Externo.Text = DevuelveCampo("SELECT Cod_Banco_Default FROM CN_ANEXOSCONTABLES WHERE COD_TIPANEX ='" & GridEX1.Value(GridEX1.Columns("COD_TIPANEX").Index) & "' AND COD_ANXO = '" & GridEX1.Value(GridEX1.Columns("COD_ANXO").Index) & "'", cCONNECT)
        If RTrim(frmDatosGenerarPago.txtCod_Banco_Externo.Text) <> "" Then
            frmDatosGenerarPago.txtNom_Banco_Externo.Text = DevuelveCampo("SELECT DES_BANCO_EXTERNO FROM TG_BANCO_EXTERNO WHERE COD_BANCO_EXTERNO ='" & frmDatosGenerarPago.txtCod_Banco_Externo.Text & "'", cCONNECT)
            frmDatosGenerarPago.txtSec_CtaCte_Externo.Clear
            frmDatosGenerarPago.txtSec_CtaCte_Externo.AddItem RTrim(DevuelveCampo("SELECT Sec_CtaCte_Default FROM CN_ANEXOSCONTABLES WHERE COD_TIPANEX ='" & GridEX1.Value(GridEX1.Columns("COD_TIPANEX").Index) & "' AND COD_ANXO = '" & GridEX1.Value(GridEX1.Columns("COD_ANXO").Index) & "'", cCONNECT))
            frmDatosGenerarPago.txtSec_CtaCte_Externo.AddItem RTrim(DevuelveCampo("SELECT Sec_CtaCte_Default_Soles FROM CN_ANEXOSCONTABLES WHERE COD_TIPANEX ='" & GridEX1.Value(GridEX1.Columns("COD_TIPANEX").Index) & "' AND COD_ANXO = '" & GridEX1.Value(GridEX1.Columns("COD_ANXO").Index) & "'", cCONNECT))
            frmDatosGenerarPago.txtSec_CtaCte_Externo.AddItem RTrim(DevuelveCampo("SELECT Sec_CtaCte_Default_Otros FROM CN_ANEXOSCONTABLES WHERE COD_TIPANEX ='" & GridEX1.Value(GridEX1.Columns("COD_TIPANEX").Index) & "' AND COD_ANXO = '" & GridEX1.Value(GridEX1.Columns("COD_ANXO").Index) & "'", cCONNECT))
        End If
        frmDatosGenerarPago.Show vbModal
        Set frmDatosGenerarPago = Nothing
Case "CANJE"
        inpFec_Emi.Text = ""
        txtSecuencia.Text = ""
        Me.fraCanjedeServicios.Visible = True
Case "SALIR"
    Unload Me
End Select
Exit Sub
errx:
    errores err.Number
End Sub

Private Sub GridEX1_AfterColUpdate(ByVal ColIndex As Integer)
    Dim sProveedor As String
    Dim vCurrentRow  As Variant
    Dim sSQl As String
    Dim bFind As Boolean
    Dim oRowData As JSRowData
    Dim oGroup As JSGroup
    Dim MRS As ADODB.Recordset
    
    If ColIndex = GridEX1.Columns("% A PAGAR").Index Then
        If GridEX1.Value(GridEX1.Columns("% A PAGAR").Index) < 0 Or GridEX1.Value(GridEX1.Columns("% A PAGAR").Index) > 100 Then
            GridEX1.Value(GridEX1.Columns("% A PAGAR").Index) = 0
        Else
            If GridEX1.Value(GridEX1.Columns("FLG_TIPMONDOC").Index) = "1" Then
                GridEX1.Value(GridEX1.Columns("A_PAGAR_SOLES").Index) = GridEX1.Value(GridEX1.Columns("SALDO_SOLES").Index) * ((GridEX1.Value(GridEX1.Columns("% A PAGAR").Index) / 100))
                
                sSQl = "EXEC UP_CN_Docum_PAGOS_BORRADOR '$', $, $,'$','$'"
                sSQl = VBsprintf(sSQl, GridEX1.Value(GridEX1.Columns("NUM_CORRE").Index), _
                                           GridEX1.Value(GridEX1.Columns("A_PAGAR_sOLES").Index), _
                                           lblNum_Autorizacion.Caption, vusu, ComputerName())
    
                Set MRS = GetRecordset(cCONNECT, sSQl)
                If Not MRS.EOF And Not MRS.BOF Then
                    numMontoSolesAPagar.Text = FixNulos(MRS("A_PAGAR_SOLES_GEN"), vbDouble)
                    numMontoDolaresAPagar.Text = FixNulos(MRS("A_PAGAR_DOLARES_GEN"), vbDouble)
                End If
            End If
            If GridEX1.Value(GridEX1.Columns("FLG_TIPMONDOC").Index) = "2" Then
                GridEX1.Value(GridEX1.Columns("A_PAGAR_DOLARES").Index) = GridEX1.Value(GridEX1.Columns("SALDO_DOLARES").Index) * ((GridEX1.Value(GridEX1.Columns("% A PAGAR").Index) / 100))
                 sSQl = "EXEC UP_CN_Docum_PAGOS_BORRADOR '$', $, $,'$' ,'$'"
                 sSQl = VBsprintf(sSQl, GridEX1.Value(GridEX1.Columns("NUM_CORRE").Index), _
                                            GridEX1.Value(GridEX1.Columns("A_PAGAR_DOLARES").Index), _
                                            lblNum_Autorizacion.Caption, vusu, ComputerName())
            
                 Set MRS = GetRecordset(cCONNECT, sSQl)
                 If Not MRS.EOF And Not MRS.BOF Then
                     numMontoSolesAPagar.Text = FixNulos(MRS("A_PAGAR_SOLES_GEN"), vbDouble)
                     numMontoDolaresAPagar.Text = FixNulos(MRS("A_PAGAR_DOLARES_GEN"), vbDouble)
                 End If
                
            End If
            If RTrim(GridEX1.Value(GridEX1.Columns("FLG_TIPMONDOC").Index)) = "" Then
                GridEX1.Value(GridEX1.Columns("A_PAGAR_OTRA_MONEDA").Index) = GridEX1.Value(GridEX1.Columns("SALDO_OTRA_MONEDA").Index) * ((GridEX1.Value(GridEX1.Columns("% A PAGAR").Index) / 100))
                 sSQl = "EXEC UP_CN_Docum_PAGOS_BORRADOR '$', $, $,'$','$'"
                 sSQl = VBsprintf(sSQl, GridEX1.Value(GridEX1.Columns("NUM_CORRE").Index), _
                                            GridEX1.Value(GridEX1.Columns("A_PAGAR_OTRA_MONEDA").Index), _
                                            lblNum_Autorizacion.Caption, vusu, ComputerName())
            
                 Set MRS = GetRecordset(cCONNECT, sSQl)
                 If Not MRS.EOF And Not MRS.BOF Then
                     numMontoSolesAPagar.Text = FixNulos(MRS("A_PAGAR_OTRA_MONEDA_GEN"), vbDouble)
                     numMontoDolaresAPagar.Text = FixNulos(MRS("A_PAGAR_OTRA_MONEDA_GEN"), vbDouble)
                 End If
                
            End If
        End If
    End If
    
       GridEX1.Redraw = False
       sProveedor = GridEX1.Value(GridEX1.Columns("NOMBRE_PROVEEDOR").Index)
       
       vCurrentRow = GridEX1.Row
       
       bFind = GridEX1.Find(GridEX1.Columns("NOMBRE_PROVEEDOR").Index, jgexEqual, sProveedor)
       GridEX1.Row = GridEX1.Row - 1
       GridEX1.RowExpanded(GridEX1.Row) = True
              
       GridEX1.Row = vCurrentRow
       GridEX1.Redraw = True
       MuestraSubTotales
End Sub

Private Sub GridEX1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
    If bPuedeAutorizar Then
        If ColIndex <> GridEX1.Columns("A_PAGAR_SOLES").Index And ColIndex <> GridEX1.Columns("A_PAGAR_DOLARES").Index And ColIndex <> GridEX1.Columns("A_PAGAR_OTRA_MONEDA").Index And ColIndex <> GridEX1.Columns("SEL.").Index And ColIndex <> GridEX1.Columns("% A PAGAR").Index Then
            Cancel = True
        Else
            If ColIndex = GridEX1.Columns("A_PAGAR_SOLES").Index And GridEX1.Value(GridEX1.Columns("FLG_TIPMONDOC").Index) <> "1" Then
                Cancel = True
            End If
            If ColIndex = GridEX1.Columns("A_PAGAR_DOLARES").Index And GridEX1.Value(GridEX1.Columns("FLG_TIPMONDOC").Index) <> "2" Then
                Cancel = True
            End If
            If ColIndex = GridEX1.Columns("A_PAGAR_OTRA_MONEDA").Index And RTrim(GridEX1.Value(GridEX1.Columns("FLG_TIPMONDOC").Index)) <> "" Then
                Cancel = True
            End If
        End If
    Else
        Cancel = True
    End If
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
                        GridEX1.Value(GridEX1.Columns("A_PAGAR_SOLES").Index) = GridEX1.Value(GridEX1.Columns("SALDO_SOLES").Index)
                    End If
                    If GridEX1.Value(GridEX1.Columns("FLG_TIPMONDOC").Index) = "2" Then
                        GridEX1.Value(GridEX1.Columns("A_PAGAR_DOLARES").Index) = GridEX1.Value(GridEX1.Columns("SALDO_DOLARES").Index)
                    End If
                    If RTrim(GridEX1.Value(GridEX1.Columns("FLG_TIPMONDOC").Index)) = "" Then
                        GridEX1.Value(GridEX1.Columns("A_PAGAR_OTRA_MONEDA").Index) = GridEX1.Value(GridEX1.Columns("SALDO_OTRA_MONEDA").Index)
                    End If
                Else
                    If GridEX1.Value(GridEX1.Columns("FLG_TIPMONDOC").Index) = "1" Then
                        GridEX1.Value(GridEX1.Columns("A_PAGAR_SOLES").Index) = 0
                    End If
                    If GridEX1.Value(GridEX1.Columns("FLG_TIPMONDOC").Index) = "2" Then
                        GridEX1.Value(GridEX1.Columns("A_PAGAR_DOLARES").Index) = 0
                    End If
                    If RTrim(GridEX1.Value(GridEX1.Columns("FLG_TIPMONDOC").Index)) = "" Then
                        GridEX1.Value(GridEX1.Columns("A_PAGAR_OTRA_MONEDA").Index) = 0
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
    Dim sProveedor As String
    Dim vVAlue As Double
    Dim bSoles As Double
    Dim sSQl As String
    Dim MRS As ADODB.Recordset
    
    ' CAMBIOS DEBEN SER ACTUALIZADOS EN EL CODIGO CORRESPONDIENTE
    'A LA COLUMNA DE SOLES Y DOLARES SEGUN CORRESPONDA
'If (((RTrim(sTipoDocAutorizar) = "" Or RTrim(sTipoDocAutorizar) = "LE") And vemp = "01") Or (vemp = "02")) Then
If (((RTrim(sTipoDocAutorizar) = "" Or RTrim(sTipoDocAutorizar) = "LE"))) Then
    If RTrim(GridEX1.Value(GridEX1.Columns("A_PAGAR_DOLARES").Index)) = "" Then
        Cancel = True
        Exit Sub
    End If
    If ColIndex = GridEX1.Columns("A_PAGAR_SOLES").Index Then
       vVAlue = GridEX1.Value(GridEX1.Columns("A_PAGAR_SOLES").Index)
       If vVAlue < 0 Then
            Cancel = True
       End If
              
       If vVAlue > FixNulos(GridEX1.Value(GridEX1.Columns("SALDO_SOLES").Index), vbDouble) Then
            Cancel = True
       End If
       
       sSQl = "EXEC UP_CN_Docum_PAGOS_BORRADOR_VALID '$', $, $,'$'"
       sSQl = VBsprintf(sSQl, GridEX1.Value(GridEX1.Columns("NUM_CORRE").Index), _
                                   GridEX1.Value(GridEX1.Columns("A_PAGAR_sOLES").Index), _
                                   lblNum_Autorizacion.Caption, vusu)

      Set MRS = GetRecordset(cCONNECT, sSQl)
       
      If Not MRS.EOF Then
        If MRS!Retorno <> "OK" Then
            Aviso MRS!Retorno, 3
            Cancel = True
        End If
        MRS.Close
        Set MRS = Nothing
      End If
       
      If Not bClickColSelec And Cancel = False Then
            If Val(GridEX1.Value(GridEX1.Columns("A_PAGAR_SOLES").Index)) = 0 Then
                GridEX1.Value(GridEX1.Columns("SEL.").Index) = 0
            Else
                GridEX1.Value(GridEX1.Columns("SEL.").Index) = -1
            End If
       End If
       bClickColSelec = False
       
       If Cancel = False Then
            sSQl = "EXEC UP_CN_Docum_PAGOS_BORRADOR '$', $, $,'$','$'"
            sSQl = VBsprintf(sSQl, GridEX1.Value(GridEX1.Columns("NUM_CORRE").Index), _
                                       GridEX1.Value(GridEX1.Columns("A_PAGAR_sOLES").Index), _
                                       lblNum_Autorizacion.Caption, vusu, ComputerName())

            Set MRS = GetRecordset(cCONNECT, sSQl)
            If Not MRS.EOF And Not MRS.BOF Then
                numMontoSolesAPagar.Text = FixNulos(MRS("A_PAGAR_SOLES_GEN"), vbDouble)
                numMontoDolaresAPagar.Text = FixNulos(MRS("A_PAGAR_DOLARES_GEN"), vbDouble)
            End If
        End If
        
    End If
    ' PARA DOLARES
    If ColIndex = GridEX1.Columns("A_PAGAR_DOLARES").Index Then
       vVAlue = GridEX1.Value(GridEX1.Columns("A_PAGAR_DOLARES").Index)
       If vVAlue < 0 Then
            Cancel = True
       End If
              
       If vVAlue > FixNulos(GridEX1.Value(GridEX1.Columns("SALDO_DOLARES").Index), vbDouble) Then
            Cancel = True
       End If
       
       sSQl = "EXEC UP_CN_Docum_PAGOS_BORRADOR_VALID '$', $, $,'$'"
       sSQl = VBsprintf(sSQl, GridEX1.Value(GridEX1.Columns("NUM_CORRE").Index), _
                                   GridEX1.Value(GridEX1.Columns("A_PAGAR_sOLES").Index), _
                                   lblNum_Autorizacion.Caption, vusu)

      Set MRS = GetRecordset(cCONNECT, sSQl)
       
      If Not MRS.EOF Then
        If MRS!Retorno <> "OK" Then
            Aviso MRS!Retorno, 3
            Cancel = True
        End If
        MRS.Close
        Set MRS = Nothing
      End If
       
      If Not bClickColSelec And Cancel = False Then
            If Val(GridEX1.Value(GridEX1.Columns("A_PAGAR_DOLARES").Index)) = 0 Then
                GridEX1.Value(GridEX1.Columns("SEL.").Index) = 0
            Else
                GridEX1.Value(GridEX1.Columns("SEL.").Index) = -1
            End If
       End If
       bClickColSelec = False
       
       If Cancel = False Then
            sSQl = "EXEC UP_CN_Docum_PAGOS_BORRADOR '$', $, $,'$','$'"
            sSQl = VBsprintf(sSQl, GridEX1.Value(GridEX1.Columns("NUM_CORRE").Index), _
                                       GridEX1.Value(GridEX1.Columns("A_PAGAR_DOLARES").Index), _
                                       lblNum_Autorizacion.Caption, vusu, ComputerName())
       
            Set MRS = GetRecordset(cCONNECT, sSQl)
            If Not MRS.EOF And Not MRS.BOF Then
                numMontoSolesAPagar.Text = FixNulos(MRS("A_PAGAR_SOLES_GEN"), vbDouble)
                numMontoDolaresAPagar.Text = FixNulos(MRS("A_PAGAR_DOLARES_GEN"), vbDouble)
            End If
        End If
    End If
    
    ' PARA OTRAS MONEDAS
    If ColIndex = GridEX1.Columns("A_PAGAR_OTRA_MONEDA").Index Then
       vVAlue = GridEX1.Value(GridEX1.Columns("A_PAGAR_OTRA_MONEDA").Index)
       If vVAlue < 0 Then
            Cancel = True
       End If
              
       If vVAlue > FixNulos(GridEX1.Value(GridEX1.Columns("SALDO_OTRA_MONEDA").Index), vbDouble) Then
            Cancel = True
       End If
       
       sSQl = "EXEC UP_CN_Docum_PAGOS_BORRADOR_VALID '$', $, $,'$'"
       sSQl = VBsprintf(sSQl, GridEX1.Value(GridEX1.Columns("NUM_CORRE").Index), _
                                   GridEX1.Value(GridEX1.Columns("A_PAGAR_OTRA_MONEDA").Index), _
                                   lblNum_Autorizacion.Caption, vusu)

      Set MRS = GetRecordset(cCONNECT, sSQl)
       
      If Not MRS.EOF Then
        If MRS!Retorno <> "OK" Then
            Aviso MRS!Retorno, 3
            Cancel = True
        End If
        MRS.Close
        Set MRS = Nothing
      End If
       
      If Not bClickColSelec And Cancel = False Then
            If Val(GridEX1.Value(GridEX1.Columns("A_PAGAR_OTRA_MONEDA").Index)) = 0 Then
                GridEX1.Value(GridEX1.Columns("SEL.").Index) = 0
            Else
                GridEX1.Value(GridEX1.Columns("SEL.").Index) = -1
            End If
       End If
       bClickColSelec = False
       
       If Cancel = False Then
            sSQl = "EXEC UP_CN_Docum_PAGOS_BORRADOR '$', $, $,'$','$'"
            sSQl = VBsprintf(sSQl, GridEX1.Value(GridEX1.Columns("NUM_CORRE").Index), _
                                       GridEX1.Value(GridEX1.Columns("A_PAGAR_OTRA_MONEDA").Index), _
                                       lblNum_Autorizacion.Caption, vusu, ComputerName())
       
            Set MRS = GetRecordset(cCONNECT, sSQl)
            If Not MRS.EOF And Not MRS.BOF Then
                numMontoSolesAPagar.Text = FixNulos(MRS("A_PAGAR_SOLES_GEN"), vbDouble)
                numMontoDolaresAPagar.Text = FixNulos(MRS("A_PAGAR_DOLARES_GEN"), vbDouble)
            End If
        End If
    End If
    
End If
    
    Exit Sub
errorx:
    Cancel = True
    If ColIndex = GridEX1.Columns("A_PAGAR_SOLES").Index Then
        GridEX1.Value(GridEX1.Columns("A_PAGAR_SOLES").Index) = OldValue
    End If
    If ColIndex = GridEX1.Columns("A_PAGAR_DOLARES").Index Then
        GridEX1.Value(GridEX1.Columns("A_PAGAR_DOLARES").Index) = OldValue
    End If
    If ColIndex = GridEX1.Columns("A_PAGAR_OTRA_MONEDA").Index Then
        GridEX1.Value(GridEX1.Columns("A_PAGAR_OTRA_MONEDA").Index) = OldValue
    End If
    errores err.Number
    
End Sub




Private Sub GridEX1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    Dim ocol As JSColumn
    Dim oRow As JSRowData
    Dim vCurrentRow As Variant
    Dim oRowGroup As JSRowData
    Dim sProveedor As String
    
    iColAnterior = LastCol
    iRowAnterior = LastRow
    
    If GridEX1.Row <> 0 Then
        Set oRow = GridEX1.GetRowData(GridEX1.Row)
        
                
        If oRow.RowType = jgexRowTypeGroupHeader Then
            numSaldoSolesProv.Text = oRow.GetSubTotal(GridEX1.Columns("SALDO_SOLES").Index, jgexSum)
            numSaldoDolaresProv.Text = oRow.GetSubTotal(GridEX1.Columns("SALDO_DOLARES").Index, jgexSum)
            numMontoSolesAPagarProv.Text = oRow.GetSubTotal(GridEX1.Columns("A_PAGAR_SOLES").Index, jgexSum)
            numMontoDolaresAPagarProv.Text = oRow.GetSubTotal(GridEX1.Columns("A_PAGAR_DOLARES").Index, jgexSum)
        End If
    End If
End Sub

Private Sub GridEX1_RowFormat(RowBuffer As GridEX20.JSRowData)
Dim strGroupCaption As String

    If RowBuffer.RowType = jgexRowTypeGroupHeader Then
        strGroupCaption = RTrim(RowBuffer.GroupCaption) & " (" & RowBuffer.RecordCount & " Documentos " & "" & ") "
        RowBuffer.GroupCaption = strGroupCaption
        'numSaldoSolesProv.Text = RowBuffer.GetSubTotal(GridEX1.Columns("SALDO_SOLES").Index, jgexSum)
        'numSaldoDolaresProv.Text = RowBuffer.GetSubTotal(GridEX1.Columns("SALDO_DOLARES").Index, jgexSum)
        'numMontoSolesAPagarProv.Text = RowBuffer.GetSubTotal(GridEX1.Columns("A_PAGAR_SOLES").Index, jgexSum)
        'numMontoDolaresAPagarProv.Text = RowBuffer.GetSubTotal(GridEX1.Columns("A_PAGAR_DOLARES").Index, jgexSum)
        
'numSaldoSoles.Text = FixNulos(GridEX1.Value(GridEX1.Columns("SALDO_SOLES_GEN").Index), vbDouble)
'numSaldoDolares.Text = FixNulos(GridEX1.Value(GridEX1.Columns("SALDO_DOLARES_GEN").Index), vbDouble)
'numMontoSolesAPagar.Text = FixNulos(GridEX1.Value(GridEX1.Columns("A_PAGAR_SOLES_GEN").Index), vbDouble)
'numMontoDolaresAPagar.Text = FixNulos(GridEX1.Value(GridEX1.Columns("A_PAGAR_DOLARES_GEN").Index), vbDouble)

    End If
    
    
End Sub



Private Sub MuestraSubTotales()
Dim colTemp As JSColumn

GridEX1.GroupFooterStyle = jgexTotalsGroupFooter
Set colTemp = GridEX1.Columns("TOTAL")
colTemp.AggregateFunction = jgexAggregateNone
colTemp.TotalRowPrefix = "SUB TOTAL "

GridEX1.GroupFooterStyle = jgexTotalsGroupFooter
Set colTemp = GridEX1.Columns("SALDO_SOLES")
colTemp.AggregateFunction = jgexSum
colTemp.TotalRowPrefix = ""

GridEX1.GroupFooterStyle = jgexTotalsGroupFooter
Set colTemp = GridEX1.Columns("SALDO_DOLARES")
colTemp.AggregateFunction = jgexSum
colTemp.TotalRowPrefix = ""

GridEX1.GroupFooterStyle = jgexTotalsGroupFooter

Set colTemp = GridEX1.Columns("A_PAGAR_SOLES")
colTemp.AggregateFunction = jgexSum
colTemp.TotalRowPrefix = ""

Set colTemp = GridEX1.Columns("A_PAGAR_DOLARES")
colTemp.AggregateFunction = jgexSum
colTemp.TotalRowPrefix = ""

End Sub

Private Sub SetColores()
Dim fmtCon As JSFmtCondition
Dim fmtCond2 As JSFmtCondition
Dim fmtCond3 As JSFmtCondition

Set fmtCon = GridEX1.FmtConditions.Add(GridEX1.Columns("SEL.").Index, jgexEqual, -1)
    
    With GridEX1.FmtConditions
            .ApplyGroupCondition = True
            .ShowGroupConditionCount = True
            .GroupConditionCountTitle = "Documento(s) Autorizado(s)"
            Set fmtCon = .GroupCondition
    End With
    fmtCon.SetCondition GridEX1.Columns("SEL.").Index, jgexEqual, -1
    fmtCon.FormatStyle.FontBold = True
    fmtCon.FormatStyle.BackColor = &HFFFFC0   '&HC0FFC0    ' &HC0E0FF    ' '&HC0FFFF
    
    
GridEX1.Columns("SALDO_SOLES").CellStyle = "SOLES"
GridEX1.Columns("A_PAGAR_SOLES").CellStyle = "SOLES"

GridEX1.Columns("SALDO_DOLARES").CellStyle = "DOLARES"
GridEX1.Columns("A_PAGAR_DOLARES").CellStyle = "DOLARES"

   
End Sub


Private Sub AUTORIZAR()
On Error GoTo errorx
Dim sSQl As String
Dim oo As Object
Dim Ruta As String
Dim oMensaje As clsMessages
Dim aMess(4)
Dim sFlg_EnvioAlPago As String
Dim vResp  As Variant

sFlg_EnvioAlPago = "N"

    'If ((RTrim(sTipoDocAutorizar) = "" Or RTrim(sTipoDocAutorizar) = "LE") And vemp = "01") Or (vemp = "02") Then
    If ((RTrim(sTipoDocAutorizar) = "" Or RTrim(sTipoDocAutorizar) = "LE")) Then
    Else
        Aviso "ESTOS DOCUMENTOS NO SE PUEDEN AUTORIZAR", 2
        Exit Sub
    End If
    
    sSQl = " UP_CN_Docum_PAGOS $, '$' , '$' ,'$' , '$'"
    sSQl = VBsprintf(sSQl, lblNum_Autorizacion.Caption, _
                           vusu, _
                           ComputerName, sTipoDocAutorizar, sFlg_EnvioAlPago)
    ExecuteSQL cCONNECT, sSQl
    
    vResp = MsgBox("Confirma impresión ? ", vbOKCancel + vbMsgBoxRight, "Confirmación")
        
    If vResp <> vbNo Then
    
        Ruta = vRuta & "\AUTORIZACIONES_PAGOS.xlt"
        
        Set oo = CreateObject("excel.application")
        oo.Workbooks.Open Ruta
        oo.Visible = True
        oo.DisplayAlerts = False
        
        oo.Run "Reporte", CLng(lblNum_Autorizacion.Caption), cCONNECT, vemp
        Set oo = Nothing
    End If
    
    'Mensaje KMESSAGE_INF_PROCESS_SATISFACTO
    Buscar
    Exit Sub
errorx:
    errores err.Number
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

Private Sub AUTORIZARYENVIARALPAGO()
On Error GoTo errorx
Dim sSQl As String
Dim oo As Object
Dim Ruta As String
Dim oMensaje As clsMessages
Dim aMess(4)
Dim sFlg_EnvioAlPago As String
Dim vResp As Variant

sFlg_EnvioAlPago = "S"
    
    'pch SE AGREGO CONDICION PARA LA EMPRESA PRECOTEX 07  16/3/15
    'If ((RTrim(sTipoDocAutorizar) = "" Or RTrim(sTipoDocAutorizar) = "LE") And vemp = "01") Or (vemp = "02") Or ((RTrim(sTipoDocAutorizar) = "" Or RTrim(sTipoDocAutorizar) = "LE") And vemp = "07") Then
    If (RTrim(sTipoDocAutorizar) = "" Or RTrim(sTipoDocAutorizar) = "LE") Then
    Else
        Aviso "ESTOS DOCUMENTOS NO SE PUEDEN AUTORIZAR", 2
        Exit Sub
    End If
    
    sSQl = " UP_CN_Docum_PAGOS $, '$' , '$' ,'$', '$'"
    sSQl = VBsprintf(sSQl, lblNum_Autorizacion.Caption, _
                           vusu, _
                           ComputerName, sTipoDocAutorizar, sFlg_EnvioAlPago)
    ExecuteSQL cCONNECT, sSQl
    
    
    vResp = MsgBox("Confirma impresión ? ", vbOKCancel + vbMsgBoxRight, "Confirmación")
        
    If vResp <> vbNo Then
        Ruta = vRuta & "\AUTORIZACIONES_PAGOS.xlt"
        
        Set oo = CreateObject("excel.application")
        oo.Workbooks.Open Ruta
        oo.Visible = True
        oo.DisplayAlerts = False
        
        oo.Run "Reporte", CLng(lblNum_Autorizacion.Caption), cCONNECT, vemp
        Set oo = Nothing
    End If
    
    'Mensaje KMESSAGE_INF_PROCESS_SATISFACTO
    Buscar
    Exit Sub
errorx:
    errores err.Number
End Sub

Private Sub GeneraInterfaseFINANZAS(ByVal dNum_Autorizacion As Double)
On Error GoTo errx
Dim sFileFINANZAS As String
Dim MRS As ADODB.Recordset
Dim sNum_Corre As String
Dim sSecuencia As String
    
  Set MRS = GetRecordset(cCONNECT, "SM_DOCUMENTOS_PAGOS '" & "" & "','" & "" & "'," & CStr(dNum_Autorizacion))
  
  If Not MRS.EOF Then
      Do While Not MRS.EOF
        sNum_Corre = MRS!Num_Corre
        
        MRS.MoveNext
      Loop
  End If
  MRS.Close
  Set MRS = Nothing
  
Exit Sub
errx:
    ExecuteSQL cCONNECT, "UP_MAN_CN_LogEnviosaFinanzas '02', 'I', '" & sNum_Corre & "','" & sSecuencia & "','" & err.Description & "'"
    errores err.Number
End Sub

Private Sub inpFec_Emi_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        txtSecuencia.SetFocus
    End If
End Sub

Private Sub txtCod_TipAne_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cod_TipAnex", "Des_Tipanex", "CN_TipoAnexoContable where ", txtCod_TipAne, txtDes_TipAnex, 1, Me)
End Sub

Private Sub txtDes_TipAne_Change()
  If txtDes_TipAne = "" Then strCod_Anxo = ""
End Sub

Private Sub txtDes_TipAne_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    Call Busca_Opcion_Anexo1("Num_Ruc", "Des_Anexo", txtCod_TipAne, txtNum_Ruc, txtDes_TipAne, txtCod_TipAne, 2, Me)
    SendKeys "{TAB}"
  End If
End Sub

Private Sub txtNum_Ruc_Change()
  If txtNum_Ruc = "" Then strCod_Anxo = ""
End Sub

Private Sub txtNum_Ruc_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion_Anexo1("Num_Ruc", "Des_Anexo", txtCod_TipAne, txtNum_Ruc, txtDes_TipAne, txtCod_TipAne, 1, Me)
End Sub

Public Function AUTORIZARYENVIARALPAGO2(ByRef Connec2 As ADODB.Connection) As Boolean
On Error GoTo errorx
Dim sSQl As String
Dim oo As Object
Dim Ruta As String
Dim oMensaje As clsMessages
Dim aMess(4)
Dim sFlg_EnvioAlPago As String
Dim vResp As Variant

sFlg_EnvioAlPago = "S"

    'If ((RTrim(sTipoDocAutorizar) = "" Or RTrim(sTipoDocAutorizar) = "LE") And vemp = "01") Or (vemp = "02") Then
    If ((RTrim(sTipoDocAutorizar) = "" Or RTrim(sTipoDocAutorizar) = "LE")) Then
    Else
        Aviso "ESTOS DOCUMENTOS NO SE PUEDEN AUTORIZAR", 2
        Exit Function
    End If
    
    sSQl = " UP_CN_Docum_PAGOS $, '$' , '$' ,'$', '$'"
    sSQl = VBsprintf(sSQl, lblNum_Autorizacion.Caption, _
                           vusu, _
                           ComputerName, sTipoDocAutorizar, sFlg_EnvioAlPago)
    'ExecuteSQL cCONNECT, ssql
    Connec2.Execute sSQl
    
    AUTORIZARYENVIARALPAGO2 = True
    
    Exit Function

errorx:
    Connec2.RollbackTrans
    Connec2.Close
    Set Connec2 = Nothing
    errores err.Number
End Function



Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "GRABAR"
            AsociarCanje
        Case "CANCELAR"
            Me.fraCanjedeServicios.Visible = False
    End Select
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

Private Sub txtSecuencia_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        FunctButt3.SetFocus
    End If
End Sub
