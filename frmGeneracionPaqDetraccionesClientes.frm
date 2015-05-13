VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{144A86C7-1AF0-44BA-9AA8-AF3AAF6043B8}#1.0#0"; "numbox.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form frmGeneracionPaqDetraccionesClientes 
   Caption         =   "Autorización de Detracciones / Generación de Paquete de Detracciones a Pagar - Clientes"
   ClientHeight    =   9240
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12885
   LinkTopic       =   "Form1"
   ScaleHeight     =   9240
   ScaleWidth      =   12885
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraDeposito 
      Caption         =   "Datos del Depósito"
      Height          =   1935
      Left            =   4335
      TabIndex        =   37
      Top             =   3735
      Visible         =   0   'False
      Width           =   4215
      Begin VB.CommandButton Command1 
         Caption         =   "Aceptar"
         Height          =   375
         Left            =   600
         TabIndex        =   40
         Top             =   1320
         Width           =   1455
      End
      Begin VB.CommandButton Command2 
         Caption         =   "Cancelar"
         Height          =   375
         Left            =   2280
         TabIndex        =   42
         Top             =   1320
         Width           =   1575
      End
      Begin VB.TextBox txtNumConst 
         Height          =   285
         Left            =   2040
         TabIndex        =   38
         Top             =   360
         Width           =   1815
      End
      Begin MSComCtl2.DTPicker dtpDeposito 
         Height          =   255
         Left            =   2040
         TabIndex        =   39
         Top             =   840
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   450
         _Version        =   393216
         Format          =   105250817
         CurrentDate     =   39078
      End
      Begin VB.Label Label15 
         Caption         =   "Num de Constancia"
         Height          =   255
         Left            =   240
         TabIndex        =   43
         Top             =   360
         Width           =   1695
      End
      Begin VB.Label Label12 
         Caption         =   "Fecha  de Depósito"
         Height          =   255
         Left            =   240
         TabIndex        =   41
         Top             =   840
         Width           =   1575
      End
   End
   Begin VB.Frame fraIncluir 
      Caption         =   "Incluir Docum.en Paquete Existente"
      Height          =   1830
      Left            =   4185
      TabIndex        =   31
      Top             =   5835
      Visible         =   0   'False
      Width           =   4485
      Begin VB.TextBox txtIncluir 
         Height          =   285
         Left            =   2670
         TabIndex        =   34
         Top             =   345
         Width           =   840
      End
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   510
         Left            =   990
         TabIndex        =   33
         Top             =   1035
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmGeneracionPaqDetraccionesClientes.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label13 
         Caption         =   "Paquete Nro :"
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
         Left            =   1230
         TabIndex        =   32
         Top             =   390
         Width           =   1605
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Argumentos de Búsqueda"
      Height          =   1920
      Left            =   30
      TabIndex        =   1
      Top             =   60
      Width           =   12810
      Begin VB.TextBox txtCod_TipAnex 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   7395
         MaxLength       =   1
         TabIndex        =   28
         Top             =   810
         Width           =   315
      End
      Begin VB.TextBox txtCod_Anxo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   7770
         MaxLength       =   4
         TabIndex        =   27
         Top             =   810
         Width           =   465
      End
      Begin VB.TextBox txtDes_Anexo 
         Height          =   285
         Left            =   2610
         TabIndex        =   26
         Top             =   810
         Width           =   4245
      End
      Begin VB.TextBox txtNum_Ruc 
         Height          =   285
         Left            =   1215
         TabIndex        =   25
         Top             =   810
         Width           =   1380
      End
      Begin VB.CommandButton cmdBuscar 
         Caption         =   "Buscar"
         Height          =   435
         Left            =   9630
         TabIndex        =   19
         Top             =   225
         Width           =   1545
      End
      Begin MSComCtl2.DTPicker DtFecVencimiento 
         Height          =   315
         Left            =   9645
         TabIndex        =   20
         Top             =   810
         Visible         =   0   'False
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   105250817
         CurrentDate     =   37543
      End
      Begin MSComCtl2.DTPicker dtpFecEmiIni 
         Height          =   315
         Left            =   9645
         TabIndex        =   21
         Top             =   1275
         Width           =   1485
         _ExtentX        =   2619
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   105250817
         CurrentDate     =   37543
      End
      Begin MSComCtl2.DTPicker dtpFecEmiFin 
         Height          =   315
         Left            =   11310
         TabIndex        =   22
         Top             =   1275
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   105250817
         CurrentDate     =   37543
      End
      Begin VB.Label Label14 
         Alignment       =   2  'Center
         Caption         =   "Paquete Mensual Nro :"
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
         Left            =   4440
         TabIndex        =   36
         Top             =   255
         Width           =   1605
      End
      Begin VB.Label lblPaqueteMensual 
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
         Left            =   6240
         TabIndex        =   35
         Top             =   195
         Width           =   1770
      End
      Begin VB.Label Label11 
         Caption         =   "Cliente"
         Height          =   270
         Left            =   240
         TabIndex        =   30
         Top             =   855
         Width           =   780
      End
      Begin VB.Label Label3 
         Caption         =   "Anexo"
         Height          =   255
         Left            =   6885
         TabIndex        =   29
         Top             =   855
         Width           =   495
      End
      Begin VB.Label Label2 
         Caption         =   "Maxima Fecha de Vencimiento:"
         Height          =   360
         Left            =   8280
         TabIndex        =   24
         Top             =   795
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.Label Label1 
         Caption         =   "Rango Fecha de Registro Contable:"
         Height          =   450
         Left            =   8265
         TabIndex        =   23
         Top             =   1260
         Width           =   1305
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
         Left            =   2010
         TabIndex        =   18
         Top             =   180
         Width           =   1770
      End
      Begin VB.Label Label10 
         Caption         =   "Paquete Nro :"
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
         Left            =   225
         TabIndex        =   17
         Top             =   255
         Width           =   1605
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   705
      Left            =   2565
      TabIndex        =   0
      Top             =   8385
      Width           =   7755
      _ExtentX        =   13679
      _ExtentY        =   1244
      Custom          =   $"frmGeneracionPaqDetraccionesClientes.frx":0096
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1455
      ControlHeigth   =   680
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6180
      Left            =   0
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   2100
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
      Column(1)       =   "frmGeneracionPaqDetraccionesClientes.frx":0282
      Column(2)       =   "frmGeneracionPaqDetraccionesClientes.frx":034A
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmGeneracionPaqDetraccionesClientes.frx":03EE
      FormatStyle(2)  =   "frmGeneracionPaqDetraccionesClientes.frx":0526
      FormatStyle(3)  =   "frmGeneracionPaqDetraccionesClientes.frx":05D6
      FormatStyle(4)  =   "frmGeneracionPaqDetraccionesClientes.frx":068A
      FormatStyle(5)  =   "frmGeneracionPaqDetraccionesClientes.frx":0762
      FormatStyle(6)  =   "frmGeneracionPaqDetraccionesClientes.frx":081A
      FormatStyle(7)  =   "frmGeneracionPaqDetraccionesClientes.frx":08FA
      FormatStyle(8)  =   "frmGeneracionPaqDetraccionesClientes.frx":09A6
      ImageCount      =   0
      PrinterProperties=   "frmGeneracionPaqDetraccionesClientes.frx":0A56
   End
   Begin NumBoxProject.NumBox numSaldoSoles 
      Height          =   330
      Left            =   2940
      TabIndex        =   3
      Top             =   11055
      Visible         =   0   'False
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
      Left            =   4455
      TabIndex        =   4
      Top             =   11055
      Visible         =   0   'False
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
      Left            =   6495
      TabIndex        =   5
      Top             =   11055
      Visible         =   0   'False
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
      Left            =   2940
      TabIndex        =   6
      Top             =   10650
      Visible         =   0   'False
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
      Left            =   4455
      TabIndex        =   7
      Top             =   10650
      Visible         =   0   'False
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
      Left            =   6495
      TabIndex        =   8
      Top             =   10650
      Visible         =   0   'False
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
      Left            =   7980
      TabIndex        =   9
      Top             =   11055
      Visible         =   0   'False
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
      Left            =   7980
      TabIndex        =   10
      Top             =   10650
      Visible         =   0   'False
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
   Begin VB.Label Label9 
      Alignment       =   2  'Center
      BackColor       =   &H8000000E&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "SALDO S/."
      ForeColor       =   &H00FF0000&
      Height          =   330
      Left            =   2940
      TabIndex        =   16
      Top             =   10245
      Visible         =   0   'False
      Width           =   1440
   End
   Begin VB.Label Label7 
      Alignment       =   2  'Center
      BackColor       =   &H8000000E&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "SALDO $"
      ForeColor       =   &H00008000&
      Height          =   330
      Left            =   4440
      TabIndex        =   15
      Top             =   10245
      Visible         =   0   'False
      Width           =   1440
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      BackColor       =   &H8000000E&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "AUTORIZADO S/."
      ForeColor       =   &H00FF0000&
      Height          =   330
      Left            =   6495
      TabIndex        =   14
      Top             =   10245
      Visible         =   0   'False
      Width           =   1440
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
      Left            =   1215
      TabIndex        =   13
      Top             =   10545
      Visible         =   0   'False
      Width           =   1695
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
      Left            =   1215
      TabIndex        =   12
      Top             =   11055
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Label Label8 
      Alignment       =   2  'Center
      BackColor       =   &H8000000E&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "AUTORIZADO $"
      ForeColor       =   &H00008000&
      Height          =   330
      Left            =   7980
      TabIndex        =   11
      Top             =   10245
      Visible         =   0   'False
      Width           =   1440
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   555
      Top             =   8400
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmGeneracionPaqDetraccionesClientes"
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
Dim sTipoDocAutorizar As String
Public Codigo As String, DESCRIPCION As String
Public strCod_Anxo As String
Public Opcion As String

Dim sSQLGen As String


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
    
    iLanguage = CInt(GetSetting("Visuales", "Settings", "Language", "1"))
    
    If InStr(FunctButt1.FunctionsUser, "GENERAR") <> 0 Then
        bPuedeAutorizar = True
    End If
    
    
        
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
On Error GoTo ErrBuscar
Dim oGroup As GridEX20.JSGroup
Dim oFormat As JSFormatStyle

sSQLGen = "exec CN_Muestra_Detracciones_Clientes  '" & "7" & "','','','','" & txtCod_TipAnex.Text & "','" & txtCod_Anxo.Text & "'," & _
       IIf(FixNulos(dtpFecEmiIni.Value, vbString) = "", "NULL", Chr(39) & FixNulos(dtpFecEmiIni.Value, vbString) & Chr(39)) & "," & _
       IIf(FixNulos(dtpFecEmiFin.Value, vbString) = "", "NULL", Chr(39) & FixNulos(dtpFecEmiFin.Value, vbString) & Chr(39)) & ",'" & "0" & "'"


GridEX1.ClearFields
  

GridEX1.DefaultGroupMode = jgexDGMExpanded
bCargaGRid = False
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQLGen, cCONNECT)
lblNum_Autorizacion.Caption = GridEX1.Value(GridEX1.Columns("New_Paquete_Autorizacion_Detraccion").Index)
lblPaqueteMensual.Caption = GridEX1.Value(GridEX1.Columns("Num_Paquete_Mes").Index)

Set oGroup = GridEX1.Groups.Add(GridEX1.Columns("DES_ANEXO").Index, jgexSortAscending)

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

GridEX1.Columns("IMP_DETRACCION_SOLES").Format = "#######0.00"

GridEX1.Columns("SEL").ColumnType = jgexCheckBox
GridEX1.Columns("SEL").Visible = True
GridEX1.Columns("SEL").EditType = jgexEditCheckBox
GridEX1.Columns("SEL").Width = 500


GridEX1.Columns("NUM_CORRE").Visible = False
GridEX1.Columns("New_Paquete_Autorizacion_Detraccion").Visible = False
GridEX1.Columns("New_Paquete_Autorizacion_Detraccion").Width = 0
GridEX1.Columns("DES_ANEXO").Visible = False

GridEX1.Columns("IMP_MON_ORIGEN").Width = 1200
GridEX1.Columns("IMP_DETRACCION_SOLES").Width = 1200
GridEX1.Columns("A_PAGAR_SOLES").Width = 1200


GridEX1.Columns("PERIODO").Width = 720
GridEX1.Columns("NUM_REGISTRO").Width = 555
GridEX1.Columns("FEC_EMIDOC").Width = 1020
GridEX1.Columns("DOCUMENTO").Width = 1635
GridEX1.Columns("NUM_RUC").Visible = False
GridEX1.Columns("IMP_DETRACCION_SOLES").Width = 1200
GridEX1.Columns("IMP_DETRACCION_DOLARES").Visible = False
GridEX1.Columns("TIPO_RETENCION").Visible = False
GridEX1.Columns("COD_RETENCION").Width = 420
GridEX1.Columns("DES_RETENCION").Width = 1500
GridEX1.Columns("SEL").Width = 495
GridEX1.Columns("A_PAGAR_SOLES").Width = 1050
GridEX1.Columns("COD_PDB").Visible = False
GridEX1.Columns("PORCENTAJE").Width = 510
GridEX1.Columns("IMP_MON_ORIGEN").Width = 1305
GridEX1.Columns("IMP_DETRACCION_MON_ORIGEN").Visible = False
GridEX1.Columns("TIPO_CAMBIO").Width = 825
GridEX1.Columns("Num_Constancia_Deposito").Visible = False
GridEX1.Columns("Fec_Emision_Constancia").Visible = False
GridEX1.Columns("Imp_Constancia_Deposito").Visible = False
GridEX1.Columns("Flg_Status_Pago_Detraccion").Width = 1500
GridEX1.Columns("Des_Status_Pago_Detraccion").Width = 1500
GridEX1.Columns("Fec_Cancelacion_Detraccion").Visible = False
GridEX1.Columns("Cod_Usuario_Deposito_Detraccion").Visible = False
GridEX1.Columns("Fec_Real_Deposito_Detraccion").Visible = False
GridEX1.Columns("num_corre").Width = 1500
GridEX1.Columns("Fec_Autorizacion").Visible = False
GridEX1.Columns("COD_MONEDA").Visible = False
GridEX1.Columns("COD_TIPDOC").Visible = False
'GridEX1.Columns("SECUENCIA").Visible = False
GridEX1.Columns("New_Paquete_Autorizacion_Detraccion").Visible = False


GridEX1.Columns("PERIODO").Caption = "Periodo"
GridEX1.Columns("NUM_REGISTRO").Caption = "Registro"
GridEX1.Columns("FEC_EMIDOC").Caption = "F/Emisión"
GridEX1.Columns("DOCUMENTO").Caption = "Documento"
GridEX1.Columns("NUM_RUC").Caption = "RUC"
GridEX1.Columns("IMP_DETRACCION_SOLES").Caption = "S/.Imp.Detraccion"
GridEX1.Columns("COD_RETENCION").Caption = "Cod.Ret"
GridEX1.Columns("DES_RETENCION").Caption = "Descr.Retención"
GridEX1.Columns("SEL").Caption = "Sel"
GridEX1.Columns("A_PAGAR_SOLES").Caption = "A pagar Soles"
GridEX1.Columns("COD_PDB").Caption = "Cod.PDB"
GridEX1.Columns("PORCENTAJE").Caption = "%"
GridEX1.Columns("IMP_MON_ORIGEN").Caption = "Imp.Mon.Origen"
GridEX1.Columns("IMP_DETRACCION_MON_ORIGEN").Caption = "Imp.Detracc.Mon.Origen"
GridEX1.Columns("TIPO_CAMBIO").Caption = "T/Cambio"
'GridEX1.Columns("Num_Constancia_Deposito").Caption = "Constancia Deposito"
'GridEX1.Columns("Fec_Emision_Constancia").Caption = "F/Emisión"
'GridEX1.Columns("Imp_Constancia_Deposito").Caption = "Imp.Constancia"
GridEX1.Columns("Flg_Status_Pago_Detraccion").Caption = "Status Pago Detracc"
GridEX1.Columns("Des_Status_Pago_Detraccion").Caption = "Status Pago Detracc"
'GridEX1.Columns("Fec_Cancelacion_Detraccion").Caption = "F/Cancelac"
'GridEX1.Columns("Cod_Usuario_Deposito_Detraccion").Caption = "Usuario Deposito"
'GridEX1.Columns("Fec_Real_Deposito_Detraccion").Caption = "Fec.Deposito en Sistema"
GridEX1.Columns("num_corre").Caption = "Correlativo"
'GridEX1.Columns("Fec_Autorizacion").Caption = "F/Autorizacion"

SetColores
GridEX1.DefaultGroupMode = jgexDGMCollapsed

'numSaldoSoles.Text = FixNulos(GridEX1.Value(GridEX1.Columns("IMP_DETRACCION_SOLES_GEN").Index), vbDouble)
'numSaldoDolares.Text = FixNulos(GridEX1.Value(GridEX1.Columns("SALDO_DOLARES_GEN").Index), vbDouble)
'numMontoSolesAPagar.Text = FixNulos(GridEX1.Value(GridEX1.Columns("A_PAGAR_SOLES_GEN").Index), vbDouble)
'numMontoDolaresAPagar.Text = FixNulos(GridEX1.Value(GridEX1.Columns("A_PAGAR_DOLARES_GEN").Index), vbDouble)

If dtpFecEmiIni.Value <> "" Then
    GridEX1.DefaultGroupMode = jgexDGMExpanded
End If

If strCod_Anxo <> "" Then
    GridEX1.DefaultGroupMode = jgexDGMExpanded
End If

GridEX1.ContinuousScroll = True
Exit Sub
ErrBuscar:
    MsgBox err.Description, vbCritical, "Busqueda"
End Sub

Private Sub Form_Unload(Cancel As Integer)
If Not oMDIParent Is Nothing Then oMDIParent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Dim Msg As Variant
    Select Case ActionName
    Case "GENERAR"
        Msg = MsgBox("¿Esta seguro de Generar Paquete de Detracciones?", vbYesNo)
        If Msg = vbNo Then Exit Sub
        AUTORIZAR
        Reporte
        Buscar
''''    Case "INCLUIR"
''''        If GridEX1.RowCount = 0 Then Exit Sub
''''        If GridEX1.IsGroupItem(GridEX1.Row) Then Exit Sub
''''        Me.fraIncluir.Visible = True
''''    Case "DEPOSITAR"
''''        If GridEX1.RowCount = 0 Then Exit Sub
''''        fraDeposito.Visible = True
''''         txtNumConst.SetFocus
''''    Case "ANULAR"
''''
''''            If GridEX1.RowCount = 0 Then Exit Sub
''''                Dim vResp As Variant
''''                vResp = MsgBox("Confirma Anular depósito ? ", vbYesNo, "Confirma Proceso")
''''                If vResp = vbNo Then
''''                Else
''''
''''
''''                Dim iReg As Integer
''''                Dim SQL As String
''''
''''                For iReg = 1 To GridEX1.RowCount
''''                    GridEX1.Row = iReg
''''
''''                    'MsgBox (GridEX1.Value(GridEX1.Columns("Sel").Index))
''''                    If Not GridEX1.IsGroupItem(GridEX1.Row) Then
''''                        If GridEX1.Value(GridEX1.Columns("Sel").Index) = -1 Then
''''                            SQL = " exec CN_REVIERTE_DATOS_DEPOSITO_DETRACCION '" & GridEX1.Value(GridEX1.Columns("num_corre").Index) & "'"
''''                            ExecuteSQL cCONNECT, SQL
''''                        End If
''''                    End If
''''                Next
''''                Buscar
''''           End If
    Case "SALIR"
        Unload Me
    End Select
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            Incluir
        Case "CANCELAR"
            Me.fraIncluir.Visible = False
    End Select
End Sub

Private Sub GridEX1_AfterColUpdate(ByVal ColIndex As Integer)
Dim sProveedor As String
Dim vCurrentRow  As Variant
Dim sSQl As String
Dim bFind As Boolean
Dim oRowData As JSRowData
Dim oGroup As JSGroup
Dim MRS As ADODB.Recordset

       GridEX1.Redraw = False
       sProveedor = GridEX1.Value(GridEX1.Columns("DES_ANEXO").Index)
       
       vCurrentRow = GridEX1.Row
       
       bFind = GridEX1.Find(GridEX1.Columns("DES_ANEXO").Index, jgexEqual, sProveedor)
       GridEX1.Row = GridEX1.Row - 1
       GridEX1.RowExpanded(GridEX1.Row) = True
              
       GridEX1.Row = vCurrentRow
       GridEX1.Redraw = True
       MuestraSubTotales
End Sub

Private Sub GridEX1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
    If bPuedeAutorizar Then
        If ColIndex <> GridEX1.Columns("A_PAGAR_SOLES").Index And ColIndex <> GridEX1.Columns("SEL").Index Then
            Cancel = True
        Else
            If ColIndex = GridEX1.Columns("A_PAGAR_SOLES").Index Then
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
            If UCase(GridEX1.Columns(ColIndex).Key) = "SEL" Then
                bClickColSelec = True
                If GridEX1.Value(ColIndex) = -1 Then
                    GridEX1.Value(GridEX1.Columns("A_PAGAR_SOLES").Index) = GridEX1.Value(GridEX1.Columns("IMP_DETRACCION_SOLES").Index)
                Else
                    GridEX1.Value(GridEX1.Columns("A_PAGAR_SOLES").Index) = 0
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
    If ColIndex = GridEX1.Columns("A_PAGAR_SOLES").Index Then
       vVAlue = GridEX1.Value(GridEX1.Columns("A_PAGAR_SOLES").Index)
'       If vVAlue <= 0 Then
'            Cancel = True
'       End If
              
       'If vVAlue > FixNulos(GridEX1.Value(GridEX1.Columns("IMP_DETRACCION_SOLES").Index), vbDouble) Then
       '     Cancel = True
       'End If
              
      If Not bClickColSelec And Cancel = False Then
            If Val(GridEX1.Value(GridEX1.Columns("A_PAGAR_SOLES").Index)) = 0 Then
                GridEX1.Value(GridEX1.Columns("SEL").Index) = 0
            Else
                GridEX1.Value(GridEX1.Columns("SEL").Index) = -1
            End If
       End If
       bClickColSelec = False
       
       'If Cancel = False Then

            sSQl = "EXEC UP_CN_VENTAS_PAGOS_PAQUETE_DETRACCION_BORRADOR '$', $, $,$,$,'$','$'"
            sSQl = VBsprintf(sSQl, GridEX1.Value(GridEX1.Columns("NUM_CORRE").Index), _
                                       GridEX1.Value(GridEX1.Columns("A_PAGAR_SOLES").Index), _
                                       lblNum_Autorizacion.Caption, _
                                       GridEX1.Value(GridEX1.Columns("IMP_DETRACCION_SOLES").Index), _
                                       GridEX1.Value(GridEX1.Columns("IMP_DETRACCION_DOLARES").Index), _
                                       GridEX1.Value(GridEX1.Columns("TIPO_RETENCION").Index), _
                                       vusu)

            ExecuteSQL cCONNECT, sSQl
        'End If
        
    End If
    
    Exit Sub
errorx:
    Cancel = True
    If ColIndex = GridEX1.Columns("A_PAGAR_SOLES").Index Then
        GridEX1.Value(GridEX1.Columns("A_PAGAR_SOLES").Index) = OldValue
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
            numSaldoSolesProv.Text = oRow.GetSubTotal(GridEX1.Columns("IMP_DETRACCION_SOLES").Index, jgexSum)
            'numSaldoDolaresProv.Text = oRow.GetSubTotal(GridEX1.Columns("SALDO_DOLARES").Index, jgexSum)
            numMontoSolesAPagarProv.Text = oRow.GetSubTotal(GridEX1.Columns("A_PAGAR_SOLES").Index, jgexSum)
            'numMontoDolaresAPagarProv.Text = oRow.GetSubTotal(GridEX1.Columns("A_PAGAR_DOLARES").Index, jgexSum)
        End If
    End If
End Sub

Private Sub GridEX1_RowFormat(RowBuffer As GridEX20.JSRowData)
Dim strGroupCaption As String

    If RowBuffer.RowType = jgexRowTypeGroupHeader Then
        strGroupCaption = RTrim(RowBuffer.GroupCaption) & " (" & RowBuffer.RecordCount & " Documentos " & "" & ") "
        RowBuffer.GroupCaption = strGroupCaption
        'numSaldoSolesProv.Text = RowBuffer.GetSubTotal(GridEX1.Columns("IMP_DETRACCION_SOLES").Index, jgexSum)
        'numSaldoDolaresProv.Text = RowBuffer.GetSubTotal(GridEX1.Columns("SALDO_DOLARES").Index, jgexSum)
        'numMontoSolesAPagarProv.Text = RowBuffer.GetSubTotal(GridEX1.Columns("A_PAGAR_SOLES").Index, jgexSum)
        'numMontoDolaresAPagarProv.Text = RowBuffer.GetSubTotal(GridEX1.Columns("A_PAGAR_DOLARES").Index, jgexSum)
        
'numSaldoSoles.Text = FixNulos(GridEX1.Value(GridEX1.Columns("IMP_DETRACCION_SOLES_GEN").Index), vbDouble)
'numSaldoDolares.Text = FixNulos(GridEX1.Value(GridEX1.Columns("SALDO_DOLARES_GEN").Index), vbDouble)
'numMontoSolesAPagar.Text = FixNulos(GridEX1.Value(GridEX1.Columns("A_PAGAR_SOLES_GEN").Index), vbDouble)
'numMontoDolaresAPagar.Text = FixNulos(GridEX1.Value(GridEX1.Columns("A_PAGAR_DOLARES_GEN").Index), vbDouble)

    End If
    
    
End Sub



Private Sub MuestraSubTotales()
Dim colTemp As JSColumn

GridEX1.GroupFooterStyle = jgexTotalsGroupFooter
Set colTemp = GridEX1.Columns("IMP_DETRACCION_SOLES") 'IMP_DETRACCION_SOLES
colTemp.AggregateFunction = jgexSum
colTemp.TotalRowPrefix = ""


GridEX1.GroupFooterStyle = jgexTotalsGroupFooter

Set colTemp = GridEX1.Columns("A_PAGAR_SOLES")
colTemp.AggregateFunction = jgexSum
colTemp.TotalRowPrefix = ""


End Sub

Private Sub SetColores()
Dim fmtCon As JSFmtCondition
Dim fmtCond2 As JSFmtCondition
Dim fmtCond3 As JSFmtCondition

Set fmtCon = GridEX1.FmtConditions.Add(GridEX1.Columns("SEL").Index, jgexEqual, -1)
    
    With GridEX1.FmtConditions
            .ApplyGroupCondition = True
            .ShowGroupConditionCount = True
            .GroupConditionCountTitle = "Documento(s) Autorizado(s)"
            Set fmtCon = .GroupCondition
    End With
    fmtCon.SetCondition GridEX1.Columns("SEL").Index, jgexEqual, -1
    fmtCon.FormatStyle.FontBold = True
    fmtCon.FormatStyle.BackColor = &HFFFFC0   '&HC0FFC0    ' &HC0E0FF    ' '&HC0FFFF
    
    
GridEX1.Columns("IMP_DETRACCION_SOLES").CellStyle = "SOLES"
GridEX1.Columns("A_PAGAR_SOLES").CellStyle = "SOLES"


   
End Sub


Private Sub AUTORIZAR()
On Error GoTo errorx
Dim sSQl As String
Dim oo As Object
Dim Ruta As String
Dim oMensaje As clsMessages
Dim aMess(4)
Dim sFlg_EnvioAlPago As String

'    Load frmDatosGenerarPago
'    Set frmDatosGenerarPago.oParent = Me
'    frmDatosGenerarPago.dNum_Autorizacion = 0
'    frmDatosGenerarPago.dNum_Paquete_Detracciones = lblNum_Autorizacion.Caption
'    Set frmDatosGenerarPago.oParent = Me
'
'    frmDatosGenerarPago.txtCod_Banco_Externo.Text = ""
'    If RTrim(frmDatosGenerarPago.txtCod_Banco_Externo.Text) <> "" Then
'        frmDatosGenerarPago.txtNom_Banco_Externo.Text = DevuelveCampo("SELECT DES_BANCO_EXTERNO FROM TG_BANCO_EXTERNO WHERE COD_BANCO_EXTERNO ='" & frmDatosGenerarPago.txtCod_Banco_Externo.Text & "'", cCONNECT)
'        frmDatosGenerarPago.txtSec_CtaCte_Externo.Clear
'        frmDatosGenerarPago.txtSec_CtaCte_Externo.AddItem RTrim(DevuelveCampo("SELECT Sec_CtaCte_Default FROM CN_ANEXOSCONTABLES WHERE COD_TIPANEX ='" & GridEX1.Value(GridEX1.Columns("COD_TIPANEX").Index) & "' AND COD_ANXO = '" & GridEX1.Value(GridEX1.Columns("COD_ANXO").Index) & "'", cCONNECT))
'        frmDatosGenerarPago.txtSec_CtaCte_Externo.AddItem RTrim(DevuelveCampo("SELECT Sec_CtaCte_Default_Soles FROM CN_ANEXOSCONTABLES WHERE COD_TIPANEX ='" & GridEX1.Value(GridEX1.Columns("COD_TIPANEX").Index) & "' AND COD_ANXO = '" & GridEX1.Value(GridEX1.Columns("COD_ANXO").Index) & "'", cCONNECT))
'        frmDatosGenerarPago.txtSec_CtaCte_Externo.AddItem RTrim(DevuelveCampo("SELECT Sec_CtaCte_Default_Otros FROM CN_ANEXOSCONTABLES WHERE COD_TIPANEX ='" & GridEX1.Value(GridEX1.Columns("COD_TIPANEX").Index) & "' AND COD_ANXO = '" & GridEX1.Value(GridEX1.Columns("COD_ANXO").Index) & "'", cCONNECT))
'    End If
'    frmDatosGenerarPago.Show vbModal
'    Set frmDatosGenerarPago = Nothing


    'ssql = " UP_CN_Docum_PAGOS_PAQUETE_DETRACCION $, '$' , '$' , '$' ,'$','$'"
    'ssql = VBsprintf(ssql, lblNum_Autorizacion.Caption, _
    '                       vusu, _
    '                       ComputerName, sFlg_EnvioAlPago, sAnoContableVigente, sPeriodoContableVigente)
    'ExecuteSQL cCONNECT, ssql
    
    sSQl = " UP_CN_VENTAS_PAGOS_AUTORIZAR_PAQUETE_DETRACCION $, '$' , '$' , '$' ,'$','$'"
    sSQl = VBsprintf(sSQl, lblNum_Autorizacion.Caption, _
                           vusu, _
                           ComputerName, sFlg_EnvioAlPago, sAnoContableVigente, sPeriodoContableVigente)
    ExecuteSQL cCONNECT, sSQl
   
   
    Exit Sub
errorx:
    errores err.Number
End Sub






Private Sub txtCod_TipAne_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion("Cod_TipAnex", "Des_Tipanex", "CN_TipoAnexoContable where ", txtCod_TipAnex, txtDes_Anexo, 1, Me)
End Sub

Private Sub txtDes_Anexo_Change()
  If txtDes_Anexo = "" Then strCod_Anxo = ""
End Sub

Private Sub txtDes_Anexo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
    Call Busca_Opcion_Anexo1("Num_Ruc", "Des_Anexo", txtCod_TipAnex, txtNum_Ruc, txtDes_Anexo, txtCod_TipAnex, 2, Me)
    SendKeys "{TAB}"
  End If
End Sub

Private Sub Option3_Click()
    Opcion = "3"
End Sub

Private Sub Option4_Click()
    Opcion = "7"
End Sub

Private Sub Option5_Click()
    Opcion = "5"
End Sub

Private Sub txtIncluir_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        FunctButt3.SetFocus
    End If
End Sub

Private Sub txtNum_Ruc_Change()
  If txtNum_Ruc = "" Then strCod_Anxo = ""
End Sub

Private Sub txtNum_Ruc_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then Call Busca_Opcion_Anexo1("Num_Ruc", "Des_Anexo", txtCod_TipAnex, txtNum_Ruc, txtDes_Anexo, txtCod_TipAnex, 1, Me)
End Sub



Public Sub Reporte()
On Error GoTo Errox
Dim sSQl As String
Dim oo As Object
Dim Ruta As String

Ruta = vRuta & "\ListadodeDetracciones.XLT"

Set oo = CreateObject("excel.application")
oo.Workbooks.Open Ruta
oo.Visible = True
oo.DisplayAlerts = False

sSQl = "exec CN_Muestra_Detracciones_Clientes  '" & "5" & "', '" & "" & "','" & "" & "','" & "" & "','" & "" & "','" & "" & "','" & "" & "','" & "" & "','" & lblNum_Autorizacion.Caption & "'"

oo.Run "Reporte", sSQl, "Paquete Nro " & lblNum_Autorizacion.Caption, cCONNECT
Set oo = Nothing

Exit Sub

Errox:
    errores err.Number
    GridEX1.Redraw = True
End Sub

Private Sub GridEX1_DblClick()
    Dim i As Integer
    For i = 1 To GridEX1.Columns.Count
        Debug.Print GridEX1.Name & ".Columns(" & Chr(34) & GridEX1.Columns(i).Caption & Chr(34) & ").width = " & CStr(GridEX1.Columns(i).Width)
    Next
End Sub



Private Sub Incluir()
On Error GoTo errorx
Dim sSQl As String
Dim oo As Object
Dim Ruta As String
Dim oMensaje As clsMessages
Dim aMess(4)
Dim sFlg_EnvioAlPago As String

    sSQl = " UP_CN_Docum_PAGOS_INCLUIR_EN_PAQUETE_DETRACCION  '$','$', $,  '$' , '$'"
    sSQl = VBsprintf(sSQl, GridEX1.Value(GridEX1.Columns("NUM_CORRE").Index), GridEX1.Value(GridEX1.Columns("SECUENCIA").Index), txtIncluir.Text, _
                           vusu, _
                           ComputerName)
    ExecuteSQL cCONNECT, sSQl
       
    Me.fraIncluir.Visible = False
    Buscar
    Exit Sub
errorx:
    errores err.Number
End Sub



Private Sub Command1_Click()
On Error GoTo errx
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
Exit Sub
errx:
    errores err.Number
    
 End Sub

Private Sub Command2_Click()
 fraDeposito.Visible = False
 txtNumConst.Text = ""
End Sub

