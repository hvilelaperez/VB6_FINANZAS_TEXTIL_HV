VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmShowActualizacionCobranzaDetraccion 
   Caption         =   "Cobranza Masiva de Detracciones - Sunat"
   ClientHeight    =   5220
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9390
   LinkTopic       =   "Form1"
   ScaleHeight     =   5220
   ScaleWidth      =   9390
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Datos"
      Height          =   780
      Left            =   45
      TabIndex        =   0
      Top             =   30
      Width           =   9270
      Begin VB.CommandButton CmdActualizar 
         Caption         =   "&Actualizar Información"
         Height          =   375
         Left            =   7200
         TabIndex        =   5
         Top             =   230
         Width           =   1935
      End
      Begin VB.TextBox txtRuta 
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   1080
         Locked          =   -1  'True
         TabIndex        =   1
         Text            =   "C:\CargaMasiva\Detracciones\SUNAT_FORMATO_IMPORT_DETRACCIONES.TXT"
         Top             =   330
         Width           =   5940
      End
      Begin VB.Label Label1 
         Caption         =   "Ubicación :"
         Height          =   210
         Left            =   120
         TabIndex        =   2
         Tag             =   "Document Type"
         Top             =   330
         Width           =   1890
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   3600
      TabIndex        =   3
      Top             =   4440
      Width           =   2085
      _ExtentX        =   3678
      _ExtentY        =   1191
      Custom          =   $"frmShowActualizacionCobranzaDetraccion.frx":0000
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   650
      ControlSeparator=   40
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   3435
      Left            =   30
      TabIndex        =   4
      Top             =   885
      Width           =   9270
      _ExtentX        =   16351
      _ExtentY        =   6059
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmShowActualizacionCobranzaDetraccion.frx":0093
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   4
      Column(1)       =   "frmShowActualizacionCobranzaDetraccion.frx":03E5
      Column(2)       =   "frmShowActualizacionCobranzaDetraccion.frx":04AD
      Column(3)       =   "frmShowActualizacionCobranzaDetraccion.frx":0551
      Column(4)       =   "frmShowActualizacionCobranzaDetraccion.frx":05F5
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmShowActualizacionCobranzaDetraccion.frx":06D1
      FormatStyle(2)  =   "frmShowActualizacionCobranzaDetraccion.frx":0809
      FormatStyle(3)  =   "frmShowActualizacionCobranzaDetraccion.frx":08B9
      FormatStyle(4)  =   "frmShowActualizacionCobranzaDetraccion.frx":096D
      FormatStyle(5)  =   "frmShowActualizacionCobranzaDetraccion.frx":0A45
      FormatStyle(6)  =   "frmShowActualizacionCobranzaDetraccion.frx":0AFD
      FormatStyle(7)  =   "frmShowActualizacionCobranzaDetraccion.frx":0BDD
      FormatStyle(8)  =   "frmShowActualizacionCobranzaDetraccion.frx":1095
      ImageCount      =   1
      ImagePicture(1) =   "frmShowActualizacionCobranzaDetraccion.frx":14E1
      PrinterProperties=   "frmShowActualizacionCobranzaDetraccion.frx":1833
   End
   Begin VB.Label LblValidaArchivo 
      AutoSize        =   -1  'True
      Caption         =   "::: EL ARCHIVO NO EXISTE :::"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   180
      Left            =   120
      TabIndex        =   6
      Top             =   4480
      Visible         =   0   'False
      Width           =   1980
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   7560
      Top             =   4920
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmShowActualizacionCobranzaDetraccion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String

Private Sub CmdActualizar_Click()
On Error GoTo errx
Dim sSQl As String, cCONNECTsa As String, Ruta As String
Call ValidaArchivo
If LblValidaArchivo.Visible = True Then MsgBox "El archivo no Existe!!": Exit Sub

If vemp = "01" Then
    cCONNECTsa = "Provider=SQLOLEDB.1;Persist Security Info=False;User ID=sa;pwd=1234567890;Initial Catalog=ONLY_STAR;Data Source=SERVERDATA"
ElseIf vemp = "07" Then
    cCONNECTsa = "Provider=SQLOLEDB.1;Persist Security Info=False;User ID=sa;pwd=1234567890;Initial Catalog=PRECOTEX_TEXTIL;Data Source=SERVERDATA"
ElseIf vemp = "54" Then
    cCONNECTsa = "Provider=SQLOLEDB.1;Persist Security Info=False;User ID=sa;pwd=1234567890;Initial Catalog=SMART;Data Source=SERVERDATA"
ElseIf vemp = "56" Then
    cCONNECTsa = "Provider=SQLOLEDB.1;Persist Security Info=False;User ID=sa;pwd=1234567890;Initial Catalog=VYD;Data Source=SERVERDATA"
Else
    cCONNECTsa = ""
End If

Ruta = "\\" + ComputerName + mid(txtRuta.Text, 3, 200)

sSQl = "CN_Actualiza_InfoDetracciones '" & Ruta & "'"

ExecuteSQL cCONNECTsa, sSQl

If kMESSAGE_INF_PROCESS_SATISFACTO = 102 Then
   Screen.MousePointer = vbHourglass
   sSQl = "update cn_sunat_import_detracciones set [Monto Deposito]=replace(replace([Monto Deposito],'.',''),',','')   where [Monto Deposito] <> 'Monto Deposito'"
   ExecuteSQL cCONNECT, sSQl
   
   sSQl = "EXEC CN_IMPORTA_DETRACCIONES_SUNAT"
   ExecuteSQL cCONNECT, sSQl
   
   sSQl = "Select * from TemporalEventoActualizacion"
   Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQl, cCONNECT)
   
   SeteaGrid1
   GridEX1.ContinuousScroll = True
   Mensaje kMESSAGE_INF_PROCESS_SATISFACTO
   Screen.MousePointer = vbDefault
   Exit Sub
End If

errx:
    errores err.Number
    Screen.MousePointer = vbDefault
End Sub

Private Sub Form_Load()

   Call ValidaArchivo
 
   Set GridEX1.ADORecordset = CargarRecordSetDesconectado("Select Observaciones=''", cCONNECT)
   SeteaGrid1
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            If GridEX1.RowCount = 0 Then Exit Sub
            Call Reporte
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub SeteaGrid1()
    GridEX1.Columns("Observaciones").Width = 9500
End Sub
Private Sub ValidaArchivo()
    If Dir("C:\CargaMasiva", vbDirectory) = vbNullString Then
       'Crea la carpeta
       Call MkDir("C:\CargaMasiva")
    End If
    
    If Dir("C:\CargaMasiva\Detracciones", vbDirectory) = vbNullString Then
       'Crea la Sub-Carpeta
       Call MkDir("C:\CargaMasiva\Detracciones")
    End If
    
    
    If Dir$(txtRuta.Text) = "" Then
       LblValidaArchivo.Visible = True
    Else
       LblValidaArchivo.Visible = False
    End If
End Sub

Private Sub Reporte()
Dim oo As Object
Dim Ruta As String, Rs As New ADODB.Recordset
On Error GoTo errReporte

Set Rs = CargarRecordSetDesconectado("Select * from TemporalEventoActualizacion", cCONNECT)

If Rs.BOF And Rs.EOF Then
  MsgBox "No hay Registro q Imprimir", vbInformation, "AVISO"
  Exit Sub
End If

Ruta = vRuta & "\rpActualizacionMasivaSunatDetracciones.XLT"
Set oo = CreateObject("excel.application")
oo.workbooks.Open Ruta
oo.Visible = True
oo.DisplayAlerts = False
oo.run "Reporte", Rs, "Cobranza Masiva de Detracciones - Sunat"
Set oo = Nothing

Exit Sub
errReporte:
    MsgBox err.Description, vbCritical, "Print Reporte"
End Sub




