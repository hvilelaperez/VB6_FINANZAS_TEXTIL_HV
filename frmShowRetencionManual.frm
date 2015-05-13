VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmShowRetencionManual 
   Caption         =   "Certificado de Retencion - Manual"
   ClientHeight    =   8400
   ClientLeft      =   345
   ClientTop       =   885
   ClientWidth     =   11610
   LinkTopic       =   "Form1"
   ScaleHeight     =   8400
   ScaleWidth      =   11610
   Begin VB.Frame FraBuscar 
      Caption         =   "Filtro de Busqueda"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1245
      Left            =   30
      TabIndex        =   10
      Top             =   0
      Width           =   11520
      Begin VB.TextBox txtSer_Docum 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   4830
         MaxLength       =   3
         TabIndex        =   6
         Top             =   840
         Width           =   600
      End
      Begin VB.TextBox txtNum_Docum 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   6600
         MaxLength       =   8
         TabIndex        =   7
         Top             =   840
         Width           =   1870
      End
      Begin VB.TextBox txtNum_MesReg 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   3000
         MaxLength       =   2
         TabIndex        =   5
         Top             =   840
         Width           =   420
      End
      Begin VB.TextBox txtNum_AnoReg 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   960
         MaxLength       =   4
         TabIndex        =   4
         Top             =   840
         Width           =   540
      End
      Begin VB.TextBox txtCod_TipAne 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   960
         MaxLength       =   2
         TabIndex        =   0
         Text            =   "P"
         Top             =   380
         Width           =   360
      End
      Begin VB.TextBox txtDes_TipAne 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   1320
         MaxLength       =   30
         TabIndex        =   1
         Top             =   380
         Width           =   2085
      End
      Begin VB.TextBox txtDes_Anexo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   5430
         MaxLength       =   30
         TabIndex        =   3
         Top             =   380
         Width           =   3030
      End
      Begin VB.TextBox txtCod_Anexo 
         BackColor       =   &H80000014&
         Height          =   285
         Left            =   4830
         MaxLength       =   4
         TabIndex        =   2
         Top             =   380
         Width           =   600
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   675
         Left            =   10200
         TabIndex        =   8
         Top             =   360
         Width           =   1050
         _ExtentX        =   1852
         _ExtentY        =   1191
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~~~0~Verdadero~Falso~&Buscar~"
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1000
         ControlHeigth   =   650
         ControlSeparator=   40
      End
      Begin VB.Label Lbl1 
         Caption         =   "Numero :"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Index           =   5
         Left            =   5640
         TabIndex        =   16
         Tag             =   "Anexo Type"
         Top             =   855
         Width           =   840
      End
      Begin VB.Label Lbl1 
         Caption         =   "Serie :"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Index           =   4
         Left            =   4035
         TabIndex        =   15
         Tag             =   "Anexo Type"
         Top             =   855
         Width           =   600
      End
      Begin VB.Label Lbl1 
         Caption         =   "Mes :"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Index           =   3
         Left            =   2400
         TabIndex        =   14
         Tag             =   "Anexo Type"
         Top             =   855
         Width           =   600
      End
      Begin VB.Label Lbl1 
         Caption         =   "Año :"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Index           =   2
         Left            =   240
         TabIndex        =   13
         Tag             =   "Anexo Type"
         Top             =   860
         Width           =   600
      End
      Begin VB.Label Lbl1 
         Caption         =   "Tipo Anexo :"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Index           =   0
         Left            =   240
         TabIndex        =   12
         Tag             =   "Anexo Type"
         Top             =   315
         Width           =   600
      End
      Begin VB.Label Lbl1 
         Caption         =   "Anexo :"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   1
         Left            =   4035
         TabIndex        =   11
         Tag             =   "Anexo"
         Top             =   375
         Width           =   780
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6180
      Left            =   30
      TabIndex        =   9
      Top             =   1305
      Width           =   11520
      _ExtentX        =   20320
      _ExtentY        =   10901
      Version         =   "2.0"
      HoldSortSettings=   -1  'True
      DefaultGroupMode=   1
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      DataMode        =   1
      ColumnHeaderHeight=   285
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmShowRetencionManual.frx":0000
      FormatStyle(2)  =   "frmShowRetencionManual.frx":0138
      FormatStyle(3)  =   "frmShowRetencionManual.frx":01E8
      FormatStyle(4)  =   "frmShowRetencionManual.frx":029C
      FormatStyle(5)  =   "frmShowRetencionManual.frx":0374
      FormatStyle(6)  =   "frmShowRetencionManual.frx":042C
      FormatStyle(7)  =   "frmShowRetencionManual.frx":050C
      ImageCount      =   0
      PrinterProperties=   "frmShowRetencionManual.frx":052C
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   675
      Left            =   4200
      TabIndex        =   17
      Top             =   7680
      Width           =   4170
      _ExtentX        =   7355
      _ExtentY        =   1191
      Custom          =   $"frmShowRetencionManual.frx":0704
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1000
      ControlHeigth   =   650
      ControlSeparator=   40
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   10560
      Top             =   7680
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmShowRetencionManual"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Public CODIGO                 As String
Public DESCRIPCION            As String

Private Sub Form_Load()
    On Error GoTo dprDepurar
        
    iLanguage = CInt(GetSetting("Visuales", "Settings", "Language", "1"))
      
    Exit Sub
dprDepurar:
    errores err.Number
    
End Sub

Private Sub Buscar()

On Error GoTo dprDepurar

Dim sSQL As String
Dim oGroup As GridEX20.JSGroup
Dim oFormat As JSFormatStyle

sSQL = "Fi_Muestra_Certificado_Retencion_Manual '" & txtCod_TipAne.Text & "', '" & txtCod_Anexo.Text & "', '" & txtNum_AnoReg.Text & "', '" & txtNum_MesReg & "', '" & txtSer_Docum & "', '" & txtNum_Docum & "'"

GridEX1.ClearFields

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQL, cCONNECT)

GridEX1.BackColorRowGroup = &H80000005

GridEX1.ColumnHeaderHeight = 500

GridEX1.Columns("Nro Retención").Width = 1290

GridEX1.Columns("F.Emisión").Width = 1200
GridEX1.Columns("Cod_TipAnEx").Width = 0
GridEX1.Columns("Cod_Anxo").Width = 0
GridEX1.Columns("Ruc").Width = 1200
GridEX1.Columns("Nombre").Width = 2500
GridEX1.Columns("Año").Width = 600
GridEX1.Columns("Mes").Width = 500
GridEX1.Columns("Mon").Width = 500
GridEX1.Columns("TC").Width = 800
GridEX1.Columns("Importe").Width = 1200
GridEX1.Columns("Glosa").Width = 2500

GridEX1.Columns("Importe").Format = "###,###.00"

GridEX1.ContinuousScroll = True

Exit Sub
Resume
dprDepurar:
errores err.Number
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If Not oMDIParent Is Nothing Then oMDIParent.DropWindowList Me.Tag
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "BUSCAR"
  Buscar
End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo dprDepurar

Dim Msg As Variant
Select Case ActionName

Case "IMPRIMIR"
    If GridEX1.RowCount = 0 Then Exit Sub
    Call Imprimir

Case "ADICIONAR"
    Load frmShowRetencionManualAdicionar
    frmShowRetencionManualAdicionar.Show vbModal
    Set frmShowRetencionManualAdicionar = Nothing
Case "DETALLE"
    If Len(GridEX1.Value(GridEX1.Columns("Ruc").Index)) = 0 Then Exit Sub
    frmShowRetencionManualDetalle.sCod_TipAne = GridEX1.Value(GridEX1.Columns("Cod_TipAnEx").Index)
    frmShowRetencionManualDetalle.sCod_Anexo = GridEX1.Value(GridEX1.Columns("Cod_Anxo").Index)
    frmShowRetencionManualDetalle.sNum_Corre_Certificado = Trim(GridEX1.Value(GridEX1.Columns("Num_Corre_Certificado").Index))
    frmShowRetencionManualDetalle.sTipo_Cambio = GridEX1.Value(GridEX1.Columns("TC").Index)
    
    Call frmShowRetencionManualDetalle.Buscar
    
    Load frmShowRetencionManualDetalle
    frmShowRetencionManualDetalle.Show vbModal
    Set frmShowRetencionManualDetalle = Nothing
Case "SALIR"
   Unload Me
End Select

Exit Sub
Resume
dprDepurar:
errores err.Number

End Sub

Private Sub txtCod_Anexo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtCod_Anexo.Text) = "" Then
            txtDes_Anexo.SetFocus
        Else

            If Trim(txtCod_TipAne.Text) = "" Then
                MsgBox "Elija el tipo de Proveedor primero", vbInformation, Me.Caption
                txtCod_TipAne.SetFocus
                Exit Sub
            End If
            
            If DevuelveCampo("select count(*) from CN_AnexosContables a, CN_TipoAnexoContable b where a.cod_tipanex=b.cod_tipanex and cod_anxo='" & txtCod_Anexo.Text & "' and tip_anxcobpag='P'", cCONNECT) = 1 Then
                txtDes_Anexo = DevuelveCampo("select des_anexo from CN_AnexosContables a, CN_TipoAnexoContable b where a.cod_tipanex=b.cod_tipanex and cod_anxo='" & txtCod_Anexo.Text & "' and tip_anxcobpag='P'", cCONNECT)
            Else
                MsgBox "El codigo no existe", vbInformation
            End If
        End If
    Else
        Call SoloNumeros(txtCod_Anexo, KeyAscii, False, 0, 5)
    End If
End Sub

Private Sub txtCod_TipAne_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtCod_TipAne.Text) <> "" Then
            If DevuelveCampo("select count(*) from CN_TipoAnexoContable where tip_anxcobpag='P' and cod_tipanex='" & Trim(txtCod_TipAne.Text) & "'", cCONNECT) = 0 Then
                MsgBox "El codigo no existe", vbInformation, Me.Caption
                txtCod_TipAne.Text = ""
            Else
                txtDes_TipAne.Text = Trim(DevuelveCampo("select des_tipanex from CN_TipoAnexoContable where cod_tipanex='" & Trim(txtCod_TipAne.Text) & "'", cCONNECT))
                txtCod_Anexo.SetFocus
            End If

        Else
            txtCod_Anexo.SetFocus
        End If
    Else
        KeyAscii = Asc(UCase(Chr(KeyAscii)))
    End If
End Sub

Private Sub txtDes_Anexo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Set frmBusqGeneral.oParent = Me
        frmBusqGeneral.SQuery = "EXEC UP_SHOW_CN_AnexosContables '" & Trim(txtCod_TipAne.Text) & "','" & Trim(txtDes_Anexo.Text) & "'"
        frmBusqGeneral.CARGAR_DATOS
        frmBusqGeneral.Show 1

        If CODIGO <> "" Then
            txtCod_Anexo.Text = CODIGO
            txtDes_Anexo.Text = DESCRIPCION
            txtSer_Docum.SetFocus
        Else
            txtCod_Anexo.Text = ""
            txtDes_Anexo.Text = ""
        End If

        CODIGO = ""
        DESCRIPCION = ""
        txtNum_AnoReg.SelStart = 0: txtNum_AnoReg.SelLength = 50: txtNum_AnoReg.SetFocus
    Else
        KeyAscii = Asc(UCase(Chr(KeyAscii)))
    End If
End Sub

Private Sub txtNum_AnoReg_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  If KeyAscii >= 48 And KeyAscii <= 57 _
    Or KeyAscii = 8 Or KeyAscii = 13 Then Else KeyAscii = 0
End Sub

Private Sub txtNum_Docum_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  If KeyAscii >= 48 And KeyAscii <= 57 _
    Or KeyAscii = 8 Or KeyAscii = 13 Then Else KeyAscii = 0
End Sub

Private Sub txtNum_MesReg_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  If KeyAscii >= 48 And KeyAscii <= 57 _
    Or KeyAscii = 8 Or KeyAscii = 13 Then Else KeyAscii = 0
End Sub

Private Sub txtSer_Docum_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
  If KeyAscii >= 48 And KeyAscii <= 57 _
    Or KeyAscii = 8 Or KeyAscii = 13 Then Else KeyAscii = 0
End Sub

Private Sub Imprimir()
On Error GoTo Errox
Dim sSQL As String
Dim oo As Object
Dim Ruta As String

    Ruta = vRuta & "\CertificadoRetencionManual.xlt"
    
    Set oo = CreateObject("excel.application")
    oo.workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    
    oo.run "Reporte", txtCod_TipAne.Text, txtCod_Anexo.Text, txtNum_AnoReg.Text, txtNum_MesReg, txtSer_Docum, txtNum_Docum, cCONNECT, vemp1
    Set oo = Nothing
    
    Exit Sub
Errox:
    errores err.Number
    GridEX1.Redraw = True

End Sub
